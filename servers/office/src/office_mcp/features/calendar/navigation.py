from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass, replace
from datetime import date, timedelta

from office_mcp.features.calendar.forms import event_page, refuse_unfinished_work
from office_mcp.features.calendar.gateway import CalendarGateway, CalendarScope
from office_mcp.features.calendar.grid import (
    NEXT_WEEK_PREFIX,
    PREVIOUS_WEEK_PREFIX,
    TODAY_PREFIX,
    WEEK_VIEW,
    calendar_area,
    calendar_view,
    is_toolbar_folded,
    shown_range,
    shown_text,
    shown_view,
    toolbar_button,
    view_option,
    view_picker,
)
from office_mcp.features.calendar.loading import WeekWatch
from office_mcp.features.calendar.models import WEEK_DAYS, DateRange
from office_mcp.features.calendar.parse import parse_range_label
from office_mcp.features.calendar.peek import find_peek
from office_mcp.features.calendar.picker import DatePicker, shows_month
from office_mcp.features.teams.rail import TeamsApp
from office_mcp.shared.errors import ElementNotFoundError, TargetError, UiTimeoutError
from office_mcp.shared.node import Node
from office_mcp.shared.runner import Deadline
from office_mcp.shared.waiting import Waiter

CALENDAR_LOAD_WAIT = 12.0
WEEK_LOAD_WAIT = 10.0
RESTORE_BUDGET = 25.0
RESTORE_GRACE = 8.0
PAGE_POLL = 0.15
FOLDED_SECONDS = 0.8
MAX_WEEK_STEPS = 60
ONE_DAY = timedelta(days=1)
LOAD_TIMEOUT = "Teams calendar did not load in 12 s"
RESTORE_POSITION = "show the Teams calendar view and week from before"
OUT_OF_TIME = "the Teams calendar took too long; ask for fewer days"
STILL_LOADING = "Teams was still loading this week, so some events may be missing"
NO_WEEK_BUTTONS = "the Teams calendar week buttons were not found"


@dataclass(frozen=True)
class CalendarPage:
    root: Node
    range: DateRange
    note: str = ""


@dataclass(frozen=True)
class CalendarPosition:
    view: str
    text: str
    range: DateRange


class CalendarNavigator:
    def __init__(
        self,
        gateway: CalendarGateway,
        waiter: Waiter,
        scope: CalendarScope,
        deadline: Deadline,
        today: Callable[[], date],
    ) -> None:
        self._gateway = gateway
        self._waiter = replace(waiter, poll=min(waiter.poll, PAGE_POLL))
        self._scope = scope
        self._deadline = deadline
        self._today = today
        self._origin: CalendarPosition | None = None
        self._folded_since: float | None = None
        self._unfolded = False
        self._picker = DatePicker(gateway, self._waiter, self._require_time)

    def open(self) -> CalendarPage:
        self._scope.show_app(TeamsApp.CALENDAR)
        root = self._ready_root()
        if find_peek(root) is not None:
            self._gateway.close_popups()
            root = self._ready_root()
        position = position_of(root)
        if position.view == WEEK_VIEW:
            return self._week(is_week, root)
        self._remember(position)
        self._choose_view(WEEK_VIEW)
        return self._week(is_week)

    def show_week(self, page: CalendarPage, day: date) -> CalendarPage:
        if page.range.contains(day):
            return page
        self._remember(position_of(page.root))
        if is_next_door(page.range, day):
            return self._step(page, forward=day > page.range.last)
        if self._picker.appears():
            return self._jump(day)
        return self._walk(page, day)

    def next_week(self, page: CalendarPage) -> CalendarPage:
        return self.show_week(page, page.range.last + ONE_DAY)

    def _ready_root(self) -> Node:
        self._folded_since, self._unfolded = None, False
        return self._waiter.require(
            self._ready,
            lambda: UiTimeoutError(f"{LOAD_TIMEOUT} ({missing_parts(self._gateway.snapshot())})"),
            CALENDAR_LOAD_WAIT,
        )

    def _ready(self) -> Node | None:
        root = self._gateway.snapshot()
        refuse_unfinished_work(root)
        if event_page(root) is not None:
            self._gateway.close_page()
            return None
        if calendar_view(root) is None or shown_view(root) is None or shown_range(root) is None:
            self._unfold_toolbar(root)
            return None
        return root

    def _unfold_toolbar(self, root: Node) -> None:
        if self._unfolded or not is_toolbar_folded(root):
            self._folded_since = None
            return
        now = self._waiter.clock()
        if self._folded_since is None:
            self._folded_since = now
        elif now - self._folded_since >= FOLDED_SECONDS:
            self._unfolded = True
            self._gateway.unfold_toolbar()

    def _remember(self, position: CalendarPosition) -> None:
        self._require_time()
        if self._origin is not None:
            return
        self._origin = position
        self._scope.cleanup.push(RESTORE_POSITION, lambda: self._restore(position))

    def _require_time(self) -> None:
        if self._deadline.expired():
            raise UiTimeoutError(OUT_OF_TIME)

    def _week(self, wanted: Callable[[DateRange], bool], seen: Node | None = None) -> CalendarPage:
        watch = WeekWatch(wanted, self._waiter.clock)
        settled = watch.judge(seen) if seen is not None else None
        settled = settled or self._waiter.until(
            lambda: watch.judge(self._gateway.snapshot()), WEEK_LOAD_WAIT
        )
        if settled is not None:
            return CalendarPage(settled.root, settled.range, settled.note)
        if watch.latest is None:
            raise UiTimeoutError("the Teams calendar did not show the requested week in time")
        return CalendarPage(watch.latest.root, watch.latest.range, STILL_LOADING)

    def _step(self, page: CalendarPage, forward: bool) -> CalendarPage:
        self._require_time()
        prefix = NEXT_WEEK_PREFIX if forward else PREVIOUS_WEEK_PREFIX
        button = toolbar_button(page.root, prefix)
        if button is None:
            raise ElementNotFoundError(NO_WEEK_BUTTONS)
        promised = parse_range_label(button.label())
        expected = promised or page.range.shifted(WEEK_DAYS if forward else -WEEK_DAYS)
        self._gateway.press(button)
        return self._week(lambda shown: shown == expected)

    def _walk(self, page: CalendarPage, day: date) -> CalendarPage:
        steps = 0
        while not page.range.contains(day):
            if steps >= MAX_WEEK_STEPS:
                raise TargetError(f"{day.isoformat()} is too far from the week Teams shows")
            page = self._step(page, forward=day > page.range.last)
            steps += 1
        return page

    def _jump(self, day: date) -> CalendarPage:
        self._picker.press(day)
        return self._week(lambda shown: shown.contains(day))

    def _choose_view(self, view: str) -> None:
        root = self._gateway.snapshot()
        if shown_view(root) == view:
            return
        picker = view_picker(root)
        if picker is None:
            raise ElementNotFoundError("the Teams calendar view picker was not found")
        self._gateway.press(picker)
        option = self._waiter.require(
            lambda: view_option(self._gateway.snapshot(), view),
            lambda: ElementNotFoundError(f"the Teams calendar has no {view!r} view option"),
        )
        self._gateway.press(option)
        self._waiter.require(
            lambda: shown_view(self._gateway.snapshot()) == view,
            lambda: UiTimeoutError(f"the Teams calendar did not switch to the {view} view"),
        )

    def _restore(self, origin: CalendarPosition) -> None:
        seconds = min(RESTORE_BUDGET, self._deadline.remaining() + RESTORE_GRACE)
        self._deadline = Deadline.after(self._deadline.clock, seconds)
        root = self._ready_root()
        if shown_view(root) != origin.view:
            self._choose_view(origin.view)
            root = self._ready_root()
        if shown_text(root) == origin.text:
            return
        self._go_back(root, origin)
        self._waiter.require(
            lambda: shown_text(self._gateway.snapshot()) == origin.text,
            lambda: UiTimeoutError(f"the Teams calendar did not go back to {origin.text}"),
        )

    def _go_back(self, root: Node, origin: CalendarPosition) -> None:
        today = toolbar_button(root, TODAY_PREFIX)
        if today is not None and origin.range.contains(self._today()):
            self._gateway.press(today)
        elif shows_month(root):
            self._picker.press(origin.range.first)
        else:
            self._walk(CalendarPage(root, position_of(root).range), origin.range.first)


def missing_parts(root: Node) -> str:
    if calendar_area(root) is None:
        return f"the Teams window shows {root.title[:20]!r} without a calendar page"
    parts = {
        "event grid": calendar_view(root),
        "view menu": shown_view(root),
        "date range": shown_range(root),
    }
    missing = [name for name, found in parts.items() if found is None]
    nodes = sum(1 for _ in root.walk())
    return f"no {', '.join(missing) or 'missing part'} among {nodes} elements"


def position_of(root: Node) -> CalendarPosition:
    view, shown = shown_view(root), shown_range(root)
    if view is None or shown is None:
        raise ElementNotFoundError("could not read which week the Teams calendar shows")
    return CalendarPosition(view, shown_text(root), shown)


def is_week(shown: DateRange) -> bool:
    return shown.last - shown.first == timedelta(days=WEEK_DAYS - 1)


def is_next_door(shown: DateRange, day: date) -> bool:
    return shown.shifted(WEEK_DAYS).contains(day) or shown.shifted(-WEEK_DAYS).contains(day)
