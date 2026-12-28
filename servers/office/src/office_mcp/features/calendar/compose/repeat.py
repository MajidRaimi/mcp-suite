from __future__ import annotations

import re
from collections.abc import Callable
from dataclasses import dataclass
from datetime import date, timedelta

from office_mcp.features.calendar.compose.clock import ClockEditor
from office_mcp.features.calendar.compose.dates import (
    DateShape,
    clock_shape,
    long_date,
    minutes_of,
    plain,
)
from office_mcp.features.calendar.compose.gateway import FormGateway
from office_mcp.features.calendar.compose.models import Repeat, RepeatRule, Span
from office_mcp.features.calendar.compose.page import (
    BUTTON,
    CHECKBOX,
    checked,
    combo,
    folded,
    form_dialog,
    required,
    time_editor,
    when_button,
)
from office_mcp.features.calendar.grid import day_button, picker_month
from office_mcp.shared.errors import ActionNotVerifiedError, TargetError
from office_mcp.shared.events import Key, Shortcut
from office_mcp.shared.node import Node
from office_mcp.shared.waiting import Waiter

MAKE_RECURRING = frozenset({"make recurring"})
UNIT = "unit of time"
INTERVAL = "interval"
OCCURS = "occurs "
UNTIL = " until "
WEEK_DAYS = ("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday")
WORK_DAYS = frozenset(range(5))
CHECKED_CLASS = "is-checked"
MAX_REPEAT_DAYS = 366
LAST_MONTH_DAY = 28
STEP_WAIT = 3.0
MAX_MONTHS = 24
UNITS = {
    Repeat.DAILY: "day",
    Repeat.WEEKDAYS: "week",
    Repeat.WEEKLY: "week",
    Repeat.MONTHLY: "month",
}
UNIT_ORDER = ("day", "week", "month", "year")
SERIES_LABEL = re.compile(
    r"Occurs (?P<pattern>.+?) from (?P<start>\S.*?) to (?P<end>\S.*?) effective "
    r"(?P<first>.+?) until (?P<last>.+)"
)
NOT_REPEATING = "the event form does not show the wanted repetition ({shown!r}); nothing was sent"


def next_date(rule: RepeatRule, first: date) -> date:
    if rule.repeat is Repeat.MONTHLY:
        year, month = (first.year + first.month // 12, first.month % 12 + 1)
        return date(year, month, first.day)
    if rule.repeat is Repeat.WEEKLY:
        return first + timedelta(days=7)
    following = first + timedelta(days=1)
    while rule.repeat is Repeat.WEEKDAYS and following.weekday() not in WORK_DAYS:
        following += timedelta(days=1)
    return following


def repeat_rule(repeat: str | None, until: str | None, span: Span) -> RepeatRule | None:
    if repeat is None and until is None:
        return None
    if repeat is None or until is None:
        raise TargetError("repeat and repeat_until must be given together")
    rule = RepeatRule(repeat_choice(repeat), until_day(until))
    first = span.first_day
    if span.all_day or not span.one_day:
        raise TargetError("only an event with a start and end time on one day can repeat here")
    if rule.until - first > timedelta(days=MAX_REPEAT_DAYS):
        raise TargetError("repeat_until may be at most one year after start")
    if rule.repeat is Repeat.WEEKDAYS and first.weekday() not in WORK_DAYS:
        raise TargetError("an event that repeats on weekdays must start on Monday to Friday")
    if rule.repeat is Repeat.MONTHLY and first.day > LAST_MONTH_DAY:
        raise TargetError(
            f"a monthly event must start on day 1 to {LAST_MONTH_DAY}, because later days are "
            "missing in some months"
        )
    if rule.until < next_date(rule, first):
        raise TargetError("repeat_until must leave room for at least a second date")
    return rule


def repeat_choice(text: str) -> Repeat:
    try:
        return Repeat(text)
    except ValueError as error:
        choices = ", ".join(item.value for item in Repeat)
        raise TargetError(f"repeat must be one of {choices}") from error


def until_day(text: str) -> date:
    try:
        return date.fromisoformat(text.strip())
    except ValueError as error:
        raise TargetError("repeat_until must be an ISO date such as 2026-12-31") from error


@dataclass(frozen=True)
class SeriesLabel:
    pattern: str
    start: str
    end: str
    first: str
    last: str


def series_label(text: str) -> SeriesLabel | None:
    match = SERIES_LABEL.fullmatch(plain(text))
    return None if match is None else SeriesLabel(**match.groupdict())


def pattern_of(rule: RepeatRule, first: date) -> frozenset[str]:
    match rule.repeat:
        case Repeat.DAILY:
            return frozenset({"every day"})
        case Repeat.WEEKLY:
            return frozenset({f"every {WEEK_DAYS[first.weekday()]}".casefold()})
        case Repeat.MONTHLY:
            return frozenset({f"on day {first.day} of every month"})
        case Repeat.WEEKDAYS:
            named = "every monday, tuesday, wednesday, thursday, and friday"
            return frozenset({"every weekday", named, named.replace(", and", " and")})


def shows_rule(text: str, rule: RepeatRule, span: Span, shape: DateShape) -> bool:
    shown = series_label(text)
    if shown is None:
        return False
    sample = clock_shape(shown.start)
    return (
        shown.pattern.casefold() in pattern_of(rule, span.first_day)
        and sample is not None
        and shown.start == sample.format(minutes_of(span.start))
        and shown.end == sample.format(minutes_of(span.end))
        and shape.parse(shown.first) == span.first_day
        and shape.parse(shown.last) == rule.until
    )


class RepeatEditor:
    def __init__(self, gateway: FormGateway, waiter: Waiter, clock: ClockEditor) -> None:
        self._gateway = gateway
        self._waiter = waiter
        self._clock = clock

    def write(self, rule: RepeatRule, span: Span, shape: DateShape) -> None:
        self._clock.open()
        self._press(self._toggle(), self._is_recurring, "Make recurring")
        self._choose_unit(UNITS[rule.repeat])
        if rule.repeat is Repeat.WEEKDAYS:
            self._choose_days(WORK_DAYS)
        self._require_interval()
        self._choose_until(rule.until)
        self._clock.close()
        self.require_shown(rule, span, shape)

    def require_shown(self, rule: RepeatRule, span: Span, shape: DateShape) -> None:
        if not self._waiter.until(
            lambda: shows_rule(self._label(), rule, span, shape) or None, STEP_WAIT
        ):
            raise ActionNotVerifiedError(NOT_REPEATING.format(shown=self._label()))

    def _label(self) -> str:
        form = required(form_dialog(self._gateway.page()), "open form")
        return required(when_button(form), "date and time button").label()

    def _editor(self) -> Node:
        return required(time_editor(self._gateway.page()), "open date and time editor")

    def _is_recurring(self) -> bool:
        ready = combo(self._editor(), UNIT) is not None and combo(self._editor(), INTERVAL)
        return checked(self._toggle()) and bool(ready)

    def _toggle(self) -> Node:
        found = self._editor().find(
            lambda node: node.role == CHECKBOX and folded(node) in MAKE_RECURRING
        )
        return required(found, "Make recurring button")

    def _press(self, node: Node, done: Callable[[], bool], what: str) -> None:
        self._gateway.press(node)
        self._await(done, what)

    def _await(self, done: Callable[[], bool], what: str) -> None:
        self._waiter.require(
            lambda: done() or None,
            lambda: ActionNotVerifiedError(f"{what} did not change; nothing was sent"),
            STEP_WAIT,
        )

    def _unit(self) -> Node:
        return required(combo(self._editor(), UNIT), "Unit of time box")

    def _choose_unit(self, wanted: str) -> None:
        for _ in UNIT_ORDER:
            shown = self._unit().value.strip()
            if shown == wanted:
                return
            if shown not in UNIT_ORDER:
                break
            later = UNIT_ORDER.index(wanted) > UNIT_ORDER.index(shown)
            self._gateway.press_in(self._unit(), Shortcut(Key.DOWN if later else Key.UP))
            self._await(self._differs_from(shown), "Unit of time")
        if self._unit().value.strip() != wanted:
            raise ActionNotVerifiedError("Unit of time was not understood; nothing was sent")

    def _differs_from(self, shown: str) -> Callable[[], bool]:
        return lambda: self._unit().value.strip() != shown

    def _require_interval(self) -> None:
        if required(combo(self._editor(), INTERVAL), "Interval box").value.strip() != "1":
            raise ActionNotVerifiedError("Interval is not 1; nothing was sent")

    def _shown_day(self, number: int) -> Node | None:
        editor = time_editor(self._gateway.page())
        name = WEEK_DAYS[number]
        return None if editor is None else editor.find(lambda node: node.dom_id == name)

    def _day(self, number: int) -> Node:
        found = self._waiter.until(lambda: self._shown_day(number), STEP_WAIT)
        return required(found, f"{WEEK_DAYS[number]} button")

    def _choose_days(self, wanted: frozenset[int]) -> None:
        for number in range(len(WEEK_DAYS)):
            on = number in wanted
            if self._day(number).has_class(CHECKED_CLASS) != on:
                self._press(self._day(number), self._day_is(number, on), WEEK_DAYS[number])

    def _day_is(self, number: int, on: bool) -> Callable[[], bool]:
        def matches() -> bool:
            day = self._shown_day(number)
            return day is not None and day.has_class(CHECKED_CLASS) == on

        return matches

    def _until_button(self) -> Node:
        found = self._editor().find(
            lambda node: node.role == BUTTON and folded(node).startswith(OCCURS)
        )
        return required(found, "end date button")

    def _until(self) -> date | None:
        _, mark, last = self._until_button().label().rpartition(UNTIL)
        return long_date(last) if mark else None

    def _choose_until(self, until: date) -> None:
        if self._until() == until:
            return
        self._press(
            self._until_button(), lambda: self._month() is not None, "the end date calendar"
        )
        for _ in range(MAX_MONTHS):
            month = self._month()
            if month is None or month == until.replace(day=1):
                break
            self._press(self._turn(month < until), self._month_left(month), "the month")
        day = required(day_button(self._gateway.page(), until), f"{until.isoformat()} button")
        self._press(day, lambda: self._until() == until, "the end date")

    def _month(self) -> date | None:
        return picker_month(self._gateway.page())

    def _month_left(self, month: date) -> Callable[[], bool]:
        return lambda: self._month() not in (None, month)

    def _turn(self, forward: bool) -> Node:
        prefix = "go to next month" if forward else "go to previous month"
        found = self._gateway.page().find(
            lambda node: node.role == BUTTON and folded(node).startswith(prefix)
        )
        return required(found, "month button")
