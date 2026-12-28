from __future__ import annotations

from dataclasses import replace

from office_mcp.features.calendar.details import (
    is_online,
    links,
    listed_names,
    page_organizer,
    page_time,
    read_event_page,
    series_pattern,
)
from office_mcp.features.calendar.forms import event_page, form_field
from office_mcp.features.calendar.gateway import CalendarGateway
from office_mcp.features.calendar.links import meeting_url
from office_mcp.features.calendar.models import AttendeeList, EventPage
from office_mcp.features.calendar.peek import view_button
from office_mcp.features.calendar.tracking import Tracker, last_row, tracking_pane
from office_mcp.shared.cleanup import CleanupStack
from office_mcp.shared.errors import ElementNotFoundError, ForbiddenActionError, UiTimeoutError
from office_mcp.shared.node import Node
from office_mcp.shared.runner import Deadline
from office_mcp.shared.text import normalize
from office_mcp.shared.waiting import Waiter

CLOSE_PAGE = "close the Teams event page"
VIEW_SERIES = "view series"
PRESSED_FOR_READING = frozenset({"view event", VIEW_SERIES})
PAGE_WAIT = 10.0
PANE_WAIT = 3.0
ROW_WAIT = 1.2
PAGE_POLL = 0.2
MAX_ATTENDEES = 200


class EventPages:
    def __init__(self, gateway: CalendarGateway, waiter: Waiter, deadline: Deadline) -> None:
        self._gateway = gateway
        self._waiter = replace(waiter, poll=min(waiter.poll, PAGE_POLL))
        self._deadline = deadline

    def read(self, cleanup: CleanupStack, card: Node, recurring: bool) -> EventPage:
        page = self._open(cleanup, card)
        attendees = self._attendees(page)
        details = read_event_page(page, attendees)
        if not details.join_url and is_online(page):
            details = replace(details, join_url=self._followed_link(page))
        if recurring and not details.recurrence:
            details = replace(details, recurrence=self._series(page))
        return details

    def _press(self, button: Node) -> None:
        if normalize(button.label()) not in PRESSED_FOR_READING:
            raise ForbiddenActionError(f"reading an event never presses {button.label()[:60]!r}")
        self._gateway.press(button)

    def _open(self, cleanup: CleanupStack, card: Node) -> Node:
        button = view_button(card)
        if button is None:
            raise ElementNotFoundError("the Teams event card has no View event button")
        cleanup.push(CLOSE_PAGE, self._leave)
        self._press(button)
        page = self._steady()
        if not offers_tracking(page) or form_field(page, "ORGANIZER") is not None:
            return page
        return self._waiter.until(self._tracked_page, PANE_WAIT) or page

    def _tracked_page(self) -> Node | None:
        page = event_page(self._gateway.snapshot())
        if page is None or form_field(page, "ORGANIZER") is None:
            return None
        return page

    def _leave(self) -> None:
        self._gateway.close_page()

    def _steady(self) -> Node:
        sizes: list[int] = []

        def settled() -> Node | None:
            page = event_page(self._gateway.snapshot())
            if page is None or not page_time(page):
                return None
            sizes.append(sum(1 for _ in page.walk()))
            return page if len(sizes) > 1 and sizes[-1] == sizes[-2] else None

        return self._waiter.require(
            settled, lambda: UiTimeoutError("the Teams event page did not load in time"), PAGE_WAIT
        )

    def _attendees(self, page: Node) -> AttendeeList:
        tracker = Tracker()
        if tracking_pane(page) is None:
            return tracker.attendees()
        tracker.read(page)
        while self._more_expected(tracker, page) and len(tracker.people) < MAX_ATTENDEES:
            row = last_row(page)
            if row is None or self._deadline.expired():
                break
            self._gateway.scroll_into_view(row)
            following = self._waiter.until(lambda: self._more_people(tracker), ROW_WAIT)
            if following is None:
                break
            page = following
        return tracker.attendees()

    def _more_expected(self, tracker: Tracker, page: Node) -> bool:
        if len(tracker.people) < tracker.expected:
            return True
        known = [person.name for person in tracker.people]
        return bool(listed_names(page, [*known, page_organizer(page)]))

    def _more_people(self, tracker: Tracker) -> Node | None:
        page = event_page(self._gateway.snapshot())
        return page if page is not None and tracker.read(page) else None

    def _followed_link(self, page: Node) -> str:
        return meeting_url(self._gateway.link_target(link) for link in links(page))

    def _series(self, page: Node) -> str:
        button = page.find(
            lambda node: node.role == "AXButton" and normalize(node.label()) == VIEW_SERIES
        )
        if button is None or self._deadline.expired():
            return ""
        self._press(button)
        shown = self._waiter.until(self._series_text, PANE_WAIT)
        return shown or ""

    def _series_text(self) -> str | None:
        page = event_page(self._gateway.snapshot())
        return (series_pattern(page) or None) if page is not None else None


def offers_tracking(page: Node) -> bool:
    return (
        page.find(lambda node: node.role == "AXButton" and normalize(node.label()) == "tracking")
        is not None
    )
