from __future__ import annotations

from collections import Counter
from collections.abc import Callable, Iterable, Iterator
from contextlib import contextmanager
from dataclasses import dataclass, replace
from datetime import date, tzinfo

from office_mcp.features.calendar.cards import EventCards, pick_event
from office_mcp.features.calendar.compose.editor import NOT_ORGANIZER, EventForm
from office_mcp.features.calendar.compose.gateway import FormGateway
from office_mcp.features.calendar.compose.models import Span
from office_mcp.features.calendar.gateway import (
    CalendarGateway,
    CalendarScope,
    CalendarScopeFactory,
)
from office_mcp.features.calendar.grid import (
    calendar_owner,
    event_buttons,
)
from office_mcp.features.calendar.identity import same_span
from office_mcp.features.calendar.loading import AbsenceWatch
from office_mcp.features.calendar.locations import EventLocations
from office_mcp.features.calendar.models import CalendarEvent
from office_mcp.features.calendar.navigation import CalendarNavigator, CalendarPage
from office_mcp.features.calendar.parse import is_titled
from office_mcp.shared.drafts import TextGuard
from office_mcp.shared.errors import SendRefusedError, UiTimeoutError
from office_mcp.shared.node import Node
from office_mcp.shared.recipients import RecipientGuard
from office_mcp.shared.runner import Deadline
from office_mcp.shared.text import normalize
from office_mcp.shared.waiting import Waiter

DISCARD_FORM = "discard the Teams event form"
FORM_POLL = 0.15
FINAL_RESERVE = 25.0
CHECK_RESERVE = 5.0
APPEAR_WAIT = 12.0
GONE_WAIT = 25.0
LOOK_RESERVE = 18.0
OUT_OF_TIME = "filling in the event form took too long, so it was discarded; nothing was sent"
NO_TIME_TO_CHECK = "time ran out before the calendar could be checked"
WEEK_NOT_LOADED = (
    "{note}, so it could not be checked whether the event is already there; nothing was sent. "
    "Try again in a moment"
)


@dataclass(frozen=True)
class ComposeDeps:
    form: FormGateway
    calendar: CalendarGateway
    scope: CalendarScopeFactory
    waiter: Waiter
    today: Callable[[], date]
    zone: tzinfo
    recipients: RecipientGuard
    guard: TextGuard
    locations: EventLocations


class EventDesk:
    def __init__(self, deps: ComposeDeps, scope: CalendarScope, deadline: Deadline) -> None:
        self._deps = deps
        self._scope = scope
        self.waiter = replace(deps.waiter, poll=min(deps.waiter.poll, FORM_POLL), sleep=self._sleep)
        self.seen: tuple[CalendarEvent, ...] = ()
        self.owner = ""
        self._deadline = deadline
        self._checking = False
        self._cards = EventCards(deps.calendar, self.waiter)
        self._navigator = CalendarNavigator(deps.calendar, self.waiter, scope, deadline, deps.today)

    def open(self) -> Node:
        return self._navigator.open().root

    def show(self, day: date) -> CalendarPage:
        page = self._navigator.show_week(self._navigator.open(), day)
        self.seen = self._events(page.root)
        self.owner = calendar_owner(page.root)
        return page

    def show_complete(self, day: date) -> CalendarPage:
        page = self.show(day)
        if page.note:
            raise UiTimeoutError(WEEK_NOT_LOADED.format(note=page.note))
        return page

    def form(self) -> EventForm:
        self._deps.form.forget_page()
        form = EventForm(self._deps.form, self.waiter, self._deps.zone)
        self._scope.cleanup.push(DISCARD_FORM, form.discard_unless_committed)
        return form

    def locate(self, event_id: str) -> tuple[CalendarEvent, Node]:
        root = self.show(self._deps.locations.day_of(event_id)).root
        event, button = pick_event(root, self._deps.zone, event_id)
        if event.organizer and normalize(event.organizer) != normalize(self.owner):
            raise SendRefusedError(NOT_ORGANIZER)
        if event.canceled:
            raise SendRefusedError("this event is already canceled; nothing was sent")
        return event, button

    def open_card(self, button: Node, event: CalendarEvent) -> Node:
        return self._cards.open(self._scope.cleanup, button, event)

    def matching(self, subject: str, span: Span) -> list[CalendarEvent]:
        return [
            event
            for event in self._events(self._deps.calendar.snapshot())
            if is_titled(event.subject, subject) and same_span(event, span) and not event.canceled
        ]

    def await_event(
        self, subject: str, span: Span, before: Iterable[CalendarEvent]
    ) -> CalendarEvent | None:
        known = Counter(event.id for event in before)

        def added() -> CalendarEvent | None:
            found = self.matching(subject, span)
            counts = Counter(event.id for event in found)
            return next((event for event in found if counts[event.id] > known[event.id]), None)

        return self.waiter.until(added, APPEAR_WAIT)

    def settled_id(self, event: CalendarEvent) -> str:
        return event.id if event.organizer else event.id_as_organized_by(self.owner)

    def button_of(self, event: CalendarEvent) -> Node | None:
        ids = {event.id, self.settled_id(event)}
        shown = event_buttons(self._deps.calendar.snapshot(), self._deps.zone)
        found = [node for item, node in shown if item.id in ids]
        return found[0] if len(found) == 1 else None

    def await_gone(self, event: CalendarEvent, before: Iterable[CalendarEvent]) -> bool:
        watch = AbsenceWatch(event, before, self.waiter.clock)
        found = self.waiter.until(lambda: watch.gone(self._deps.calendar.snapshot()), GONE_WAIT)
        return bool(found)

    @contextmanager
    def checking(self) -> Iterator[None]:
        self._checking = True
        try:
            yield
        finally:
            self._checking = False

    def _sleep(self, seconds: float) -> None:
        if self._checking and self._deadline.remaining() <= CHECK_RESERVE:
            raise UiTimeoutError(NO_TIME_TO_CHECK)
        self._deps.waiter.sleep(seconds)

    def _events(self, root: Node) -> tuple[CalendarEvent, ...]:
        events = tuple(event for event, _button in event_buttons(root, self._deps.zone))
        self._deps.locations.remember(events)
        return events

    def can_look_again(self) -> bool:
        return self._deadline.remaining() > LOOK_RESERVE

    def require_time(self) -> None:
        if self._deadline.remaining() < FINAL_RESERVE:
            raise UiTimeoutError(OUT_OF_TIME)
