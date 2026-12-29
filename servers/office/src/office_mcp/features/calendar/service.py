from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass, replace
from datetime import date, tzinfo

from office_mcp.features.calendar.cards import EventCards, pick_event
from office_mcp.features.calendar.gateway import (
    CalendarGateway,
    CalendarScope,
    CalendarScopeFactory,
)
from office_mcp.features.calendar.grid import buttons_for, calendar_owner, event_buttons
from office_mcp.features.calendar.locations import EventLocations, require_event_id
from office_mcp.features.calendar.models import (
    CalendarEvent,
    EventDetails,
    EventListing,
    EventPage,
    EventQuery,
    Peek,
    RsvpRequest,
    RsvpResult,
    sort_key,
)
from office_mcp.features.calendar.navigation import CalendarNavigator, CalendarPage
from office_mcp.features.calendar.pages import EventPages
from office_mcp.features.calendar.peek import is_own_event, parse_peek
from office_mcp.features.calendar.recent import RecentWeeks
from office_mcp.features.calendar.rsvp import Responder, RsvpPolicy
from office_mcp.shared.drafts import TextGuard
from office_mcp.shared.errors import (
    AmbiguousTargetError,
    CleanupError,
    ElementNotFoundError,
    TargetError,
    UiTimeoutError,
    error_text,
)
from office_mcp.shared.node import Node
from office_mcp.shared.recipients import RecipientGuard
from office_mcp.shared.runner import Deadline
from office_mcp.shared.scope import ScopeOptions
from office_mcp.shared.text import normalize
from office_mcp.shared.waiting import Waiter

MAX_DAYS = 31
MAX_LIMIT = 300
READ_OPTIONS = ScopeOptions(foreground=False)
RESPOND_OPTIONS = ScopeOptions(foreground=True)
PAGE_FAILED = (
    "the full event page could not be read, so attendees, notes and the join link may be missing"
)


def event_query(
    start: str | None, days: int, include_canceled: bool, limit: int, today: date
) -> EventQuery:
    if not 1 <= days <= MAX_DAYS:
        raise TargetError(f"days must be between 1 and {MAX_DAYS}")
    if not 1 <= limit <= MAX_LIMIT:
        raise TargetError(f"limit must be between 1 and {MAX_LIMIT}")
    return EventQuery(parse_start(start, today), days, include_canceled, limit)


def parse_start(start: str | None, today: date) -> date:
    if start is None or not start.strip():
        return today
    try:
        return date.fromisoformat(start.strip())
    except ValueError as error:
        raise TargetError("start must be an ISO date such as 2026-11-15") from error


def select_events(events: list[CalendarEvent], query: EventQuery) -> list[CalendarEvent]:
    kept = sorted((event for event in events if query.covers(event)), key=sort_key)
    return kept[: query.limit]


def is_owned(peek: Peek, page: EventPage | None, event: CalendarEvent, owner: str) -> bool:
    organizer = (page.organizer if page else "") or peek.organizer or event.organizer
    if not organizer:
        return page is not None
    return bool(owner) and normalize(organizer) == normalize(owner)


@dataclass(frozen=True)
class CalendarDeps:
    gateway: CalendarGateway
    scope: CalendarScopeFactory
    waiter: Waiter
    today: Callable[[], date]
    zone: tzinfo
    recipients: RecipientGuard
    guard: TextGuard
    recent: RecentWeeks | None = None


class CalendarService:
    def __init__(self, deps: CalendarDeps, locations: EventLocations | None = None) -> None:
        self._deps = deps
        self._locations = locations or EventLocations()
        self._cards = EventCards(deps.gateway, deps.waiter)
        self._recent = deps.recent or RecentWeeks(deps.waiter.clock)
        self._policy = RsvpPolicy(deps.recipients, deps.guard)

    def events(
        self,
        start: str | None,
        days: int,
        include_canceled: bool,
        limit: int,
        deadline: Deadline,
    ) -> list[CalendarEvent]:
        query = self.query(start, days, include_canceled, limit)
        return select_events(list(self.listing(query, deadline).events), query)

    def query(self, start: str | None, days: int, include_canceled: bool, limit: int) -> EventQuery:
        return event_query(start, days, include_canceled, limit, self._deps.today())

    def listing(self, query: EventQuery, deadline: Deadline) -> EventListing:
        def work(scope: CalendarScope) -> EventListing:
            navigator = self._navigator(scope, deadline)
            page = navigator.show_week(navigator.open(), query.first)
            found, notes = self._read_page(page), [page.note]
            while page.range.last < query.last:
                page = navigator.next_week(page)
                known = {event.id for event in found}
                found.extend(event for event in self._read_page(page) if event.id not in known)
                notes.append(page.note)
            chosen = tuple(sorted(filter(query.covers, found), key=sort_key))
            return EventListing(query, chosen, tuple(note for note in notes if note))

        listing, warnings = self._reading(work)
        return replace(listing, warnings=(*listing.warnings, *warnings))

    def recent(self, query: EventQuery) -> EventListing | None:
        return self._recent.answer(query)

    def event(self, event: str, deadline: Deadline) -> EventDetails:
        event_id = require_event_id(event)
        day = self._locations.day_of(event_id)

        def work(scope: CalendarScope) -> EventDetails:
            page = self._week_of(scope, deadline, day)
            found, button = pick_event(page.root, self._deps.zone, event_id)
            card = self._cards.open(scope.cleanup, button, found)
            return self._details(scope, deadline, found, card, calendar_owner(page.root))

        details, warnings = self._reading(work)
        return replace(details, warnings=(*details.warnings, *warnings))

    def _details(
        self,
        scope: CalendarScope,
        deadline: Deadline,
        event: CalendarEvent,
        card: Node,
        owner: str,
    ) -> EventDetails:
        peek = parse_peek(card)
        pages = EventPages(self._deps.gateway, self._deps.waiter, deadline)
        page: EventPage | None = None
        warnings: tuple[str, ...] = ()
        try:
            page = pages.read(scope.cleanup, card, event.recurring)
        except (ElementNotFoundError, UiTimeoutError) as failure:
            warnings = (f"{PAGE_FAILED}: {error_text(failure)}",)
        owned = is_own_event(card) or is_owned(peek, page, event, owner)
        return EventDetails(event, peek, page, owned, warnings)

    def _reading[T](self, work: Callable[[CalendarScope], T]) -> tuple[T, tuple[str, ...]]:
        results: list[T] = []
        try:
            with self._deps.scope(READ_OPTIONS) as scope:
                results.append(work(scope))
        except CleanupError as failure:
            if not results:
                raise
            return results[0], (error_text(failure),)
        return results[0], ()

    def respond(self, request: RsvpRequest, deadline: Deadline) -> RsvpResult:
        review = self._policy.review(request)
        day = self._locations.day_of(request.event_id)
        with self._deps.scope(RESPOND_OPTIONS) as scope:
            page = self._week_of(scope, deadline, day)
            event, button = pick_event(page.root, self._deps.zone, request.event_id)
            peek = self._cards.open(scope.cleanup, button, event)
            responder = Responder(
                self._deps.gateway,
                self._deps.waiter,
                self._cards,
                self._deps.guard,
                event,
                self._collect(page),
                deadline,
                lambda: self._reopen(scope, request.event_id),
            )
            act = responder.rehearse if request.dry_run else responder.respond
            try:
                outcome = act(scope.cleanup, peek, request, review)
            finally:
                self._recent.clear()
        return RsvpResult(request, outcome, review, scope.focus)

    def _navigator(self, scope: CalendarScope, deadline: Deadline) -> CalendarNavigator:
        deps = self._deps
        return CalendarNavigator(deps.gateway, deps.waiter, scope, deadline, deps.today)

    def _week_of(self, scope: CalendarScope, deadline: Deadline, day: date) -> CalendarPage:
        navigator = self._navigator(scope, deadline)
        return navigator.show_week(navigator.open(), day)

    def _collect(self, page: CalendarPage) -> list[CalendarEvent]:
        events = [event for event, _node in event_buttons(page.root, self._deps.zone)]
        self._locations.remember(events)
        return events

    def _read_page(self, page: CalendarPage) -> list[CalendarEvent]:
        events = self._collect(page)
        if not page.note:
            self._recent.keep(page.range, events)
        return events

    def _reopen(self, scope: CalendarScope, event_id: str) -> Node | None:
        self._cards.close()
        matches = buttons_for(self._deps.gateway.snapshot(), self._deps.zone, event_id)
        if not matches:
            return None
        if len(matches) > 1:
            raise AmbiguousTargetError("several events now share this id", [])
        return self._cards.open(scope.cleanup, matches[0][1], matches[0][0])
