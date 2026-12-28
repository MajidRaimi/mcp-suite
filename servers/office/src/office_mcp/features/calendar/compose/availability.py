from __future__ import annotations

from collections.abc import Sequence
from dataclasses import dataclass, replace
from datetime import datetime, time, timedelta, tzinfo
from typing import Any

from office_mcp.features.calendar.compose.dates import minutes_of
from office_mcp.features.calendar.compose.desk import ComposeDeps, EventDesk
from office_mcp.features.calendar.compose.editor import EventForm
from office_mcp.features.calendar.compose.models import Attendee, Span
from office_mcp.features.calendar.compose.page import Section
from office_mcp.features.calendar.compose.people import difference
from office_mcp.features.calendar.compose.presence import SlotReading
from office_mcp.features.calendar.compose.requests import (
    addresses,
    is_date_only,
    parse_day,
    parse_moment,
    require_distinct,
)
from office_mcp.features.calendar.compose.scheduler import Scheduler
from office_mcp.features.calendar.paging import fitting
from office_mcp.features.calendar.parse import at_minutes
from office_mcp.shared.errors import (
    ActionNotVerifiedError,
    CleanupError,
    TargetError,
    error_text,
)
from office_mcp.shared.runner import Deadline
from office_mcp.shared.scope import ScopeOptions

DAY_START = time(9)
DAY_END = time(17)
MIN_DURATION = 5
MAX_DURATION = 480
STEP_MINUTES = 30
MAX_DAYS = 14
MAX_SLOTS = 120
MAX_PEOPLE = 20
AVAILABILITY_OPTIONS = ScopeOptions(foreground=True)


@dataclass(frozen=True)
class AvailabilityQuery:
    people: tuple[str, ...]
    slots: tuple[Span, ...]
    duration_minutes: int
    truncated: bool = False


@dataclass(frozen=True)
class Availability:
    query: AvailabilityQuery
    people: tuple[Attendee, ...]
    slots: tuple[SlotReading, ...]
    warnings: tuple[str, ...] = ()

    @property
    def truncated(self) -> bool:
        return self.query.truncated or len(self.slots) < len(self.query.slots)

    def to_record(self) -> dict[str, Any]:
        slots = fitting([slot.to_record() for slot in self.slots])
        return {
            "people": [person.to_record() for person in self.people],
            "duration_minutes": self.query.duration_minutes,
            "slots": slots,
            "everyone_free": [slot["start"] for slot in slots if slot["all_free"]],
            "truncated": self.truncated or len(slots) < len(self.slots),
            "warnings": list(self.warnings),
        }


def availability_query(
    zone: tzinfo, people: Sequence[str], start: str, end: str, duration_minutes: int
) -> AvailabilityQuery:
    wanted = addresses("people", people)
    if not 1 <= len(wanted) <= MAX_PEOPLE:
        raise TargetError(f"people must hold 1 to {MAX_PEOPLE} email addresses")
    require_distinct(wanted)
    if not MIN_DURATION <= duration_minutes <= MAX_DURATION:
        raise TargetError(f"duration_minutes must be between {MIN_DURATION} and {MAX_DURATION}")
    first, last = window(zone, start, end)
    slots = daily_slots(first, last, zone, duration_minutes)
    if not slots:
        raise TargetError("no slot of that length fits between start and end")
    return AvailabilityQuery(
        wanted, tuple(slots[:MAX_SLOTS]), duration_minutes, len(slots) > MAX_SLOTS
    )


def window(zone: tzinfo, start: str, end: str) -> tuple[datetime, datetime]:
    first = edge("start", start, DAY_START, zone)
    last = edge("end", end, DAY_END, zone)
    if last <= first:
        raise TargetError("end must be after start")
    if last.date() - first.date() >= timedelta(days=MAX_DAYS):
        raise TargetError(f"ask for at most {MAX_DAYS} days")
    if last.time() <= first.time():
        raise TargetError(
            "start and end give the hours to check on each day, so the end hour must be later "
            "than the start hour (for example 2026-11-15T09:00 to 2026-11-17T17:00)"
        )
    return first, last


def edge(name: str, text: str, default: time, zone: tzinfo) -> datetime:
    if is_date_only(text):
        return datetime.combine(parse_day(name, text, zone).date(), default, tzinfo=zone)
    return parse_moment(name, text, zone)


def daily_slots(first: datetime, last: datetime, zone: tzinfo, duration_minutes: int) -> list[Span]:
    step = min(STEP_MINUTES, duration_minutes)
    opening, closing = minutes_of(first), minutes_of(last)
    days = (last.date() - first.date()).days + 1
    return [
        Span(at_minutes(day, start, zone), at_minutes(day, start + duration_minutes, zone))
        for day in (first.date() + timedelta(days=offset) for offset in range(days))
        for start in range(opening, closing - duration_minutes + 1, step)
    ]


class AvailabilityReader:
    def __init__(self, deps: ComposeDeps) -> None:
        self._deps = deps

    def find(self, query: AvailabilityQuery, deadline: Deadline) -> Availability:
        self._deps.recipients.require_emails(query.people)
        results: list[Availability] = []
        try:
            with self._deps.scope(AVAILABILITY_OPTIONS) as scope:
                desk = EventDesk(self._deps, scope, deadline)
                results.append(self._find(desk, query, deadline))
        except CleanupError as failure:
            if not results:
                raise
            return replace(results[0], warnings=(*results[0].warnings, error_text(failure)))
        return results[0]

    def _find(self, desk: EventDesk, query: AvailabilityQuery, deadline: Deadline) -> Availability:
        desk.open()
        form = desk.form()
        form.open_new()
        form.people.add(Section.REQUIRED, query.people)
        people = self._read_people(form, query)
        shape = form.clock.sure_shape() or form.clock.write(query.slots[0])
        scheduler = Scheduler(self._deps.form, desk.waiter, shape, people)
        scheduler.open()
        slots, warnings = scheduler.read_all(query.slots, deadline)
        form.discard()
        return Availability(query, people, slots, warnings)

    @staticmethod
    def _read_people(form: EventForm, query: AvailabilityQuery) -> tuple[Attendee, ...]:
        people = form.people.read(Section.REQUIRED)
        problem = difference([person.address for person in people], query.people)
        if problem:
            raise ActionNotVerifiedError(f"the attendees do not match the request: {problem}")
        return people
