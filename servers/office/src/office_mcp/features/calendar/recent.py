from __future__ import annotations

import threading
from collections.abc import Callable, Iterable
from dataclasses import dataclass
from datetime import date

from office_mcp.features.calendar.models import (
    CalendarEvent,
    DateRange,
    EventListing,
    EventQuery,
    sort_key,
)

LIFETIME_SECONDS = 60.0
CAPACITY = 12


@dataclass(frozen=True)
class KeptWeek:
    span: DateRange
    events: tuple[CalendarEvent, ...]
    read_at: float


class RecentWeeks:
    def __init__(
        self,
        clock: Callable[[], float],
        lifetime: float = LIFETIME_SECONDS,
        on_clear: Callable[[], None] = lambda: None,
        changed_ago: Callable[[], float | None] = lambda: None,
    ) -> None:
        self._clock = clock
        self._lifetime = lifetime
        self._on_clear = on_clear
        self._changed_ago = changed_ago
        self._weeks: tuple[KeptWeek, ...] = ()
        self._lock = threading.Lock()

    def keep(self, span: DateRange, events: Iterable[CalendarEvent]) -> None:
        week = KeptWeek(span, tuple(events), self._clock())
        with self._lock:
            others = [kept for kept in self._fresh() if kept.span != span]
            self._weeks = (*others, week)[-CAPACITY:]

    def clear(self) -> None:
        with self._lock:
            self._weeks = ()
        self._on_clear()

    def answer(self, query: EventQuery) -> EventListing | None:
        with self._lock:
            weeks = self._fresh()
        needed = covering(weeks, query.first, query.last)
        if needed is None:
            return None
        found = {event.id: event for week in needed for event in week.events}
        events = tuple(sorted(filter(query.covers, found.values()), key=sort_key))
        age = self._clock() - min(week.read_at for week in needed)
        return EventListing(query, events, age_seconds=round(age))

    def _fresh(self) -> tuple[KeptWeek, ...]:
        changed = self._changed_ago()
        lifetime = self._lifetime if changed is None else min(self._lifetime, changed)
        oldest = self._clock() - lifetime
        return tuple(week for week in self._weeks if week.read_at > oldest)


def covering(weeks: Iterable[KeptWeek], first: date, last: date) -> list[KeptWeek] | None:
    chosen: list[KeptWeek] = []
    day = first
    for week in sorted(weeks, key=lambda kept: kept.span.first):
        if day > last:
            break
        if week.span.contains(day):
            chosen.append(week)
            day = week.span.shifted(1).last
    return chosen if day > last else None
