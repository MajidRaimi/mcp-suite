from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass

from office_mcp.features.people.models import OrgChart, OrgRequest
from office_mcp.shared.text import normalize

LIFETIME_SECONDS = 600.0
CAPACITY = 50


@dataclass(frozen=True)
class Entry:
    chart: OrgChart
    expires_at: float


class ChartCache:
    def __init__(self, clock: Callable[[], float], lifetime: float = LIFETIME_SECONDS) -> None:
        self._clock = clock
        self._lifetime = lifetime
        self._entries: dict[tuple[str, OrgRequest], Entry] = {}

    def get(self, person: str | None, request: OrgRequest) -> OrgChart | None:
        entry = self._entries.get(cache_key(person, request))
        if entry is None or entry.expires_at <= self._clock():
            return None
        return entry.chart.from_cache()

    def put(self, person: str | None, request: OrgRequest, chart: OrgChart) -> None:
        now = self._clock()
        alive = {key: entry for key, entry in self._entries.items() if entry.expires_at > now}
        self._entries = dict(list(alive.items())[-(CAPACITY - 1) :])
        self._entries[cache_key(person, request)] = Entry(chart, now + self._lifetime)


def cache_key(person: str | None, request: OrgRequest) -> tuple[str, OrgRequest]:
    return normalize(person or ""), request
