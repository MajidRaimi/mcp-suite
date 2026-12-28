from __future__ import annotations

from collections.abc import Callable, Iterable
from dataclasses import dataclass

from office_mcp.features.calendar.grid import (
    calendar_view,
    event_buttons,
    loaded_status,
    shown_range,
)
from office_mcp.features.calendar.identity import zone_of
from office_mcp.features.calendar.models import CalendarEvent, DateRange, EventTitle
from office_mcp.features.calendar.parse import parse_event_title
from office_mcp.shared.node import Node

QUIET_SECONDS = 1.5
EMPTY_SECONDS = 3.0
MISSING_SECONDS = 5.0


@dataclass(frozen=True)
class WeekReading:
    root: Node
    range: DateRange
    labels: tuple[str, ...]
    announced: int | None

    @property
    def confirmed(self) -> bool:
        return self.announced is not None and 0 < self.announced == len(self.labels)

    @property
    def missing(self) -> int:
        return max(0, (self.announced or 0) - len(self.labels))

    @property
    def note(self) -> str:
        if not self.missing:
            return ""
        return (
            f"Teams counts {self.announced} events for {self.range.describe()} but only "
            f"{len(self.labels)} could be read"
        )


def read_week(root: Node) -> WeekReading | None:
    shown = shown_range(root)
    grid = calendar_view(root)
    if shown is None or grid is None:
        return None
    labels: list[str] = []
    for node in grid.walk():
        title = parse_event_title(node.title or node.label()) if node.role == "AXButton" else None
        if title is None:
            continue
        if not falls_in(title, shown):
            return None
        labels.append(node.title or node.label())
    status = loaded_status(root)
    announced = status.count if status is not None and status.range == shown else None
    return WeekReading(root, shown, tuple(labels), announced)


def falls_in(title: EventTitle, shown: DateRange) -> bool:
    return shown.overlaps(title.day, title.end_day)


class WeekWatch:
    def __init__(self, wanted: Callable[[DateRange], bool], clock: Callable[[], float]) -> None:
        self._wanted = wanted
        self._clock = clock
        self._since = 0.0
        self.latest: WeekReading | None = None

    def judge(self, root: Node) -> WeekReading | None:
        reading = read_week(root)
        if reading is None or not self._wanted(reading.range):
            self.latest = None
            return None
        if reading.confirmed:
            return reading
        if self.latest is None or self.latest.labels != reading.labels:
            self._since = self._clock()
        self.latest = reading
        return reading if self._clock() - self._since >= quiet_seconds(reading) else None


class AbsenceWatch:
    def __init__(
        self, event: CalendarEvent, seen: Iterable[CalendarEvent], clock: Callable[[], float]
    ) -> None:
        self._event = event
        self._before = max(1, alike(event, seen := tuple(seen)))
        self._others = {item.early_id for item in seen if item.subject != event.subject}
        self._week = WeekWatch(lambda shown: shown.contains(event.day), clock)

    def gone(self, root: Node) -> bool:
        if self._week.judge(root) is None:
            return False
        shown = [event for event, _node in event_buttons(root, zone_of(self._event))]
        fewer = alike(self._event, shown) < self._before
        return fewer and self._others <= {event.early_id for event in shown}


def alike(event: CalendarEvent, others: Iterable[CalendarEvent]) -> int:
    return sum(item.early_id == event.early_id for item in others)


def quiet_seconds(reading: WeekReading) -> float:
    if reading.missing:
        return MISSING_SECONDS
    return QUIET_SECONDS if reading.labels else EMPTY_SECONDS
