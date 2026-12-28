from __future__ import annotations

import re
from dataclasses import dataclass
from enum import StrEnum
from typing import Any

from office_mcp.features.calendar.compose.dates import DATE_PART, DateShape, When, parse_when, plain
from office_mcp.features.calendar.compose.models import Span
from office_mcp.features.calendar.compose.page import BUTTON
from office_mcp.shared.node import Node

CLOCK = r"\d{1,2}:\d{2}(?:\s*[AaPp][Mm])?"
SLOT = re.compile(
    rf"^(?P<when>[^\W\d_]+\.?,?\s+{DATE_PART},?\s+{CLOCK} - {CLOCK})\. (?P<people>.+)$"
)


class Presence(StrEnum):
    FREE = "free"
    TENTATIVE = "tentative"
    BUSY = "busy"
    AWAY = "away"
    UNKNOWN = "unknown"


LOADING = "Status for {name} is being loaded"
PHRASES: dict[str, Presence] = {
    "is free": Presence.FREE,
    "may be attending another meeting": Presence.TENTATIVE,
    "is tentative": Presence.TENTATIVE,
    "is busy": Presence.BUSY,
    "is away": Presence.AWAY,
    "is out of office": Presence.AWAY,
    "is out of the office": Presence.AWAY,
    "is working elsewhere": Presence.AWAY,
}


@dataclass(frozen=True)
class SlotReading:
    span: Span
    organizer: Presence
    people: tuple[tuple[str, Presence], ...]

    @property
    def all_free(self) -> bool:
        statuses = (self.organizer, *(status for _address, status in self.people))
        return all(status is Presence.FREE for status in statuses)

    def to_record(self) -> dict[str, Any]:
        grouped = {
            presence.value: [address for address, status in self.people if status is presence]
            for presence in Presence
        }
        return {
            "start": self.span.start.isoformat(),
            "end": self.span.end.isoformat(),
            "all_free": self.all_free,
            "organizer": self.organizer.value,
            **grouped,
        }


def slot_text(grid: Node, wanted: When, shape: DateShape) -> str | None:
    for node in grid.walk():
        if node.role != BUTTON:
            continue
        match = SLOT.match(plain(node.label()))
        if match is not None and parse_when(match["when"], shape) == wanted:
            return match["people"]
    return None


def is_loading(name: str, text: str) -> bool:
    return LOADING.format(name=plain(name)).casefold() in text.casefold()


def presence_of(name: str, text: str) -> Presence:
    shown = plain(name)
    if not shown or is_loading(name, text):
        return Presence.UNKNOWN
    phrases = "|".join(re.escape(phrase) for phrase in PHRASES)
    pattern = re.compile(
        rf"(?:^|\. ){re.escape(shown)} (?P<phrase>{phrases})(?=\.(?: |$))", re.IGNORECASE
    )
    found = {PHRASES[match["phrase"].casefold()] for match in pattern.finditer(text)}
    return found.pop() if len(found) == 1 else Presence.UNKNOWN
