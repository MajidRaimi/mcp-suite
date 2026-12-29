from __future__ import annotations

import json
from typing import Any

from office_mcp.features.calendar.models import EventListing
from office_mcp.shared.errors import TargetError

MAX_CHARACTERS = 40_000
RESULT_INDENT = 2
TEAMS = "teams_window"
STORE = "outlook_store"


def checked_offset(offset: int, name: str) -> int:
    if offset < 0:
        raise TargetError(f"{name} must be 0 or more")
    return offset


def events_record(listing: EventListing, offset: int, source: str = TEAMS) -> dict[str, Any]:
    query = listing.query
    shown = fitting([event.to_record() for event in listing.events[offset:][: query.limit]])
    following = offset + len(shown)
    truncated = following < len(listing.events)
    return {
        "start": query.first.isoformat(),
        "end": query.last.isoformat(),
        "total": len(listing.events),
        "events": shown,
        "truncated": truncated,
        "next_offset": following if truncated else None,
        "age_seconds": listing.age_seconds,
        "source": source,
        "warnings": list(listing.warnings),
    }


def fitting(records: list[dict[str, Any]]) -> list[dict[str, Any]]:
    used = 0
    for count, record in enumerate(records):
        used += len(json.dumps([[record]], ensure_ascii=False, indent=RESULT_INDENT))
        if used > MAX_CHARACTERS and count > 0:
            return records[:count]
    return records
