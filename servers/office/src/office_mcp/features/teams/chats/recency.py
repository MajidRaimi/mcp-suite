from __future__ import annotations

import re
from collections.abc import Iterable
from enum import StrEnum

from office_mcp.features.teams.chats.models import Chat

CLOCK_LABEL = re.compile(r"(?P<hour>\d{1,2}):(?P<minute>\d{2})(?:\s*(?P<half>[ap])\.?m\.?)?")
HALF_DAY = 12
MINUTES_PER_HOUR = 60
NO_CLOCK = -1


class ChatOrder(StrEnum):
    SECTION = "section"
    RECENT = "recent"


def label_minutes(label: str) -> int | None:
    match = CLOCK_LABEL.fullmatch(label.strip().casefold())
    if match is None:
        return None
    hour = int(match["hour"])
    if match["half"]:
        hour = hour % HALF_DAY + (HALF_DAY if match["half"] == "p" else 0)
    return hour * MINUTES_PER_HOUR + int(match["minute"])


def recency(chat: Chat) -> tuple[str, int]:
    minutes = label_minutes(chat.time_label)
    return chat.last_active or "", NO_CLOCK if minutes is None else minutes


def ordered(chats: Iterable[Chat], order: ChatOrder) -> list[Chat]:
    listed = list(chats)
    return sorted(listed, key=recency, reverse=True) if order is ChatOrder.RECENT else listed
