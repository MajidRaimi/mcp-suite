from __future__ import annotations

import re
from datetime import datetime, tzinfo

from office_mcp.features.teams.chats.models import Chat
from office_mcp.features.teams.loading import (
    FILL_WAIT,
    UNSURE_QUIET_SECONDS,
    Compared,
    QuietNeeded,
)
from office_mcp.features.teams.messages.parse import parse_messages
from office_mcp.shared.node import Node
from office_mcp.shared.text import normalize

CLOCK_LABEL = re.compile(r"(?P<hour>\d{1,2}):(?P<minute>\d{2})(?:\s*(?P<half>[ap])\.?m\.?)?")
SENDER = re.compile(r"^[^:]{1,60}:\s+")
SHORT_QUIET_SECONDS = 0.3
MESSAGES_QUIET = {
    Compared.UNKNOWN: 0.7,
    Compared.LESS_THAN_BEFORE: 2.0,
    Compared.ALL_SEEN_BEFORE: 0.45,
}
NO_PREVIEW_QUIET_SECONDS = 1.2
COMPARED_CHARS = 40
HALF_DAY = 12


def quiet_for_newest(limit: int | None, chat: Chat, zone: tzinfo) -> QuietNeeded:
    def needed(pane: Node, compared: Compared) -> float:
        messages = parse_messages(pane, zone)
        if not messages:
            return FILL_WAIT if chat.preview else NO_PREVIEW_QUIET_SECONDS
        if not is_listed_time(messages[-1].sent_at, chat):
            return UNSURE_QUIET_SECONDS
        if limit is None or len(messages) < limit:
            return MESSAGES_QUIET[compared]
        return 0.0 if is_listed_text(messages[-1].text, chat) else SHORT_QUIET_SECONDS

    return needed


def is_listed_time(sent_at: str, chat: Chat) -> bool:
    try:
        sent = datetime.fromisoformat(sent_at)
    except ValueError:
        return False
    if chat.last_active != sent.date().isoformat():
        return False
    clock = clock_of(chat.time_label)
    return clock is None or clock == (sent.hour, sent.minute)


def is_behind_list(sent_at: str, chat: Chat) -> bool:
    try:
        sent = datetime.fromisoformat(sent_at)
    except ValueError:
        return False
    day = sent.date().isoformat()
    if chat.last_active is None:
        return False
    if day != chat.last_active:
        return day < chat.last_active
    clock = clock_of(chat.time_label)
    return clock is not None and (sent.hour, sent.minute) < clock


def is_listed_text(text: str, chat: Chat) -> bool:
    listed = normalize(chat.preview)
    if chat.from_me or chat.kind != "chat":
        listed = SENDER.sub("", listed, count=1)
    head = listed.rstrip("….")[:COMPARED_CHARS].strip()
    return bool(head) and normalize(text).startswith(head)


def clock_of(label: str) -> tuple[int, int] | None:
    match = CLOCK_LABEL.fullmatch(label.strip().casefold())
    if match is None:
        return None
    hour = int(match["hour"])
    if match["half"] is not None:
        hour = hour % HALF_DAY + (HALF_DAY if match["half"] == "p" else 0)
    return hour, int(match["minute"])
