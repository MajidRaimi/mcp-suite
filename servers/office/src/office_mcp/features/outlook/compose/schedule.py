from __future__ import annotations

import re
from datetime import datetime, timedelta
from typing import Protocol

from office_mcp.features.outlook.compose.gateway import ComposeSurface
from office_mcp.shared.errors import ComposeError

MIN_AHEAD = timedelta(minutes=5)
MONTH_NAMES = (
    "January",
    "February",
    "March",
    "April",
    "May",
    "June",
    "July",
    "August",
    "September",
    "October",
    "November",
    "December",
)
NOTICE = re.compile(
    r"scheduled to be sent at\s+(?P<day>\d{1,2})/(?P<month>\d{1,2})/(?P<year>\d{4}),?\s+"
    r"(?P<hour>\d{1,2}):(?P<minute>\d{2})(?:\s*(?P<half>[AP]M))?",
    re.IGNORECASE,
)
SEND_AT_FORMAT = "send_at takes a local time such as 2027-01-05T09:30"
REACH_NOTE = "Outlook's own dialog can be driven only for today and tomorrow"


class ScheduleGateway(Protocol):
    def prepare(self, surface: ComposeSurface, when: datetime) -> object: ...

    def confirm(self, dialog: object) -> None: ...

    def is_open(self, surface: ComposeSurface) -> bool: ...

    def cancel(self, surface: ComposeSurface) -> None: ...

    def scheduled_notice(self) -> str: ...

    def cancel_send(self) -> None: ...


def parse_send_at(text: str, now: datetime) -> datetime | None:
    if not text.strip():
        return None
    try:
        asked = datetime.fromisoformat(text.strip())
    except ValueError as error:
        raise ComposeError(f"{SEND_AT_FORMAT}, not {text[:40]!r}") from error
    when = asked if asked.tzinfo is not None else asked.replace(tzinfo=now.tzinfo)
    if when.second or when.microsecond:
        raise ComposeError("send_at is a time in whole minutes")
    if when - now < MIN_AHEAD:
        raise ComposeError("send_at must be at least 5 minutes ahead, so nothing was scheduled")
    if (when.astimezone(now.tzinfo).date() - now.date()).days > 1:
        raise ComposeError(
            f"send_at can be today or tomorrow at most ({REACH_NOTE}), so nothing was scheduled. "
            "For a later day, keep it with outlook_draft_save"
        )
    return when


def names_day(shown: str, when: datetime) -> bool:
    words = re.findall(r"\w+", shown)
    return str(when.day) in words and MONTH_NAMES[when.month - 1] in words


def notice_time(notice: str) -> datetime | None:
    found = NOTICE.search(notice)
    if found is None:
        return None
    hour = int(found["hour"])
    half = (found["half"] or "").upper()
    if half:
        hour = hour % 12 + (12 if half == "PM" else 0)
    try:
        return datetime(
            int(found["year"]), int(found["month"]), int(found["day"]), hour, int(found["minute"])
        )
    except ValueError:
        return None


def is_scheduled_for(notice: str, when: datetime) -> bool:
    return notice_time(notice) == when.replace(tzinfo=None)
