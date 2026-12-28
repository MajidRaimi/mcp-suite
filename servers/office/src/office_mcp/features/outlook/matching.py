from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import date, timedelta

from office_mcp.features.outlook.health import month_number, safe_date
from office_mcp.features.outlook.listing import EXPANDED, expanded_header_of
from office_mcp.features.outlook.models import Email, Summary
from office_mcp.shared.text import normalize

SUBJECT_PREFIX = re.compile(
    r"^(?:(?:re|fw|fwd|aw|wg|canceled|cancelled|accepted|declined|tentative)\s*:\s*)+"
)
SUBJECT_CHARS = 60
PREVIEW_CHARS = 40
SENT_CLOCK = re.compile(r"(?P<hour>\d{1,2}):(?P<minute>\d{2})(?::\d{2})?\s*(?P<half>[ap]m)?")
ROW_CLOCK = re.compile(r"^(?P<hour>\d{1,2}):(?P<minute>\d{2})\s*(?P<half>[ap]m)?$")
SENT_DATE = re.compile(
    r"\b(?:(?P<day>\d{1,2})\.?\s+(?P<month>[a-z]+)\.?"
    r"|(?P<month_first>[a-z]+)\.?\s+(?P<day_last>\d{1,2}))"
    r",?\s+(?P<year>\d{4})\b"
)
HALF_DAY = 12
NO_PREVIEW = "no message preview"
EXTERNAL_TIP = re.compile(
    r"^\s*You don.t often get email from \S+ Learn why this is important\s*", re.IGNORECASE
)
WORD_GAPS = re.compile(r"\W+")


@dataclass(frozen=True)
class PaneIdentity:
    subject: str
    sent: str
    sender: str
    lead: str

    def same_header(self, other: PaneIdentity) -> bool:
        return (self.subject, self.sent, self.sender) == (other.subject, other.sent, other.sender)


def bare_subject(text: str) -> str:
    return SUBJECT_PREFIX.sub("", normalize(text)).strip()


def subject_tail(title: str) -> str:
    return bare_subject(title.rsplit(", ", 1)[-1])


def same_conversation(selected: Summary, wanted: Summary) -> bool:
    if selected.key == wanted.key or expanded_header_of(selected, wanted):
        return True
    if selected.time_label != wanted.time_label:
        return False
    if subject_tail(selected.title) != subject_tail(wanted.title):
        return False
    if EXPANDED in selected.flags and EXPANDED in wanted.flags:
        return True
    return normalize(selected.preview)[:PREVIEW_CHARS] == normalize(wanted.preview)[:PREVIEW_CHARS]


def pane_identity(email: Email | None) -> PaneIdentity | None:
    if email is None:
        return None
    sender = email.sender.email if email.sender is not None else ""
    return PaneIdentity(email.subject, email.sent, sender, email.lead)


def subject_fits(email: Email, summary: Summary) -> bool:
    return letters(bare_subject(email.subject))[:SUBJECT_CHARS] in letters(summary.title)


def sent_fits(sent: str, summary: Summary, today: date) -> bool:
    shown = normalize(sent)
    row_clock = clock_of(ROW_CLOCK.match(normalize(summary.time_label)))
    header_clock = clock_of(SENT_CLOCK.search(shown))
    header_day = sent_day(shown, today)
    if header_day is None or header_day.isoformat() != summary.date:
        return False
    return row_clock is None or row_clock == header_clock


def names_a_clock(summary: Summary) -> bool:
    return clock_of(ROW_CLOCK.match(normalize(summary.time_label))) is not None


def sent_day(shown: str, today: date) -> date | None:
    if shown.startswith("today"):
        return today
    if shown.startswith("yesterday"):
        return today - timedelta(days=1)
    match = SENT_DATE.search(shown)
    if match is None:
        return None
    month = month_number(match["month"] or match["month_first"])
    day = int(match["day"] or match["day_last"])
    return safe_date(int(match["year"]), month, day) if month is not None else None


def clock_of(match: re.Match[str] | None) -> tuple[int, int] | None:
    if match is None:
        return None
    hour, minute = int(match["hour"]), int(match["minute"])
    half = match["half"]
    if half:
        hour = hour % HALF_DAY + (HALF_DAY if half == "pm" else 0)
    return hour, minute


def has_preview(summary: Summary) -> bool:
    return normalize(summary.preview) not in ("", NO_PREVIEW)


def preview_fits(email: Email, summary: Summary) -> bool:
    if not has_preview(summary):
        return True
    preview = letters(EXTERNAL_TIP.sub("", summary.preview))[:PREVIEW_CHARS]
    return not preview or preview in letters(email.lead)


def letters(text: str) -> str:
    return WORD_GAPS.sub("", normalize(text))
