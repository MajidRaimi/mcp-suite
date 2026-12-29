from __future__ import annotations

from collections.abc import Sequence
from dataclasses import dataclass
from datetime import date, timedelta
from enum import StrEnum

from office_mcp.features.outlook.models import Summary
from office_mcp.shared.errors import TargetError
from office_mcp.shared.text import normalize

NOTHING_ASKED = "pass a query or at least one filter"
DATES_REVERSED = "since is after until"
QUOTE = '"'
WORDS_ONLY = "Outlook did not apply the filter, so these results are for the words only"


class AppliedBy(StrEnum):
    OUTLOOK = "outlook"
    CHECKED = "outlook, checked on every result"
    STORE = "checked on every mail kept on this Mac"


@dataclass(frozen=True)
class SearchFilters:
    sender: str | None = None
    recipient: str | None = None
    subject: str | None = None
    since: date | None = None
    until: date | None = None
    has_attachments: bool | None = None
    unread: bool | None = None
    flagged: bool | None = None

    @property
    def checks_rows(self) -> bool:
        return any(value is AppliedBy.CHECKED for value in self.applied().values())

    def applied(self) -> dict[str, AppliedBy]:
        by_outlook = {"sender": self.sender, "recipient": self.recipient, "subject": self.subject}
        checked = {
            "since": self.since,
            "until": self.until,
            "has_attachments": self.has_attachments,
            "unread": self.unread,
            "flagged": self.flagged,
        }
        return {
            **{name: AppliedBy.OUTLOOK for name, value in by_outlook.items() if value},
            **{name: AppliedBy.CHECKED for name, value in checked.items() if value is not None},
        }

    def applied_here(self) -> dict[str, AppliedBy]:
        return dict.fromkeys(self.applied(), AppliedBy.STORE)

    def typed(self, query: str) -> str:
        if self.since is not None and self.until is not None and self.since > self.until:
            raise TargetError(DATES_REVERSED)
        words = [
            query.strip(),
            named("from", self.sender),
            named("to", self.recipient),
            named("subject", self.subject),
            received(self.since, self.until),
            switched("hasattachments", self.has_attachments),
            switched("isread", None if self.unread is None else not self.unread),
            switched("isflagged", self.flagged),
        ]
        typed = " ".join(word for word in words if word)
        if not typed:
            raise TargetError(NOTHING_ASKED)
        return typed

    def fits(self, summary: Summary) -> bool:
        if self.has_attachments is not None and summary.has_attachments != self.has_attachments:
            return False
        if self.unread is not None and summary.unread != self.unread:
            return False
        if self.flagged is not None and summary.flagged != self.flagged:
            return False
        return self._fits_days(summary.date)

    def _fits_days(self, day: str | None) -> bool:
        if self.since is None and self.until is None:
            return True
        if day is None:
            return False
        after = self.since is None or day >= self.since.isoformat()
        return after and (self.until is None or day <= self.until.isoformat())

    def subject_missed(self, summaries: Sequence[Summary]) -> bool:
        wanted = normalize(unquoted(self.subject or ""))
        if not wanted or not summaries:
            return False
        return not any(wanted in normalize(summary.title) for summary in summaries)


def unquoted(text: str) -> str:
    return " ".join(text.replace(QUOTE, " ").split())


def named(prefix: str, value: str | None) -> str:
    text = unquoted(value or "")
    if not text:
        return ""
    return f"{prefix}:{QUOTE}{text}{QUOTE}" if " " in text else f"{prefix}:{text}"


def switched(prefix: str, value: bool | None) -> str:
    if value is None:
        return ""
    return f"{prefix}:{'yes' if value else 'no'}"


def received(since: date | None, until: date | None) -> str:
    if since is not None and until is not None:
        return f"received:{since.isoformat()}..{until.isoformat()}"
    if since is not None:
        return f"received>={since.isoformat()}"
    if until is not None:
        return f"received<{(until + timedelta(days=1)).isoformat()}"
    return ""


def left_out(count: int) -> str:
    noun = "result" if count == 1 else "results"
    return f"{count} {noun} did not show the filters that were asked for and were left out"


def filter_day(name: str, text: str | None) -> date | None:
    if text is None:
        return None
    try:
        return date.fromisoformat(text.strip())
    except ValueError as error:
        raise TargetError(f"{name} must be a real day like 2026-03-31, not {text!r}") from error
