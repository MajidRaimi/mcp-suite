from __future__ import annotations

import re
from collections.abc import Sequence
from dataclasses import dataclass
from datetime import date
from typing import Any

from office_mcp.features.outlook.mail.triage import is_from_owner
from office_mcp.features.outlook.models import Summary
from office_mcp.features.outlook.service import recency
from office_mcp.shared.text import normalize

REPLY_PREFIXES = re.compile(r"^(?:(?:re|fw|fwd|aw|wg)\s*:\s*)+", re.IGNORECASE)
TITLE_SEPARATOR = ", "


@dataclass(frozen=True)
class FollowUp:
    key: str
    subject: str
    sent_date: str
    to_preview: str
    days_waiting: int

    def to_record(self) -> dict[str, Any]:
        return {
            "key": self.key,
            "subject": self.subject,
            "sent_date": self.sent_date,
            "to_preview": self.to_preview,
            "days_waiting": self.days_waiting,
        }


def split_title(title: str) -> tuple[str, str]:
    people, separator, subject = title.partition(TITLE_SEPARATOR)
    return (people, subject) if separator else ("", title)


def subject_key(subject: str) -> str:
    return normalize(REPLY_PREFIXES.sub("", subject.strip()))


def title_parts(title: str) -> tuple[str, ...]:
    return tuple(subject_key(part) for part in title.split(TITLE_SEPARATOR))


def answers(reply: tuple[str, ...], sent: tuple[str, ...]) -> bool:
    longest = min(1, len(sent) - 1)
    for start in range(longest, len(sent)):
        subject = sent[start:]
        if reply[-len(subject) :] != subject:
            continue
        if start == longest or set(sent[:start]) & set(reply[: -len(subject)]):
            return True
    return False


def received(
    inbox: Sequence[Summary], owner_email: str | None
) -> list[tuple[tuple[str, ...], tuple[str, int]]]:
    return [
        (title_parts(summary.title), recency(summary))
        for summary in inbox
        if summary.date is not None and not is_from_owner(summary, owner_email)
    ]


def follow_ups(
    sent: Sequence[Summary],
    inbox: Sequence[Summary],
    owner_email: str | None,
    today: date,
    min_days: int,
    max_days: int,
) -> list[FollowUp]:
    replies = received(inbox, owner_email)
    seen: set[str] = set()
    waiting: list[FollowUp] = []
    for summary in sorted(sent, key=recency, reverse=True):
        to_preview, subject = split_title(summary.title)
        key = subject_key(subject)
        if summary.date is None or not key or key in seen:
            continue
        seen.add(key)
        days = (today - date.fromisoformat(summary.date)).days
        parts = title_parts(summary.title)
        answered = any(
            stamp > recency(summary) and answers(reply, parts) for reply, stamp in replies
        )
        if answered or not min_days <= days <= max_days:
            continue
        waiting.append(FollowUp(summary.key, subject, summary.date, to_preview, days))
    return sorted(waiting, key=lambda item: item.days_waiting, reverse=True)
