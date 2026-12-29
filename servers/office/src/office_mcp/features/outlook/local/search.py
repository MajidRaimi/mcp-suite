from __future__ import annotations

from collections.abc import Callable, Iterable
from dataclasses import dataclass, replace
from datetime import datetime, tzinfo

from office_mcp.features.outlook.local.layout import Detail, Recipient, StoredAttachment
from office_mcp.features.outlook.local.mailbox import Mailbox, MailRow
from office_mcp.features.outlook.local.words import Term, fold, terms_of
from office_mcp.features.outlook.mail.filters import SearchFilters
from office_mcp.features.outlook.models import Summary

ALL_RESULTS = "All Results"
PREVIEW_CHARS = 160


@dataclass(frozen=True)
class Question:
    words: tuple[Term, ...]
    sender: tuple[Term, ...]
    recipient: tuple[Term, ...]
    subject: tuple[Term, ...]
    filters: SearchFilters


@dataclass(frozen=True)
class Match:
    row: MailRow
    message: MailRow
    received: datetime


def question(query: str, filters: SearchFilters) -> Question:
    return Question(
        words=terms_of(query),
        sender=terms_of(filters.sender or ""),
        recipient=terms_of(filters.recipient or ""),
        subject=terms_of(filters.subject or ""),
        filters=filters,
    )


class MailSearch:
    def __init__(
        self,
        mailbox: Mailbox,
        people: Callable[[int], list[Recipient]],
        files: Callable[[int], list[StoredAttachment]],
        body: Callable[[int], str | None],
        zone: tzinfo,
    ) -> None:
        self._mailbox = mailbox
        self._people = people
        self._files = files
        self._body = body
        self._zone = zone
        self.without_text = 0

    def results(
        self, details: Iterable[Detail], folders: frozenset[int], asked: Question
    ) -> list[Match]:
        newest: dict[tuple[int, int], Match] = {}
        for detail in details:
            if detail.folder not in folders or detail.received is None:
                continue
            found = self._match(detail, detail.received, asked)
            key = (detail.conversation, detail.folder)
            if found is not None and (key not in newest or found.received > newest[key].received):
                newest[key] = found
        return sorted(newest.values(), key=lambda match: match.received, reverse=True)

    def _match(self, detail: Detail, received: datetime, asked: Question) -> Match | None:
        if not self._fits_days(received, asked.filters) or not self._fits_text(detail, asked):
            return None
        row = self._mailbox.row_of(detail)
        message = self._mailbox.message_row(detail, row.place) if row is not None else None
        if row is None or message is None or not fits_marks(row, message, asked.filters):
            return None
        return Match(row, message, received)

    def _fits_days(self, received: datetime, filters: SearchFilters) -> bool:
        day = received.astimezone(self._zone).date()
        after = filters.since is None or day >= filters.since
        return after and (filters.until is None or day <= filters.until)

    def _fits_text(self, detail: Detail, asked: Question) -> bool:
        subject = fold(detail.subject)
        sender = fold(f"{detail.sender_name} {detail.sender_address}")
        if not all_found(asked.subject, subject) or not all_found(asked.sender, sender):
            return False
        if not asked.words and not asked.recipient:
            return True
        people = fold(" ".join(f"{who.name} {who.address}" for who in self._people(detail.message)))
        if not all_found(asked.recipient, people):
            return False
        files = fold(" ".join(item.name for item in self._files(detail.message)))
        near = f"{subject}\n{sender}\n{people}\n{files}"
        left = tuple(word for word in asked.words if not word.found_in(near))
        if not left:
            return True
        body = self._body(detail.message)
        if body is None:
            self.without_text += 1
            body = fold(detail.preview)
        return all_found(left, body)


def all_found(terms: Iterable[Term], folded: str) -> bool:
    return all(term.found_in(folded) for term in terms)


def fits_marks(row: MailRow, message: MailRow, filters: SearchFilters) -> bool:
    files = row.summary.has_attachments or message.summary.has_attachments
    checks = (
        (filters.has_attachments, files),
        (filters.unread, row.summary.unread),
        (filters.flagged, row.summary.flagged),
    )
    return all(wanted is None or wanted == present for wanted, present in checks)


def shown(match: Match, index: int, key: str, message_key: str) -> Summary:
    summary = replace(match.row.summary, group=ALL_RESULTS, index=index, key=key)
    if match.message.header.message == match.row.header.message:
        return summary
    return replace(summary, thread=(matched_line(match.message.summary, message_key),))


def matched_line(summary: Summary, key: str) -> str:
    preview = summary.preview[:PREVIEW_CHARS]
    return f"{summary.title} | {summary.date} | {preview} | key {key}"
