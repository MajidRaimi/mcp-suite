from __future__ import annotations

from collections import defaultdict
from collections.abc import Iterable
from dataclasses import replace
from datetime import date, tzinfo

from office_mcp.features.outlook.local.bodies import StoredBodies
from office_mcp.features.outlook.local.labels import sent_label
from office_mcp.features.outlook.local.layout import (
    Detail,
    Header,
    MailTables,
    Recipient,
    Role,
    StoredAttachment,
)
from office_mcp.features.outlook.local.mailbox import Mailbox, MailRow
from office_mcp.features.outlook.models import (
    Attachment,
    Email,
    MessageFacts,
    Person,
    Source,
)
from office_mcp.features.outlook.reading import LEAD_CHARS, paged_email
from office_mcp.features.outlook.service import PanePage, newer_messages_note
from office_mcp.shared.html_text import html_text

MAIL_FIELDS = {Role.TO: "to", Role.CC: "cc", Role.BCC: "bcc"}
MEETING_FIELDS = {Role.TO: "required", Role.CC: "optional", Role.BCC: "resources"}
MEETING_CLASSES = frozenset({"IPM.Schedule.Meeting.Request", "IPM.Schedule.Meeting.Canceled"})
EXTERNAL_TAG = "External"
NOT_IN_STORE = ("notices", "reactions")
REACTIONS_NOT_NAMED = "this mail has reactions; read it with details=true to see them"
KILOBYTE = 1024
MAX_OTHER_MAILS = 10
SIZE_UNITS = ("KB", "MB", "GB")


class Letters:
    def __init__(self, tables: MailTables, bodies: StoredBodies, zone: tzinfo) -> None:
        self._tables = tables
        self._bodies = bodies
        self._zone = zone
        self._revision = -1
        self._recipients: dict[int, list[Recipient]] = {}
        self._attachments: dict[int, list[StoredAttachment]] = {}

    def text(self, message: int) -> str | None:
        html = self._bodies.html(message)
        return html_text(html) if html is not None else None

    def index(self, revision: int) -> None:
        if revision == self._revision:
            return
        self._recipients = by_message(self._tables.recipients.records())
        self._attachments = by_message(self._tables.attachments.records())
        self._revision = revision

    def people(self, message: int) -> list[Recipient]:
        found = self._recipients.get(message, [])
        newest = max((person.stamp for person in found), default=0)
        kept = [person for person in found if person.stamp == newest]
        return sorted(kept, key=lambda person: person.key)

    def files(self, message: int) -> list[StoredAttachment]:
        found = [item for item in self._attachments.get(message, []) if not item.inline]
        return sorted((item for item in found if item.name), key=lambda item: item.key)

    def email(self, mailbox: Mailbox, row: MailRow, page: PanePage, today: date) -> Email | None:
        header = row.header
        detail = self._tables.details.get(header.message)
        body = self.text(header.message)
        if body is None and self._is_empty(header.message, detail):
            body = ""
        if body is None or header.received is None:
            return None
        email = Email(
            subject=(detail.full_subject if detail is not None else "") or header.subject,
            tags=(EXTERNAL_TAG,) if header.external else (),
            sender=person_of(header, detail),
            recipients=self._fields(header.message),
            hidden_recipients={},
            sent=sent_label(header.received.astimezone(self._zone), today),
            notes=notes_for(header, mailbox.newer_messages(header)),
            body=body,
            truncated=False,
            summary=row.summary,
            attachments=tuple(
                Attachment(item.name, size_text(item.size)) for item in self.files(header.message)
            ),
            lead=body[:LEAD_CHARS],
            body_length=len(body),
            facts=MessageFacts(external_sender=header.external),
            source=Source.STORE,
            not_checked=NOT_IN_STORE,
        )
        paged = paged_email(
            email, body, page.max_body, page.max_messages, page.body_offset, page.message
        )
        others = mailbox.other_mails(header, newer_only=len(paged.messages) > 1)
        return replace(paged, other_mails=tuple(others[:MAX_OTHER_MAILS]))

    def _is_empty(self, message: int, detail: Detail | None) -> bool:
        return detail is not None and not detail.preview and self._bodies.is_empty(message)

    def _fields(self, message: int) -> dict[str, list[Person]]:
        detail = self._tables.details.get(message)
        meeting = detail is not None and detail.message_class in MEETING_CLASSES
        fields = MEETING_FIELDS if meeting else MAIL_FIELDS
        found: dict[str, list[Person]] = defaultdict(list)
        for item in self.people(message):
            field = fields.get(Role(item.role)) if item.role in set(Role) else None
            person = Person(item.name or item.address, item.address)
            if field is not None and person not in found[field]:
                found[field].append(person)
        return {field: found[field] for field in fields.values() if found.get(field)}


def by_message[T: (Recipient, StoredAttachment)](records: Iterable[T]) -> dict[int, list[T]]:
    grouped: dict[int, list[T]] = defaultdict(list)
    for record in records:
        grouped[record.message].append(record)
    return grouped


def person_of(header: Header, detail: Detail | None) -> Person | None:
    name = (detail.sender_name if detail is not None else "") or header.sender_name
    address = (detail.sender_address if detail is not None else "") or header.sender_address
    return Person(name or address, address) if name or address else None


def notes_for(header: Header, newer: int) -> tuple[str, ...]:
    notes = [newer_messages_note(newer)] if newer else []
    if header.has_reactions:
        notes.append(REACTIONS_NOT_NAMED)
    return tuple(notes)


def size_text(size: int) -> str:
    if size <= 0:
        return ""
    amount = float(size)
    for unit in SIZE_UNITS:
        amount /= KILOBYTE
        if amount < KILOBYTE:
            return f"{amount:.1f} {unit}"
    return f"{amount:.1f} {SIZE_UNITS[-1]}"
