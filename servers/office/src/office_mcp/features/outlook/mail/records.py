from __future__ import annotations

import json
from collections.abc import Sequence
from dataclasses import dataclass
from typing import Any

from office_mcp.features.outlook.mail.reader import DraftMail
from office_mcp.features.outlook.models import Email, Person, ThreadMessage

Record = dict[str, Any]
RESULT_CHARS = 40000
FIELD_ROOM = 500
BODY_CHARS = 30000
MAX_PEOPLE = 60
INDENT = 2
OLDER_NOT_LOADED = (
    "Outlook has older mail that it has not loaded, and nothing in the loaded part matched; pass "
    "a higher load_more, or days, to look further back"
)


@dataclass(frozen=True)
class Page:
    records: tuple[Record, ...]
    offset: int = 0
    more: bool = False


def rendered_size(record: object) -> int:
    return len(json.dumps(record, ensure_ascii=False, indent=INDENT))


def listed_size(record: Record) -> int:
    return rendered_size([[record]])


def fitting(text: str, room: int) -> str:
    kept = text[: max(room, 0)]
    overflow = rendered_size(kept) - max(room, 0)
    return kept[: max(len(kept) - overflow, 0)] if overflow > 0 else kept


def page_record(page: Page, warnings: Sequence[str]) -> Record:
    kept: list[Record] = []
    records = page.records
    notes = [*warnings, *((OLDER_NOT_LOADED,) if page.more and not records else ())]
    room = RESULT_CHARS - FIELD_ROOM - rendered_size(notes)
    for record in records:
        room -= listed_size(record)
        if kept and room < 0:
            break
        kept.append(record)
    truncated = page.more or len(kept) < len(records)
    return {
        "count": len(kept),
        "offset": page.offset,
        "truncated": truncated,
        "next_offset": page.offset + len(kept) if truncated and kept else None,
        "warnings": notes,
        "results": kept,
    }


def email_record(email: Email, warnings: Sequence[str]) -> Record:
    head = email_head(email, warnings)
    room = RESULT_CHARS - FIELD_ROOM - rendered_size(head)
    body = fitting(email.body, min(BODY_CHARS, room))
    truncated = email.truncated or len(body) < len(email.body)
    record: Record = {
        **head,
        "body": body,
        "body_offset": email.body_offset,
        "body_length": email.text_length,
        "truncated": truncated,
        "next_body_offset": email.body_offset + len(body) if truncated else None,
    }
    if email.message is not None:
        return {**record, "messages": [], "more_messages": email.more_messages}
    messages = message_records(email.messages, room - rendered_size(body))
    more = email.more_messages or len(messages) < len(email.messages)
    return {**record, "messages": messages, "more_messages": more}


def draft_record(draft: DraftMail, warnings: Sequence[str]) -> Record:
    content = draft.content
    people = {"to": content.to, "cc": content.cc, "bcc": content.bcc}
    return {
        "draft": True,
        "key": content.key,
        "subject": content.subject,
        "recipients": {field: list(addresses) for field, addresses in people.items() if addresses},
        "attachments": list(content.attachments),
        "scheduled_for": content.scheduled_for or None,
        "body": fitting(content.body, BODY_CHARS),
        "truncated": len(content.body) > BODY_CHARS,
        "warnings": list(warnings),
        "conversation": draft.summary.to_record(),
    }


def email_head(email: Email, warnings: Sequence[str]) -> Record:
    return {
        "subject": email.subject,
        "tags": list(email.tags),
        "from": email.sender.to_record() if email.sender else None,
        "recipients": {
            field: [person.to_record() for person in people]
            for field, people in capped_people(email.recipients).items()
        },
        "hidden_recipients": hidden_counts(email),
        "sent": email.sent,
        "notes": list(email.notes),
        "warnings": list(warnings),
        "message": message_meta(email),
        "conversation": email.summary.to_record() if email.summary else None,
        "attachments": [attachment.to_record() for attachment in email.attachments],
        "draft": False,
        **email.facts.to_record(),
        "other_mails": [other.to_record() for other in email.other_mails],
        "source": email.source.value,
        "not_checked": list(email.not_checked),
    }


def message_meta(email: Email) -> Record | None:
    if email.message is None or not email.messages:
        return None
    record = email.messages[0].to_record()
    record.pop("body")
    return {"number": email.message, **record}


def capped_people(recipients: dict[str, list[Person]]) -> dict[str, list[Person]]:
    return {field: people[:MAX_PEOPLE] for field, people in recipients.items()}


def hidden_counts(email: Email) -> dict[str, int]:
    counts = dict(email.hidden_recipients)
    for field, people in email.recipients.items():
        if len(people) > MAX_PEOPLE:
            counts[field] = counts.get(field, 0) + len(people) - MAX_PEOPLE
    return counts


def message_records(messages: Sequence[ThreadMessage], room: int) -> list[Record]:
    kept: list[Record] = []
    left = room
    for number, message in enumerate(messages, start=1):
        left -= listed_size(message_record(number, message, 0))
        if left <= 0:
            break
        record = message_record(number, message, left)
        left -= rendered_size(record["body"])
        kept.append(record)
    return kept


def message_record(number: int, message: ThreadMessage, room: int) -> Record:
    body = fitting(message.body, room)
    return {
        "number": number,
        **message.to_record(),
        "body": body,
        "truncated": len(body) < len(message.body),
    }
