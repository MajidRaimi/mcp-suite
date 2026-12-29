from __future__ import annotations

from dataclasses import asdict, dataclass
from enum import StrEnum
from typing import Any

from office_mcp.shared.node import Node


class Source(StrEnum):
    WINDOW = "outlook_window"
    STORE = "outlook_store"


@dataclass(frozen=True)
class Folder:
    name: str
    unread: int
    total: int | None = None
    unseen: int | None = None
    level: int = 0
    path: str = ""
    favorite: bool = False

    def to_record(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(frozen=True)
class Summary:
    key: str
    index: int
    group: str
    flags: tuple[str, ...]
    unread: bool
    unread_count: int
    message_count: int
    title: str
    meeting: str
    time_label: str
    date: str | None
    preview: str
    thread: tuple[str, ...] = ()
    folder: str = ""
    view: str | None = None
    flagged: bool = False
    replied: bool = False
    forwarded: bool = False
    has_attachments: bool = False
    pinned: bool = False

    def to_record(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(frozen=True)
class Row:
    summary: Summary
    node: Node
    members: tuple[Row, ...] = ()


@dataclass(frozen=True)
class Person:
    name: str
    email: str

    def to_record(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(frozen=True)
class Attachment:
    name: str
    size: str

    def to_record(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(frozen=True)
class ThreadMessage:
    sender: str
    sent: str
    to: str
    cc: str
    subject: str
    body: str

    def to_record(self) -> dict[str, Any]:
        return {
            "from": self.sender,
            "sent": self.sent,
            "to": self.to,
            "cc": self.cc,
            "subject": self.subject,
            "body": self.body,
        }


@dataclass(frozen=True)
class Reaction:
    name: str
    count: int

    def to_record(self) -> dict[str, Any]:
        return {"name": self.name, "count": self.count}


@dataclass(frozen=True)
class MessageDetails:
    categories: tuple[str, ...] | None = None
    archive_policy: str | None = None
    retention_label: str | None = None
    pinned: bool | None = None
    can_react: bool | None = None

    def to_record(self) -> dict[str, Any]:
        return {
            "categories": None if self.categories is None else list(self.categories),
            "archive_policy": self.archive_policy,
            "retention_label": self.retention_label,
            "pinned": self.pinned,
            "can_react": self.can_react,
        }

    def unread_fields(self) -> tuple[str, ...]:
        return tuple(name for name, value in self.to_record().items() if value is None)


@dataclass(frozen=True)
class MessageFacts:
    notices: tuple[str, ...] = ()
    external_sender: bool = False
    reactions: tuple[Reaction, ...] = ()
    details: MessageDetails | None = None

    def to_record(self) -> dict[str, Any]:
        return {
            "notices": list(self.notices),
            "external_sender": self.external_sender,
            "reactions": [reaction.to_record() for reaction in self.reactions],
            **(self.details.to_record() if self.details is not None else {}),
        }


@dataclass(frozen=True)
class OtherMail:
    key: str
    sender: str
    sent: str
    preview: str
    folder: str
    newer: bool

    def to_record(self) -> dict[str, Any]:
        return {
            "key": self.key,
            "from": self.sender,
            "sent": self.sent,
            "preview": self.preview,
            "folder": self.folder,
            "newer": self.newer,
        }


@dataclass(frozen=True)
class Email:
    subject: str
    tags: tuple[str, ...]
    sender: Person | None
    recipients: dict[str, list[Person]]
    hidden_recipients: dict[str, int]
    sent: str
    notes: tuple[str, ...]
    body: str
    truncated: bool
    summary: Summary | None = None
    messages: tuple[ThreadMessage, ...] = ()
    attachments: tuple[Attachment, ...] = ()
    message: int | None = None
    more_messages: bool = False
    body_offset: int = 0
    body_length: int = 0
    text_length: int = 0
    lead: str = ""
    facts: MessageFacts = MessageFacts()
    source: Source = Source.WINDOW
    not_checked: tuple[str, ...] = ()
    other_mails: tuple[OtherMail, ...] = ()
