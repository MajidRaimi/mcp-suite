from __future__ import annotations

from collections.abc import Callable, Hashable
from dataclasses import dataclass
from datetime import datetime
from enum import IntEnum
from typing import Any

from office_mcp.features.outlook.listing import clean
from office_mcp.shared.hxstore.objects import HxObject
from office_mcp.shared.hxstore.tables import Table, object_key

PINNED_YEAR = 4000
FIRST_YEAR = 1990
NAMES_LIMIT = 100
COUNT_BYTES = 4
NAME_PREFIX_BYTES = 2
MAIN_LIST_ROW = 1
IMPORTANCE_LOW = 0
IMPORTANCE_NORMAL = 1
IMPORTANCE_HIGH = 2
FLAG_COMPLETED = 1
FLAG_SET = 2
SENT_NAME = "Sent"


class Kind(IntEnum):
    FOLDER = 0x4D
    HEADER = 0x4F
    RECIPIENT = 0x55
    CONVERSATION = 0xBF
    DETAIL = 0xC9
    BODY = 0xCA
    ATTACHMENT = 0x16A


TAGS: dict[Kind, int] = {
    Kind.FOLDER: 0x4D8,
    Kind.HEADER: 0x430,
    Kind.RECIPIENT: 0x15E,
    Kind.CONVERSATION: 0x2B8,
    Kind.DETAIL: 0x60F,
    Kind.BODY: 0x74E,
    Kind.ATTACHMENT: 0x318,
}


class FolderType(IntEnum):
    INBOX = 0x61
    ARCHIVE = 0x63
    DRAFTS = 0x64
    SENT = 0x65
    SNOOZED = 0x66
    DELETED = 0x67


class Role(IntEnum):
    TO = 0xCC
    CC = 0xCD
    BCC = 0xCE


@dataclass(frozen=True, slots=True)
class Header:
    message: int
    list_key: int
    folder: int
    list_owner: int
    is_row: bool
    received: datetime | None
    sorted_at: datetime | None
    snoozed_until: datetime | None
    unread: int
    importance: int
    flag: int
    names: tuple[str, ...]
    sender_name: str
    sender_address: str
    subject: str
    preview: str
    has_attachments: bool
    has_reactions: bool
    replied: bool
    forwarded: bool
    external: bool
    invite: str = ""

    @property
    def pinned(self) -> bool:
        return self.sorted_at is not None and self.sorted_at.year >= PINNED_YEAR


@dataclass(frozen=True, slots=True)
class Detail:
    message: int
    folder: int
    conversation: int
    message_class: str
    received: datetime | None
    sorted_at: datetime | None
    sent: datetime | None
    sender_name: str
    sender_address: str
    subject: str
    full_subject: str
    preview: str
    unread: bool
    replied: bool
    external: bool


@dataclass(frozen=True, slots=True)
class StoredFolder:
    key: int
    parent: int
    name: str
    type: int

    @property
    def shown_name(self) -> str:
        return SENT_NAME if self.type == FolderType.SENT else self.name


@dataclass(frozen=True, slots=True)
class Recipient:
    message: int
    role: int
    name: str
    address: str
    stamp: int
    key: int


@dataclass(frozen=True, slots=True)
class StoredAttachment:
    message: int
    name: str
    size: int
    inline: bool
    key: int


@dataclass(frozen=True)
class MailTables:
    headers: Table[int, Header]
    details: Table[int, Detail]
    folders: Table[int, StoredFolder]
    conversations: Table[int, int]
    recipients: Table[tuple[int, int], Recipient]
    attachments: Table[tuple[int, int], StoredAttachment]
    bodies: Table[int, None]

    @property
    def all(self) -> tuple[Table[Any, Any], ...]:
        return (
            self.headers,
            self.details,
            self.folders,
            self.conversations,
            self.recipients,
            self.attachments,
            self.bodies,
        )


def mail_tables() -> MailTables:
    return MailTables(
        headers=table(Kind.HEADER, read_header, object_key),
        details=table(Kind.DETAIL, read_detail, object_key),
        folders=table(Kind.FOLDER, read_folder, object_key),
        conversations=table(Kind.CONVERSATION, read_message_count, object_key),
        recipients=table(Kind.RECIPIENT, read_recipient, recipient_key),
        attachments=table(Kind.ATTACHMENT, read_attachment, attachment_key),
        bodies=table(Kind.BODY, read_nothing, object_key),
    )


def table[K: Hashable, R](
    kind: Kind, read: Callable[[HxObject], R], key: Callable[[HxObject], K]
) -> Table[K, R]:
    return Table(kind, TAGS[kind], read, key)


def read_message_count(item: HxObject) -> int:
    return item.word(656)


def read_nothing(_item: HxObject) -> None:
    return None


def recipient_key(item: HxObject) -> tuple[int, int]:
    return (item.parent, item.key)


def attachment_key(item: HxObject) -> tuple[int, int]:
    return (item.word(380), item.key)


def read_header(item: HxObject) -> Header:
    received = plausible(item.moment(224))
    return Header(
        message=item.word(292),
        list_key=item.parent,
        folder=item.word(532),
        list_owner=item.word(688),
        is_row=item.word(716) == MAIN_LIST_ROW,
        received=received,
        sorted_at=plausible(item.moment(672)) or received,
        snoozed_until=plausible(item.moment(664)),
        unread=item.word(740),
        importance=item.word(752),
        flag=item.byte(1033),
        names=packed_names(item, 744),
        sender_name=clean(item.text(884)),
        sender_address=clean(item.text(940)),
        subject=clean(item.text(900)),
        preview=clean(item.text(920)),
        has_attachments=has_bit(item, 1032, 0),
        has_reactions=has_bit(item, 1020, 0),
        replied=has_bit(item, 1043, 1),
        forwarded=has_bit(item, 1043, 2),
        external=has_bit(item, 1042, 2),
        invite=ascii_text(item, 772),
    )


def read_detail(item: HxObject) -> Detail:
    received = plausible(item.moment(288))
    return Detail(
        message=item.key,
        folder=item.word(908),
        conversation=item.word(188),
        message_class=item.text(1236),
        received=received,
        sorted_at=plausible(item.moment(832)) or received,
        sent=plausible(item.moment(728)),
        sender_name=clean(item.text(1388)),
        sender_address=clean(item.text(1396)),
        subject=clean(item.text(1260)),
        full_subject=clean(item.text(1432)),
        preview=clean(item.text(1304)),
        unread=not has_bit(item, 1514, 1),
        replied=has_bit(item, 1514, 5),
        external=has_bit(item, 1513, 2),
    )


def read_folder(item: HxObject) -> StoredFolder:
    return StoredFolder(item.key, item.parent, clean(item.text(1096)), item.word(1168))


def read_recipient(item: HxObject) -> Recipient:
    return Recipient(
        message=item.parent,
        role=item.word(28),
        name=clean(item.text(292)),
        address=clean(item.text(300)),
        stamp=item.stamp,
        key=item.key,
    )


def read_attachment(item: HxObject) -> StoredAttachment:
    return StoredAttachment(
        message=item.word(380),
        name=clean(item.text(608)),
        size=item.word(568),
        inline=item.byte(740) == 2,
        key=item.key,
    )


def ascii_text(item: HxObject, at: int) -> str:
    found = item.span(at, item.tag)
    if found is None:
        return ""
    return item.raw[found[0] : found[1]].decode("ascii", "replace").strip("\x00 ")


def has_bit(item: HxObject, at: int, bit: int) -> bool:
    return bool(item.byte(at) >> bit & 1)


def plausible(moment: datetime | None) -> datetime | None:
    return moment if moment is not None and moment.year >= FIRST_YEAR else None


def packed_names(item: HxObject, at: int) -> tuple[str, ...]:
    found = item.span(at, item.text_base)
    if found is None:
        return ()
    start, end = found
    raw = item.raw[start:end]
    count = int.from_bytes(raw[:COUNT_BYTES], "little")
    if not 0 < count <= NAMES_LIMIT:
        return ()
    names: list[str] = []
    cursor = COUNT_BYTES
    for _ in range(count):
        if cursor + NAME_PREFIX_BYTES > len(raw):
            return ()
        begin = cursor + NAME_PREFIX_BYTES
        cursor = begin + raw[begin - 1]
        names.append(clean(raw[begin:cursor].decode("utf-16-le", "replace")))
    return tuple(name for name in names if name)
