from __future__ import annotations

import struct
from collections.abc import Sequence
from dataclasses import dataclass
from datetime import UTC, datetime
from pathlib import Path

from fakes.store import Obj, StoreBuilder
from office_mcp.features.outlook.local.layout import TAGS, FolderType, Kind, Role

ACCOUNT = 1000
INBOX = 1
SENT = 2
DELETED = 3
DRAFTS = 4
PROJECTS = 5
OTHER_LIST = 900
MAIN = 700
FOLDERS = {
    INBOX: ("Inbox", FolderType.INBOX),
    SENT: ("Sent Items", FolderType.SENT),
    DELETED: ("Deleted Items", FolderType.DELETED),
    DRAFTS: ("Drafts", FolderType.DRAFTS),
    PROJECTS: ("Projects", 0x7A),
}
REQUEST = "IPM.Schedule.Meeting.Request"


def riyadh(day: int, hour: int = 9, minute: int = 0) -> datetime:
    return datetime(2026, 11, day, hour - 3, minute, tzinfo=UTC)


def names_blob(names: Sequence[str]) -> bytes:
    packed = [bytes([0, len(name) * 2]) + name.encode("utf-16-le") for name in names]
    return struct.pack("<I", len(names)) + b"".join(packed)


@dataclass(frozen=True)
class Mail:
    key: int
    subject: str
    received: datetime
    sender: str = "Omar Example"
    address: str = "omar@example.com"
    preview: str = "Please see below"
    body: str | None = "<html><body><p>Please see below</p></body></html>"
    folder: int = INBOX
    owner: int | None = None
    conversation: int | None = None
    count: int = 1
    unread: int = 0
    names: tuple[str, ...] = ()
    row: bool = True
    header: bool = True
    header_message: int | None = None
    message_class: str = "IPM.Note"
    invite: str = ""
    files: bool = False
    flag: int = 0
    sorted_at: datetime | None = None
    full_subject: str | None = None
    to: tuple[tuple[str, str], ...] = (("Jane Example", "jane@example.com"),)
    cc: tuple[tuple[str, str], ...] = ()
    attachments: tuple[tuple[str, int, bool], ...] = ()
    external: bool = False
    stamp: int = 5

    @property
    def thread(self) -> int:
        return self.conversation or self.key + 50_000

    def objects(self) -> list[Obj]:
        found = [self.detail(), self.thread_object()]
        if self.header:
            found.append(self.header_object())
        if self.body is not None:
            found.append(body_object(self.key, self.body, self.stamp))
        people = [(Role.TO, person) for person in self.to] + [(Role.CC, who) for who in self.cc]
        for number, (role, (name, address)) in enumerate(people):
            found.append(
                Obj(
                    Kind.RECIPIENT,
                    TAGS[Kind.RECIPIENT],
                    self.key * 100 + number,
                    parent=self.key,
                    stamp=self.stamp,
                    words={28: role},
                    texts={292: name, 300: address},
                )
            )
        for number, (name, size, inline) in enumerate(self.attachments):
            found.append(
                Obj(
                    Kind.ATTACHMENT,
                    TAGS[Kind.ATTACHMENT],
                    self.key * 100 + 50 + number,
                    words={380: self.key, 568: size},
                    bytes_at={740: 2 if inline else 0},
                    texts={608: name},
                )
            )
        return found

    def detail(self) -> Obj:
        return Obj(
            Kind.DETAIL,
            TAGS[Kind.DETAIL],
            self.key,
            stamp=self.stamp,
            words={908: self.folder, 188: self.thread},
            bytes_at={1514: 0 if self.unread else 2, 1513: 4 if self.external else 0},
            moments={288: self.received, 728: self.received, 832: self.sorted_at or self.received},
            texts={
                1236: self.message_class,
                1260: self.subject,
                1304: self.preview,
                1388: self.sender,
                1396: self.address,
                1432: self.full_subject or self.subject,
            },
        )

    def thread_object(self) -> Obj:
        return Obj(
            Kind.CONVERSATION,
            TAGS[Kind.CONVERSATION],
            self.thread,
            stamp=self.stamp,
            words={656: self.count},
        )

    def header_object(self) -> Obj:
        owner = self.owner if self.owner is not None else self.folder
        moments = {224: self.received, 672: self.sorted_at or self.received}
        return Obj(
            Kind.HEADER,
            TAGS[Kind.HEADER],
            self.key + 20_000,
            parent=MAIN + owner,
            stamp=self.stamp,
            words={
                292: self.header_message or self.key,
                532: self.folder,
                688: owner,
                716: 1 if self.row else 2,
                740: self.unread,
                752: 1,
            },
            bytes_at={
                1032: 1 if self.files else 0,
                1033: self.flag,
                1042: 4 if self.external else 0,
            },
            moments=moments,
            texts={884: self.sender, 900: self.subject, 920: self.preview, 940: self.address},
            blobs={744: names_blob(self.names or (self.sender,))},
            fixed_blobs={772: self.invite.encode("ascii") + b"\0"} if self.invite else {},
        )


def body_object(message: int, html: str, stamp: int = 5) -> Obj:
    return Obj(
        Kind.BODY,
        TAGS[Kind.BODY],
        message,
        stamp=stamp,
        blobs={200: html.encode() + b"\0" * (4 - len(html.encode()) % 4)} if html else {},
    )


def body_file_object(message: int, path: str) -> Obj:
    return Obj(Kind.BODY, TAGS[Kind.BODY], message, texts={200: path})


def folder_objects(parent: int = ACCOUNT) -> list[Obj]:
    return [
        Obj(
            Kind.FOLDER,
            TAGS[Kind.FOLDER],
            key,
            parent=parent,
            words={1168: kind},
            texts={1096: name},
        )
        for key, (name, kind) in FOLDERS.items()
    ]


def mail_store(folder: Path, *mails: Mail) -> StoreBuilder:
    builder = StoreBuilder(folder / "HxStore.hxd")
    builder.add(*folder_objects())
    for mail in mails:
        builder.add(*mail.objects())
    return builder
