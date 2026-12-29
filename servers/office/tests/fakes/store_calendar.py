from __future__ import annotations

import struct
from collections.abc import Sequence
from dataclasses import dataclass
from datetime import datetime, timedelta
from pathlib import Path

from fakes.store import Obj, StoreBuilder
from office_mcp.features.calendar.local.layout import TAGS, Kind

OWN_CALENDAR = 90
ALL_DAY = 1 << 3
ONLINE = 1 << 4
OWNER = "majid@example.com"


def short(text: str) -> bytes:
    raw = text.encode("utf-16-le")
    return bytes([len(raw)]) + raw


@dataclass(frozen=True)
class Person:
    name: str
    address: str
    optional: bool = False
    response: int = 4

    def encoded(self) -> bytes:
        words = struct.pack("<III", int(self.optional), self.response, 0)
        return short(self.name) + short(self.address) + words


@dataclass(frozen=True)
class Booking:
    key: int
    subject: str
    start: datetime
    minutes: int = 30
    uid: str = ""
    type: int = 0
    all_day: bool = False
    location: str = ""
    organizer: str = "Omar Example"
    show_as: int = 2
    response: int = 0
    link: str = ""
    notes: str = ""
    people: Sequence[Person] = ()
    changed: int = 1
    calendar: int = OWN_CALENDAR
    detailed: bool = True
    counted: int | None = None

    def objects(self) -> list[Obj]:
        invitees = struct.pack("<I", len(self.people) if self.counted is None else self.counted)
        invitees += b"".join(person.encoded() for person in self.people)
        notes = self.notes.encode()
        event = Obj(
            Kind.EVENT,
            TAGS[Kind.EVENT],
            self.key,
            words={
                180: self.key + 5000,
                224: self.calendar,
                288: self.changed,
                816: self.show_as,
                904: self.type,
                992: self.response,
            },
            bytes_at={1082: ALL_DAY if self.all_day else 0, 1083: ONLINE if self.link else 0},
            moments={584: self.start, 592: self.start + timedelta(minutes=self.minutes)},
            texts={
                836: self.location,
                884: self.organizer,
                892: "omar@example.com",
                1024: self.subject,
                876: self.subject,
            },
            fixed_texts={820: self.uid or f"UID{self.key:037d}"},
            trailing=invitees,
        )
        detail = Obj(
            Kind.EVENT_DETAIL,
            TAGS[Kind.EVENT_DETAIL],
            self.key + 5000,
            texts={700: self.link},
            blobs={600: notes + b"\0"} if notes else {},
        )
        return [event, detail] if self.detailed else [event]


def calendar_object(key: int, name: str, rights: str = "7F", owner: str = OWNER) -> Obj:
    texts = {780: name, 796: rights, 880: owner}
    return Obj(Kind.CALENDAR, TAGS[Kind.CALENDAR], key, texts=texts)


def calendar_store(folder: Path, *bookings: Booking) -> StoreBuilder:
    builder = StoreBuilder(folder / "HxStore.hxd")
    builder.add(calendar_object(OWN_CALENDAR, "Calendar"))
    builder.add(calendar_object(OWN_CALENDAR + 1, "Holidays", rights="BF"))
    for booking in bookings:
        builder.add(*booking.objects())
    return builder
