from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from enum import IntEnum
from typing import Any

from office_mcp.features.calendar.models import MyResponse
from office_mcp.features.calendar.parse import clean
from office_mcp.shared.hxstore.objects import HxObject
from office_mcp.shared.hxstore.tables import Rank, Table, object_key

COUNT_BYTES = 4
WORD_BYTES = 4
MAX_ATTENDEES = 1000
LISTED_AT_MOST = 8
SHOW_AS = ("free", "tentative", "busy", "out_of_office", "working_elsewhere")
RESPONSES = {
    0: MyResponse.ACCEPTED,
    1: MyResponse.TENTATIVE,
    2: MyResponse.DECLINED,
    3: MyResponse.ORGANIZER,
    4: MyResponse.NOT_RESPONDED,
}


class Kind(IntEnum):
    EVENT = 0x6B
    EVENT_DETAIL = 0x6C


TAGS: dict[Kind, int] = {Kind.EVENT: 0x455, Kind.EVENT_DETAIL: 0x348}


class EventType(IntEnum):
    SINGLE = 0
    MASTER = 3


@dataclass(frozen=True, slots=True)
class Invitee:
    name: str
    address: str
    optional: bool
    response: MyResponse


@dataclass(frozen=True, slots=True)
class StoredEvent:
    uid: str
    detail: int
    type: int
    start: datetime | None
    end: datetime | None
    all_day: bool
    subject: str
    location: str
    organizer: str
    organizer_address: str
    show_as: str
    my_response: MyResponse
    online: bool
    invitees: tuple[Invitee, ...]

    @property
    def recurring(self) -> bool:
        return self.type != EventType.SINGLE

    @property
    def is_shown(self) -> bool:
        return self.type != EventType.MASTER and self.start is not None and self.end is not None


@dataclass(frozen=True)
class EventTables:
    events: Table[str, StoredEvent]
    details: Table[int, str]

    @property
    def all(self) -> tuple[Table[Any, Any], ...]:
        return (self.events, self.details)


def event_tables() -> EventTables:
    return EventTables(
        events=Table(Kind.EVENT, TAGS[Kind.EVENT], read_event, event_key, event_rank),
        details=Table(Kind.EVENT_DETAIL, TAGS[Kind.EVENT_DETAIL], read_join_link, object_key),
    )


def event_key(item: HxObject) -> str:
    return item.text(820, item.tag) or f"object {item.key}"


def event_rank(item: HxObject) -> Rank:
    return (int(item.trusted), item.long(288), item.stamp)


def read_event(item: HxObject) -> StoredEvent:
    return StoredEvent(
        uid=item.text(820, item.tag),
        detail=item.word(180),
        type=item.word(904),
        start=item.moment(584),
        end=item.moment(592),
        all_day=bool(item.byte(1082) >> 3 & 1),
        subject=clean(item.text(1024) or item.text(876)),
        location=clean(item.text(836)),
        organizer=clean(item.text(884)),
        organizer_address=clean(item.text(892)),
        show_as=show_as(item.word(816)),
        my_response=RESPONSES.get(item.word(992), MyResponse.UNKNOWN),
        online=bool(item.byte(1083) >> 4 & 1),
        invitees=read_invitees(item),
    )


def read_join_link(item: HxObject) -> str:
    return item.text(700).strip()


def show_as(value: int) -> str:
    return SHOW_AS[value] if value < len(SHOW_AS) else ""


def read_invitees(item: HxObject) -> tuple[Invitee, ...]:
    start = invitees_start(item)
    if start is None or start + COUNT_BYTES > len(item.raw):
        return ()
    count = item.word(start)
    if count > MAX_ATTENDEES:
        return ()
    found: list[Invitee] = []
    at = start + COUNT_BYTES
    for _ in range(count):
        name, at = short_text(item.raw, at)
        address, at = short_text(item.raw, at)
        if at + 3 * WORD_BYTES > len(item.raw):
            return ()
        response = RESPONSES.get(item.word(at + WORD_BYTES), MyResponse.UNKNOWN)
        found.append(Invitee(clean(name), clean(address), item.word(at) != 0, response))
        at += 3 * WORD_BYTES
    return tuple(found)


def invitees_start(item: HxObject) -> int | None:
    subject = item.span(876, item.text_base)
    if subject is None:
        return None
    skipped = dict(filter(None, (item.span(980, item.text_base), item.span(772, item.text_base))))
    at = subject[1]
    while at in skipped:
        at = skipped.pop(at)
    return at


def short_text(raw: bytes, at: int) -> tuple[str, int]:
    if at >= len(raw):
        return "", at
    end = at + 1 + raw[at]
    return raw[at + 1 : end].decode("utf-16-le", "replace"), end
