from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from enum import IntEnum
from functools import partial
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
    CALENDAR = 0x68
    EVENT = 0x6B
    EVENT_DETAIL = 0x6C


TAGS: dict[Kind, int] = {Kind.CALENDAR: 0x3D1, Kind.EVENT: 0x455, Kind.EVENT_DETAIL: 0x348}


FULL_RIGHTS = "7F"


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
class InviteeBlock:
    people: tuple[Invitee, ...]
    end: int


@dataclass(frozen=True, slots=True)
class StoredCalendar:
    name: str
    rights: str
    owner: str

    @property
    def is_own(self) -> bool:
        return bool(self.owner) and self.rights == FULL_RIGHTS


@dataclass(frozen=True, slots=True)
class StoredEvent:
    uid: str
    calendar: int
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
    invitees: tuple[Invitee, ...] | None

    @property
    def recurring(self) -> bool:
        return self.type != EventType.SINGLE

    @property
    def is_shown(self) -> bool:
        return self.type != EventType.MASTER and self.start is not None and self.end is not None


@dataclass(frozen=True)
class EventTables:
    calendars: Table[int, StoredCalendar]
    events: Table[str, StoredEvent]
    details: Table[int, str]

    @property
    def all(self) -> tuple[Table[Any, Any], ...]:
        return (self.calendars, self.events, self.details)


def event_tables() -> EventTables:
    return EventTables(
        calendars=Table(Kind.CALENDAR, TAGS[Kind.CALENDAR], read_calendar, object_key),
        events=Table(Kind.EVENT, TAGS[Kind.EVENT], read_event, event_key, event_rank),
        details=Table(Kind.EVENT_DETAIL, TAGS[Kind.EVENT_DETAIL], read_join_link, object_key),
    )


def event_key(item: HxObject) -> str:
    return item.text(820, item.tag) or f"object {item.key}"


def event_rank(item: HxObject) -> Rank:
    return (int(item.trusted), item.long(288), item.stamp)


def read_calendar(item: HxObject) -> StoredCalendar:
    return StoredCalendar(name=item.text(780), rights=item.text(796), owner=item.text(880))


def read_event(item: HxObject) -> StoredEvent:
    return StoredEvent(
        uid=item.text(820, item.tag),
        calendar=item.word(224),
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
        my_response=my_response(item),
        online=bool(item.byte(1083) >> 4 & 1),
        invitees=read_invitees(item),
    )


def read_join_link(item: HxObject) -> str:
    return item.text(700).strip()


def my_response(item: HxObject) -> MyResponse:
    return RESPONSES.get(item.word(992), MyResponse.UNKNOWN)


def show_as(value: int) -> str:
    return SHOW_AS[value] if value < len(SHOW_AS) else ""


def read_invitees(item: HxObject) -> tuple[Invitee, ...] | None:
    exact = [
        block.people
        for block in map(partial(invitee_block, item), text_ends(item))
        if block is not None and block.end == len(item.raw)
    ]
    if len(exact) == 1:
        return believable(item, exact[0])
    after_subject = invitees_start(item)
    if after_subject is None:
        return None
    if after_subject == len(item.raw):
        return believable(item, ())
    block = invitee_block(item, after_subject)
    if block is None or (block.end != len(item.raw) and len(block.people) < LISTED_AT_MOST):
        return None
    return believable(item, block.people)


def believable(item: HxObject, people: tuple[Invitee, ...]) -> tuple[Invitee, ...] | None:
    if people:
        return people
    invited = my_response(item) not in (MyResponse.ORGANIZER, MyResponse.UNKNOWN)
    return None if invited and item.text(892) else ()


def text_ends(item: HxObject) -> list[int]:
    last = min(item.tag, len(item.raw)) - 2 * WORD_BYTES
    spans = (item.span(at, item.text_base) for at in range(0, last + 1, WORD_BYTES))
    return sorted({span[1] for span in spans if span is not None})


def invitee_block(item: HxObject, start: int) -> InviteeBlock | None:
    if start + COUNT_BYTES > len(item.raw):
        return None
    count = item.word(start)
    if count > MAX_ATTENDEES:
        return None
    people: list[Invitee] = []
    at = start + COUNT_BYTES
    for _ in range(count):
        name, at = short_text(item.raw, at)
        address, at = short_text(item.raw, at)
        if at + 3 * WORD_BYTES > len(item.raw) or not is_address(address):
            return None
        response = RESPONSES.get(item.word(at + WORD_BYTES), MyResponse.UNKNOWN)
        people.append(Invitee(clean(name), clean(address), item.word(at) != 0, response))
        at += 3 * WORD_BYTES
    return InviteeBlock(tuple(people), at)


def is_address(text: str) -> bool:
    return not text or "@" in text or text.startswith("/")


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
