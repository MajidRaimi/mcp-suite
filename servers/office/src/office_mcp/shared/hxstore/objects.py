from __future__ import annotations

import struct
from collections.abc import Collection, Iterator
from dataclasses import dataclass
from datetime import UTC, datetime, timedelta

ENVELOPE = struct.Struct("<IHHIHH")
LENGTH_BYTES = 4
ENVELOPE_BYTES = 12
MARKER = b"\x05\x00"
MARKER_VALUE = 5
TRAILER = bytes.fromhex("0000000000010000000001")
HEAD_BYTES = 15
MAX_HEAD_BYTES = 64
WORD = struct.Struct("<I")
WORD_PAIR = struct.Struct("<II")
LONG = struct.Struct("<Q")
LENGTH_MASK = 0x7FFFFFFF
KEY = 20
KEY_AGAIN = 40
PARENT = 32
LEAD = 104
STAMP = 112
FIRST_DAY = datetime(1, 1, 1, tzinfo=UTC)
MAX_TICKS = 3_000_000_000_000_000_000


@dataclass(frozen=True, slots=True)
class HxObject:
    kind: int
    tag: int
    position: int
    raw: bytes
    aligned: bool

    def byte(self, at: int) -> int:
        return self.raw[at] if at < len(self.raw) else 0

    def word(self, at: int) -> int:
        return int(WORD.unpack_from(self.raw, at)[0]) if at + 4 <= len(self.raw) else 0

    def long(self, at: int) -> int:
        return int(LONG.unpack_from(self.raw, at)[0]) if at + 8 <= len(self.raw) else 0

    @property
    def key(self) -> int:
        return self.word(KEY)

    @property
    def parent(self) -> int:
        return self.word(PARENT)

    @property
    def stamp(self) -> int:
        return self.long(STAMP)

    @property
    def trusted(self) -> bool:
        return self.aligned or self.word(KEY_AGAIN) == self.key

    @property
    def text_base(self) -> int:
        return self.tag + self.word(LEAD)

    def span(self, at: int, base: int) -> tuple[int, int] | None:
        if at + 8 > len(self.raw):
            return None
        offset, flagged = WORD_PAIR.unpack_from(self.raw, at)
        length = flagged & LENGTH_MASK
        start = base + offset
        return (start, start + length) if length and start + length <= len(self.raw) else None

    def text(self, at: int, base: int | None = None) -> str:
        found = self.span(at, self.text_base if base is None else base)
        if found is None:
            return ""
        start, end = found
        if (end - start) % 2 or self.raw[end - 2 : end] != b"\x00\x00":
            return ""
        return self.raw[start : end - 2].decode("utf-16-le", "replace")

    def moment(self, at: int) -> datetime | None:
        return ticks_moment(self.long(at))


def ticks_moment(ticks: int) -> datetime | None:
    if not 0 < ticks < MAX_TICKS:
        return None
    return FIRST_DAY + timedelta(microseconds=ticks // 10)


def objects(payload: bytes, kinds: Collection[int] | None = None) -> Iterator[HxObject]:
    size = len(payload)
    previous_end = -1
    at = payload.find(MARKER, LENGTH_BYTES)
    while at != -1:
        start = at - LENGTH_BYTES
        length = object_length(payload, start, size)
        if length is None:
            at = payload.find(MARKER, at + 1)
            continue
        end = at + length
        _, _, tag, _, _, kind = ENVELOPE.unpack_from(payload, start)
        if kinds is None or kind in kinds:
            aligned = is_framing(payload, previous_end, start)
            yield HxObject(kind, tag, start, payload[at:end], aligned)
        previous_end = end
        at = payload.find(MARKER, end + LENGTH_BYTES)


def object_at(payload: bytes, position: int) -> HxObject | None:
    length = object_length(payload, position, len(payload))
    if length is None:
        return None
    _, _, tag, _, _, kind = ENVELOPE.unpack_from(payload, position)
    start = position + LENGTH_BYTES
    return HxObject(kind, tag, position, payload[start : start + length], True)


def object_length(payload: bytes, start: int, size: int) -> int | None:
    if start + LENGTH_BYTES + ENVELOPE_BYTES > size:
        return None
    length, _, tag, repeated, zero, _ = ENVELOPE.unpack_from(payload, start)
    fits = ENVELOPE_BYTES <= length <= size - start - LENGTH_BYTES
    return int(length) if repeated == length and zero == 0 and fits and tag <= length else None


def is_framing(payload: bytes, previous_end: int, start: int) -> bool:
    if previous_end >= 0:
        return start == previous_end or payload[previous_end:start] == TRAILER
    if start in (0, HEAD_BYTES):
        return True
    ends_in_trailer = payload[max(start - len(TRAILER), 0) : start] == TRAILER
    return ends_in_trailer and start <= MAX_HEAD_BYTES and (start - HEAD_BYTES) % 4 == 0
