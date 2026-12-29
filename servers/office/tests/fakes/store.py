from __future__ import annotations

import struct
import zlib
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, field
from datetime import datetime
from importlib import import_module
from pathlib import Path

from office_mcp.shared.hxstore.directory import (
    BUCKET_BYTES,
    BUCKET_HEAD,
    BUCKET_MAGIC,
    ENTRY,
    ENTRY_UNIT,
    HEAD_BYTES,
    ROOT,
    ROOTS,
    SLOT,
    SLOT_BYTES,
    SLOT_UNIT,
    SWITCH,
)
from office_mcp.shared.hxstore.objects import FIRST_DAY

DIRECTORY_START = 0x1000
BLOCKS_START = 0x60000
BLOCK_MAGIC = bytes.fromhex("056a703b6445025d")
ROOM = 2048


def ticks(moment: datetime) -> int:
    return round((moment - FIRST_DAY).total_seconds()) * 10_000_000


@dataclass
class Obj:
    kind: int
    tag: int
    key: int
    parent: int = 0
    stamp: int = 1
    words: Mapping[int, int] = field(default_factory=dict)
    bytes_at: Mapping[int, int] = field(default_factory=dict)
    moments: Mapping[int, datetime] = field(default_factory=dict)
    texts: Mapping[int, str] = field(default_factory=dict)
    blobs: Mapping[int, bytes] = field(default_factory=dict)
    fixed_texts: Mapping[int, str] = field(default_factory=dict)
    fixed_blobs: Mapping[int, bytes] = field(default_factory=dict)
    trailing: bytes = b""

    def encoded(self) -> bytes:
        head = bytearray(self.tag)
        fixed = bytearray()
        for at, text in self.fixed_texts.items():
            fixed += self._place(head, at, len(fixed), wide(text))
        for at, blob in self.fixed_blobs.items():
            fixed += self._place(head, at, len(fixed), blob)
        tail = bytearray()
        for at, text in self.texts.items():
            tail += self._place(head, at, len(tail), wide(text))
        for at, blob in self.blobs.items():
            tail += self._place(head, at, len(tail), blob)
        for at, value in self.words.items():
            struct.pack_into("<I", head, at, value)
        for at, moment in self.moments.items():
            struct.pack_into("<Q", head, at, ticks(moment))
        for at, value in self.bytes_at.items():
            head[at] |= value
        struct.pack_into("<I", head, 20, self.key)
        struct.pack_into("<I", head, 40, self.key)
        struct.pack_into("<I", head, 32, self.parent)
        struct.pack_into("<I", head, 104, len(fixed))
        struct.pack_into("<Q", head, 112, self.stamp)
        length = len(head) + len(fixed) + len(tail) + len(self.trailing)
        struct.pack_into("<HHIHH", head, 0, 5, self.tag, length, 0, self.kind)
        return struct.pack("<I", length) + bytes(head) + bytes(fixed) + bytes(tail) + self.trailing

    @staticmethod
    def _place(head: bytearray, at: int, start: int, content: bytes) -> bytes:
        struct.pack_into("<II", head, at, start, len(content))
        return content


def wide(text: str) -> bytes:
    return (text + "\0").encode("utf-16-le")


def block(objects: Sequence[Obj], key: int) -> bytes:
    payload = b"".join(item.encoded() for item in objects)
    packed: bytes = import_module("lz4.block").compress(payload, store_size=False)
    checked = BLOCK_MAGIC + struct.pack("<IIII", 8, len(packed), len(payload), 4)
    body = checked + struct.pack("<Q", key) + packed
    payload_sum = struct.pack("<I", zlib.crc32(body))
    header_sum = struct.pack("<I", zlib.crc32(payload_sum + checked))
    return header_sum + payload_sum + body


@dataclass
class StoreBuilder:
    path: Path
    blocks: dict[int, bytes] = field(default_factory=dict)
    unlisted: set[int] = field(default_factory=set)
    crowded: bool = False
    switch: int = 0
    turn: int = 0
    _next: int = BLOCKS_START

    def add(self, *objects: Obj, listed: bool = True) -> int:
        offset = self._next
        content = block(objects, objects[0].key)
        self.blocks[offset] = content
        self._next += -(-len(content) // ENTRY_UNIT) * ENTRY_UNIT
        if not listed:
            self.unlisted.add(offset)
        return offset

    def save(self) -> Path:
        self.turn += 1
        raw = bytearray(max(self._next, BLOCKS_START))
        listed = [offset for offset in self.blocks if offset not in self.unlisted]
        head = bytearray(HEAD_BYTES)
        head[:9] = b"Nostromoi"
        head[SWITCH] = self.switch
        struct.pack_into("<I", head, 0x30, self.turn)
        ROOT.pack_into(head, ROOTS[self.switch], DIRECTORY_START, 0, len(listed), 0)
        raw[:HEAD_BYTES] = head
        for offset, content in self.blocks.items():
            raw[offset : offset + len(content)] = content
        slots = bytearray(SLOT_BYTES)
        if self.crowded:
            bucket_at = len(raw)
            raw += bucket(listed, slot=7)
            SLOT.pack_into(slots, 7 * SLOT.size, bucket_at // SLOT_UNIT + 1, 1)
        else:
            for slot, offset in enumerate(listed):
                SLOT.pack_into(slots, slot * SLOT.size, offset // SLOT_UNIT, 1)
        raw[DIRECTORY_START : DIRECTORY_START + SLOT_BYTES] = slots
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.path.write_bytes(bytes(raw))
        return self.path


def entry(offset: int, long_key: bool) -> bytes:
    key = bytes(16 if long_key else 8)
    return ENTRY.pack(offset // ENTRY_UNIT, len(key), 1) + key


def bucket(offsets: Sequence[int], slot: int) -> bytes:
    entries = b"".join(entry(offset, long_key=at == 1) for at, offset in enumerate(offsets))
    used = BUCKET_HEAD.size + len(entries)
    size = -(-used // BUCKET_BYTES) * BUCKET_BYTES
    head = BUCKET_HEAD.pack(b"\0" * 8, BUCKET_MAGIC, slot, size, used, len(offsets))
    return (head + entries).ljust(size, b"\0")
