from __future__ import annotations

import os
import struct
import zlib
from dataclasses import dataclass

HEAD_BYTES = 256
SWITCH = 0x2C
ROOTS = (0x58, 0x78)
ROOT = struct.Struct("<QQII")
SLOTS = 65_536
SLOT = struct.Struct("<IB")
SLOT_BYTES = SLOTS * SLOT.size
SLOT_UNIT = 256
CROWDED = 1
BUCKET_BYTES = 512
MAX_BUCKET_BYTES = 65_536
BUCKET_MAGIC = bytes.fromhex("25f53a6a1dbcb3a7")
BUCKET_HEAD = struct.Struct("<8s8sIIII")
ENTRY = struct.Struct("<III")
KEY_SIZES = (8, 16)
ENTRY_UNIT = 512


@dataclass(frozen=True, slots=True)
class Directory:
    version: int
    offsets: frozenset[int]


def read_directory(descriptor: int) -> Directory | None:
    head = os.pread(descriptor, HEAD_BYTES, 0)
    if len(head) < HEAD_BYTES or head[SWITCH] >= len(ROOTS):
        return None
    start, _, count, _ = ROOT.unpack_from(head, ROOTS[head[SWITCH]])
    slots = os.pread(descriptor, SLOT_BYTES, start)
    if len(slots) < SLOT_BYTES:
        return None
    offsets: set[int] = set()
    for slot, (where, _) in enumerate(SLOT.iter_unpack(slots)):
        if where & CROWDED:
            crowded = bucket_offsets(descriptor, (where - CROWDED) * SLOT_UNIT, slot)
            if crowded is None:
                return None
            offsets.update(crowded)
        elif where:
            offsets.add(where * SLOT_UNIT)
    if len(offsets) != count or os.pread(descriptor, HEAD_BYTES, 0) != head:
        return None
    return Directory(zlib.crc32(head), frozenset(offsets))


def bucket_offsets(descriptor: int, start: int, slot: int) -> list[int] | None:
    raw = os.pread(descriptor, BUCKET_BYTES, start)
    if len(raw) < BUCKET_BYTES:
        return None
    _, magic, owner, size, used, count = BUCKET_HEAD.unpack_from(raw)
    if magic != BUCKET_MAGIC or owner != slot or used < BUCKET_HEAD.size:
        return None
    if used > size or size > MAX_BUCKET_BYTES:
        return None
    if size > BUCKET_BYTES:
        raw = os.pread(descriptor, size, start)
    if len(raw) < used:
        return None
    return listed_offsets(raw[BUCKET_HEAD.size : used], count)


def listed_offsets(entries: bytes, count: int) -> list[int] | None:
    offsets: list[int] = []
    at = 0
    while at + ENTRY.size <= len(entries):
        where, key_size, _ = ENTRY.unpack_from(entries, at)
        if key_size not in KEY_SIZES:
            return None
        offsets.append(where * ENTRY_UNIT)
        at += ENTRY.size + key_size
    return offsets if at == len(entries) and len(offsets) == count else None
