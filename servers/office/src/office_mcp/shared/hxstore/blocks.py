from __future__ import annotations

import os
import struct
import zlib
from collections.abc import Iterator
from contextlib import closing
from dataclasses import dataclass
from importlib import import_module
from pathlib import Path
from typing import BinaryIO, Protocol, cast

from office_mcp.shared.errors import LocalStoreError
from office_mcp.shared.hxstore.directory import Directory, read_directory

FILE_MAGIC = b"Nostromo"
FILE_VERSION = b"i"
BLOCK_MAGIC = bytes.fromhex("056a703b6445025d")
BLOCK_HEADER = struct.Struct("<IIQIIII")
MAGIC_OFFSET = 8
HEADER_CHECKED = slice(4, 32)
HEADER_BYTES = 40
BLOCK_TYPE = 8
BLOCK_CONSTANT = 4
MAX_INFLATED = 32 * 1024 * 1024
CHUNK_BYTES = 16 * 1024 * 1024
NOT_READABLE = "Outlook's local store could not be read"


class Inflater(Protocol):
    def decompress(self, source: bytes, uncompressed_size: int) -> bytes: ...


def lz4_inflater() -> Inflater:
    return cast("Inflater", import_module("lz4.block"))


@dataclass(frozen=True, slots=True)
class BlockRef:
    offset: int
    header_sum: int
    payload_sum: int
    packed: int
    inflated: int


@dataclass(frozen=True, slots=True)
class FileStamp:
    inode: int
    size: int
    modified_ns: int


class StoreFile:
    def __init__(self, path: Path, inflater: Inflater) -> None:
        self._path = path
        self._inflater = inflater

    @property
    def folder(self) -> Path:
        return self._path.parent

    def stamp(self) -> FileStamp:
        try:
            found = self._path.stat()
        except OSError as error:
            raise LocalStoreError(NOT_READABLE) from error
        return FileStamp(found.st_ino, found.st_size, found.st_mtime_ns)

    def refs(self) -> set[BlockRef]:
        with closing(self._open()) as handle:
            if handle.read(len(FILE_MAGIC) + 1) != FILE_MAGIC + FILE_VERSION:
                raise LocalStoreError("Outlook's local store has an unknown version")
            return set(block_refs(handle))

    def directory(self) -> Directory | None:
        with closing(self._open()) as handle:
            return read_directory(handle.fileno())

    def payloads(self, refs: list[BlockRef]) -> Iterator[tuple[BlockRef, bytes | None]]:
        with closing(self._open()) as handle:
            for ref in sorted(refs, key=lambda item: item.offset):
                yield ref, self._payload(handle, ref)

    def payload(self, ref: BlockRef) -> bytes | None:
        with closing(self._open()) as handle:
            return self._payload(handle, ref)

    def _open(self) -> BinaryIO:
        try:
            return self._path.open("rb", buffering=0)
        except OSError as error:
            raise LocalStoreError(NOT_READABLE) from error

    def _payload(self, handle: BinaryIO, ref: BlockRef) -> bytes | None:
        checked = os.pread(
            handle.fileno(), HEADER_BYTES - MAGIC_OFFSET + ref.packed, ref.offset + 8
        )
        if zlib.crc32(checked) != ref.payload_sum:
            return None
        try:
            inflated = self._inflater.decompress(checked[32:], uncompressed_size=ref.inflated)
        except (ValueError, RuntimeError):
            return None
        return inflated if len(inflated) == ref.inflated else None


def block_refs(handle: BinaryIO) -> Iterator[BlockRef]:
    start = 0
    while chunk := os.pread(handle.fileno(), CHUNK_BYTES + HEADER_BYTES, start):
        yield from chunk_refs(chunk, start)
        start += CHUNK_BYTES


def chunk_refs(chunk: bytes, start: int) -> Iterator[BlockRef]:
    found = chunk.find(BLOCK_MAGIC, MAGIC_OFFSET)
    while found != -1:
        at = found - MAGIC_OFFSET
        if at < CHUNK_BYTES and (ref := parse_header(chunk, at, start)) is not None:
            yield ref
        found = chunk.find(BLOCK_MAGIC, found + len(BLOCK_MAGIC))


def parse_header(chunk: bytes, at: int, start: int) -> BlockRef | None:
    if at + HEADER_BYTES > len(chunk):
        return None
    header_sum, payload_sum, _, kind, packed, inflated, constant = BLOCK_HEADER.unpack_from(
        chunk, at
    )
    if kind != BLOCK_TYPE or constant != BLOCK_CONSTANT or not 0 < inflated <= MAX_INFLATED:
        return None
    if zlib.crc32(chunk[at + HEADER_CHECKED.start : at + HEADER_CHECKED.stop]) != header_sum:
        return None
    return BlockRef(start + at, header_sum, payload_sum, packed, inflated)
