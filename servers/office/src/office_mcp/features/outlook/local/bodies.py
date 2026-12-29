from __future__ import annotations

import gzip
import zlib
from collections.abc import Iterator
from dataclasses import dataclass
from pathlib import Path

from office_mcp.shared.hxstore.index import StoreIndex
from office_mcp.shared.hxstore.objects import LENGTH_MASK, WORD_PAIR, HxObject
from office_mcp.shared.hxstore.tables import Table

FILES = "Files"
FILE_PREFIX = "~/Files/"
WORD_BYTES = 4
OWN_TEXT = 1 << 31
MIN_HTML = 8
MAX_BODY_BYTES = 16 * 1024 * 1024
GZIP_MAGIC = b"\x1f\x8b"


@dataclass(frozen=True)
class Candidate:
    owned: bool
    length: int
    content: bytes


class StoredBodies:
    def __init__(self, index: StoreIndex, bodies: Table[int, None], profile: Path) -> None:
        self._index = index
        self._bodies = bodies
        self._profile = profile

    def is_empty(self, message: int) -> bool:
        copies = self._bodies.copies(message)
        item = self._index.load(copies[0].place) if copies else None
        return item is not None and not any(inline_bodies(item)) and not any(body_paths(item))

    def html(self, message: int) -> str | None:
        for copy in self._bodies.copies(message):
            item = self._index.load(copy.place)
            content = self._content(item) if item is not None else None
            if content:
                return content.decode("utf-8", "replace")
        return None

    def _content(self, item: HxObject) -> bytes | None:
        inline = max(
            inline_bodies(item), key=lambda found: (found.owned, found.length), default=None
        )
        if inline is not None:
            return inline.content
        path = max(body_paths(item), key=len, default=None)
        return self._read_file(path) if path is not None else None

    def _read_file(self, path: str) -> bytes | None:
        root = (self._profile / FILES).resolve()
        target = (self._profile / path.removeprefix("~/")).resolve()
        if not target.is_relative_to(root):
            return None
        try:
            with target.open("rb") as handle:
                packed = handle.read(len(GZIP_MAGIC)) == GZIP_MAGIC
                handle.seek(0)
                if packed:
                    with gzip.open(handle) as unpacked:
                        return unpacked.read(MAX_BODY_BYTES)
                return handle.read(MAX_BODY_BYTES)
        except (OSError, EOFError, zlib.error):
            return None


def text_pairs(item: HxObject) -> Iterator[tuple[int, int, bool]]:
    base = item.text_base
    limit = min(item.tag, len(item.raw)) - WORD_PAIR.size
    for at in range(0, limit + 1, WORD_BYTES):
        offset, flagged = WORD_PAIR.unpack_from(item.raw, at)
        length = flagged & LENGTH_MASK
        start = base + offset
        if length >= MIN_HTML and start + length <= len(item.raw):
            yield start, start + length, bool(flagged & OWN_TEXT)


def inline_bodies(item: HxObject) -> Iterator[Candidate]:
    for start, end, owned in text_pairs(item):
        content = item.raw[start:end].rstrip(b"\x00")
        if content.startswith(b"<") and b"\x00" not in content[:MIN_HTML]:
            yield Candidate(owned, len(content), content)


def body_paths(item: HxObject) -> Iterator[str]:
    prefix = FILE_PREFIX.encode("utf-16-le")
    for start, end, _owned in text_pairs(item):
        if item.raw.startswith(prefix, start):
            yield item.raw[start:end].decode("utf-16-le", "replace").partition("\x00")[0]
