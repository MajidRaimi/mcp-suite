from __future__ import annotations

import json
from collections.abc import Callable, Iterable
from dataclasses import dataclass, replace
from typing import Any

Record = dict[str, Any]
MAX_RESULT_CHARS = 36_000
PRINTED_INDENT = 8
CUT_MARK = " [truncated: {count} more characters]"
MARK_ROOM = 60
SHRINK_STEP = 0.75


@dataclass(frozen=True)
class Page:
    records: tuple[Record, ...]
    left_out: int
    shortened: bool = False

    @property
    def truncated(self) -> bool:
        return self.shortened or self.left_out > 0

    def reversed(self) -> Page:
        return replace(self, records=self.records[::-1])


def printed_size(value: object) -> int:
    return len(json.dumps(value, ensure_ascii=False, indent=PRINTED_INDENT))


def cut_text(text: str, room: int) -> str:
    if printed_size(text) <= room:
        return text
    kept = max(room - MARK_ROOM, 0)
    while kept and printed_size(text[:kept]) > room - MARK_ROOM:
        kept = int(kept * SHRINK_STEP)
    return text[:kept] + CUT_MARK.format(count=len(text) - kept)


def cut_field(field: str) -> Callable[[Record, int], Record]:
    def shorten(record: Record, room: int) -> Record:
        rest = printed_size({**record, field: ""})
        return {**record, field: cut_text(str(record[field]), room - rest)}

    return shorten


def fill_page(
    records: Iterable[Record],
    shorten: Callable[[Record, int], Record],
    room: int = MAX_RESULT_CHARS,
) -> Page:
    waiting = list(records)
    kept: list[Record] = []
    used = 0
    for record in waiting:
        size = printed_size(record)
        if used + size > room:
            if kept:
                break
            return Page((shorten(record, room),), len(waiting) - 1, shortened=True)
        kept.append(record)
        used += size
    return Page(tuple(kept), len(waiting) - len(kept))
