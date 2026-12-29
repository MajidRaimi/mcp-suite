from __future__ import annotations

import threading
from collections.abc import Hashable, Iterator, Sequence
from contextlib import contextmanager
from dataclasses import dataclass
from datetime import UTC, datetime
from typing import Any, Protocol

from office_mcp.shared.errors import LocalStoreError
from office_mcp.shared.hxstore.blocks import BlockRef, FileStamp
from office_mcp.shared.hxstore.directory import Directory
from office_mcp.shared.hxstore.objects import HxObject, object_at, objects
from office_mcp.shared.hxstore.tables import Place, Table

ROUNDS = 3
TURNS_TO_LIST = 2
MAX_MISSED = 9
NANOSECONDS = 1_000_000_000
MAX_DAMAGED_SHARE = 0.02
MIN_DAMAGED = 20
UNKNOWN_LAYOUT = "Outlook's local store has a layout that this server does not know"
NOT_LISTED = "the list of current entries in Outlook's local store could not be read just now"
TOO_DAMAGED = "too much of Outlook's local store could not be read just now"


class Blocks(Protocol):
    def stamp(self) -> FileStamp: ...

    def refs(self) -> set[BlockRef]: ...

    def directory(self) -> Directory | None: ...

    def payloads(self, refs: list[BlockRef]) -> Iterator[tuple[BlockRef, bytes | None]]: ...

    def payload(self, ref: BlockRef) -> bytes | None: ...


@dataclass(frozen=True, slots=True)
class Held:
    table: Table[Any, Any]
    key: Hashable
    place: Place


class Listed:
    def __init__(self) -> None:
        self._version: int | None = None
        self._missed = 0
        self._turn = 0
        self._new: dict[BlockRef, int] = {}
        self._gone: set[BlockRef] = set()
        self._listed: set[BlockRef] = set()

    @property
    def up_to_date(self) -> bool:
        return self._version is not None and self._missed == 0

    @property
    def known(self) -> bool:
        return self._version is not None and self._missed <= MAX_MISSED

    def lists(self, ref: BlockRef) -> bool:
        return ref in self._listed

    def current(self, refs: set[BlockRef], directory: Directory | None) -> set[BlockRef]:
        if directory is None:
            self._missed += 1
        else:
            self._missed = 0
            self._read(refs, directory)
        return refs - self._gone

    def _read(self, refs: set[BlockRef], directory: Directory) -> None:
        first = self._version is None
        if directory.version != self._version:
            self._version = directory.version
            self._turn += 1
        listed = {ref for ref in refs if ref.offset in directory.offsets}
        waiting = refs - listed
        known = waiting if first else waiting & (self._gone | self._listed)
        self._new = {ref: self._new.get(ref, self._turn) for ref in waiting - known}
        overdue = {ref for ref, turn in self._new.items() if self._turn - turn >= TURNS_TO_LIST}
        self._gone = known | overdue
        self._listed = listed


class StoreIndex:
    def __init__(self, blocks: Blocks, tables: Sequence[Table[Any, Any]]) -> None:
        self._blocks = blocks
        self._tables = {table.kind: table for table in tables}
        self._held: dict[BlockRef, tuple[Held, ...]] = {}
        self._listed = Listed()
        self._stamp: FileStamp | None = None
        self._unknown = False
        self._lock = threading.RLock()
        self.revision = 0

    @property
    def ready(self) -> bool:
        return self._stamp is not None and self._listed.known and not self._unknown

    @property
    def refusal(self) -> str:
        return UNKNOWN_LAYOUT if self._unknown else ""

    @property
    def written_at(self) -> datetime | None:
        if self._stamp is None:
            return None
        return datetime.fromtimestamp(self._stamp.modified_ns / NANOSECONDS, UTC)

    @contextmanager
    def current(self) -> Iterator[int]:
        with self._lock:
            self._refresh()
            yield self.revision

    def refresh(self) -> None:
        with self._lock:
            self._refresh()

    def load(self, place: Place) -> HxObject | None:
        payload = self._blocks.payload(place.block)
        return object_at(payload, place.position) if payload is not None else None

    def _refresh(self) -> None:
        if self._unknown:
            raise LocalStoreError(UNKNOWN_LAYOUT)
        for _ in range(ROUNDS):
            stamp = self._blocks.stamp()
            if stamp == self._stamp and self._listed.up_to_date:
                return
            refs = self._blocks.refs()
            whole = self._take(self._listed.current(refs, self._blocks.directory()))
            self._stamp = stamp if whole else None
        if not self._listed.known:
            raise LocalStoreError(NOT_LISTED)
        if self._stamp is None:
            raise LocalStoreError(TOO_DAMAGED)

    def _take(self, refs: set[BlockRef]) -> bool:
        added = [ref for ref in refs if ref not in self._held]
        gone = [ref for ref in self._held if ref not in refs]
        for table in self._tables.values():
            table.begin_round()
        damaged = 0
        whole = True
        for ref, payload in self._blocks.payloads(added):
            if payload is None:
                damaged += 1
                whole = whole and not self._listed.lists(ref)
                continue
            self._held[ref] = self._hold(ref, payload)
        for ref in gone:
            for held in self._held.pop(ref):
                held.table.drop(held.key, held.place)
        if added or gone:
            self.revision += 1
        if damaged > max(MIN_DAMAGED, len(refs) * MAX_DAMAGED_SHARE):
            raise LocalStoreError(TOO_DAMAGED)
        return whole

    def _hold(self, ref: BlockRef, payload: bytes) -> tuple[Held, ...]:
        held: list[Held] = []
        for item in objects(payload, self._tables):
            table = self._tables[item.kind]
            if item.tag != table.tag:
                self._refuse(item)
                continue
            place = Place(ref, item.position)
            held.append(Held(table, table.add(item, place), place))
        return tuple(held)

    def _refuse(self, item: HxObject) -> None:
        if item.trusted:
            self._unknown = True
            raise LocalStoreError(UNKNOWN_LAYOUT)
