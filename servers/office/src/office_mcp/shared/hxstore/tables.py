from __future__ import annotations

from collections.abc import Callable, Hashable, Iterator
from dataclasses import dataclass

from office_mcp.shared.hxstore.blocks import BlockRef
from office_mcp.shared.hxstore.objects import HxObject

Rank = tuple[int, ...]


@dataclass(frozen=True, slots=True)
class Place:
    block: BlockRef
    position: int


@dataclass(frozen=True, slots=True)
class Copy[R]:
    rank: Rank
    place: Place
    record: R
    round: int = 0

    @property
    def order(self) -> tuple[Rank, int, int, int]:
        return (self.rank, -self.round, self.place.block.offset, self.place.position)


def object_key(item: HxObject) -> int:
    return item.key


def object_rank(item: HxObject) -> Rank:
    return (int(item.trusted), item.stamp)


class Table[K: Hashable, R]:
    def __init__(
        self,
        kind: int,
        tag: int,
        read: Callable[[HxObject], R],
        key: Callable[[HxObject], K],
        rank: Callable[[HxObject], Rank] = object_rank,
    ) -> None:
        self.kind = kind
        self.tag = tag
        self._read = read
        self._key = key
        self._rank = rank
        self._round = 0
        self._copies: dict[K, list[Copy[R]]] = {}
        self._latest: dict[K, Copy[R]] = {}

    def __len__(self) -> int:
        return len(self._latest)

    def begin_round(self) -> None:
        self._round += 1

    def add(self, item: HxObject, place: Place) -> K:
        key = self._key(item)
        copy = Copy(self._rank(item), place, self._read(item), self._round)
        self._copies.setdefault(key, []).append(copy)
        latest = self._latest.get(key)
        if latest is None or copy.order > latest.order:
            self._latest[key] = copy
        return key

    def drop(self, key: K, place: Place) -> None:
        kept = [copy for copy in self._copies.get(key, ()) if copy.place != place]
        if not kept:
            self._copies.pop(key, None)
            self._latest.pop(key, None)
            return
        self._copies[key] = kept
        if self._latest[key].place == place:
            self._latest[key] = max(kept, key=lambda copy: copy.order)

    def get(self, key: K) -> R | None:
        latest = self._latest.get(key)
        return latest.record if latest is not None else None

    def records(self) -> Iterator[R]:
        return (copy.record for copy in self._latest.values())

    def places(self) -> dict[K, Place]:
        return {key: copy.place for key, copy in self._latest.items()}

    def items(self) -> Iterator[tuple[K, R]]:
        return ((key, copy.record) for key, copy in self._latest.items())

    def copies(self, key: K) -> list[Copy[R]]:
        return sorted(self._copies.get(key, ()), key=lambda copy: copy.order, reverse=True)
