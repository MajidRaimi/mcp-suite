from __future__ import annotations

from collections.abc import Iterable


class Notices:
    def __init__(self) -> None:
        self._texts: dict[str, None] = {}

    def add(self, texts: Iterable[str]) -> None:
        self._texts.update(dict.fromkeys(texts))

    def take(self) -> tuple[str, ...]:
        found = tuple(self._texts)
        self._texts.clear()
        return found
