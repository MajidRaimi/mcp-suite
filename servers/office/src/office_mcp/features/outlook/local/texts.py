from __future__ import annotations

import threading
from dataclasses import dataclass

from office_mcp.features.outlook.local.bodies import StoredBodies
from office_mcp.features.outlook.local.layout import MailTables
from office_mcp.features.outlook.local.words import content_words
from office_mcp.shared.hxstore.index import StoreIndex
from office_mcp.shared.hxstore.tables import Place


@dataclass(frozen=True, slots=True)
class KnownText:
    place: Place
    words: str


class BodyTexts:
    def __init__(self, index: StoreIndex, tables: MailTables, bodies: StoredBodies) -> None:
        self._index = index
        self._tables = tables
        self._bodies = bodies
        self._texts: dict[int, KnownText] = {}
        self._complete = threading.Event()

    @property
    def complete(self) -> bool:
        return self._complete.is_set()

    def of(self, message: int) -> str:
        known = self._texts.get(message)
        return known.words if known is not None else ""

    def update(self) -> None:
        with self._index.current():
            places = self._tables.bodies.places()
        for message, place in places.items():
            known = self._texts.get(message)
            if known is None or known.place != place:
                self._texts[message] = KnownText(place, self._words(message))
        for message in self._texts.keys() - places.keys():
            del self._texts[message]
        self._complete.set()

    def _words(self, message: int) -> str:
        html = self._bodies.html(message)
        return content_words(html) if html is not None else ""
