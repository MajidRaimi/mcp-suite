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
        self._absent: dict[int, Place] = {}
        self._complete = threading.Event()

    @property
    def complete(self) -> bool:
        return self._complete.is_set()

    def of(self, message: int) -> str | None:
        known = self._texts.get(message)
        return known.words if known is not None else None

    def update(self) -> None:
        self._absent = {}
        self.catch_up()
        self._complete.set()

    def catch_up(self) -> None:
        with self._index.current():
            places = self._tables.bodies.places()
        for message, place in places.items():
            known = self._texts.get(message)
            if (known is None or known.place != place) and self._absent.get(message) != place:
                self._read(message, place)
        for message in set(self._texts) - places.keys():
            self._texts.pop(message, None)

    def _read(self, message: int, place: Place) -> None:
        html = self._bodies.html(message)
        if html is None and self._bodies.is_empty(message):
            html = ""
        if html is None:
            self._texts.pop(message, None)
            self._absent[message] = place
        else:
            self._texts[message] = KnownText(place, content_words(html))
