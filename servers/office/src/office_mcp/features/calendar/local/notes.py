from __future__ import annotations

from collections.abc import Callable

from office_mcp.shared.html_text import html_text
from office_mcp.shared.hxstore.index import StoreIndex
from office_mcp.shared.hxstore.tables import Table

NOTES = 600

Notes = Callable[[int], str]


def stored_notes(index: StoreIndex, details: Table[int, str]) -> Notes:
    def notes(detail: int) -> str:
        for copy in details.copies(detail):
            item = index.load(copy.place)
            found = item.span(NOTES, item.text_base) if item is not None else None
            if item is not None and found is not None:
                html = item.raw[found[0] : found[1]].rstrip(b"\x00").decode("utf-8", "replace")
                return html_text(html)
        return ""

    return notes
