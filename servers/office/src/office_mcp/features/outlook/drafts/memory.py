from __future__ import annotations

from collections import OrderedDict
from dataclasses import dataclass, replace

from office_mcp.features.outlook.drafts.models import DraftPage
from office_mcp.features.outlook.models import Row, Summary
from office_mcp.shared.drafts import canonical_text

CAPACITY = 50
PREVIEW_LENGTH = 120


@dataclass(frozen=True)
class SavedRow:
    title: str
    preview: str
    page: DraftPage


@dataclass(frozen=True)
class FoundDraft:
    row: Row
    saved: DraftPage | None = None


class DraftMemory:
    def __init__(self) -> None:
        self._saved: OrderedDict[str, SavedRow] = OrderedDict()

    def remember(self, summary: Summary, page: DraftPage) -> None:
        self._saved[summary.key] = SavedRow(summary.title, shown_preview(summary), page)
        self._saved.move_to_end(summary.key)
        while len(self._saved) > CAPACITY:
            self._saved.popitem(last=False)

    def find_moved(self, key: str, rows: list[Row]) -> FoundDraft | None:
        saved = self._saved.get(key)
        if saved is None:
            return None
        same = [
            row
            for row in rows
            if (row.summary.title, shown_preview(row.summary)) == (saved.title, saved.preview)
        ]
        return FoundDraft(same[0], saved.page) if len(same) == 1 else None


def shown_preview(summary: Summary) -> str:
    return summary.preview[:PREVIEW_LENGTH]


def same_content(saved: DraftPage, shown: DraftPage) -> bool:
    return comparable(saved) == comparable(shown)


def comparable(page: DraftPage) -> DraftPage:
    return replace(page, body=canonical_text(page.body), key="", scheduled_for="")
