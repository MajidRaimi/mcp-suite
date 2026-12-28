from __future__ import annotations

import re
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass, replace
from datetime import date

from office_mcp.features.outlook.gateway import OutlookGateway
from office_mcp.features.outlook.listing import SNOOZED, has_twins, parse_rows, shared_key
from office_mcp.features.outlook.matching import subject_tail
from office_mcp.features.outlook.models import Row, Summary
from office_mcp.features.outlook.rows import Locator, older_than
from office_mcp.features.outlook.window import OutlookMode
from office_mcp.shared.node import Node
from office_mcp.shared.text import normalize
from office_mcp.shared.waiting import Waiter

COMPLETED = "completed"
CONTENT_CHARS = 120
GONE_WAIT = 5.0
EMPTY_ROUNDS = 4
LIST_MODES = frozenset({OutlookMode.MAIL, OutlookMode.SEARCH})
STATE_WAIT = 4.0
SELECT_WAIT = 3.0
MULTI_SELECTION = re.compile(
    r"\b\d+\s+(?:items|conversations|messages)\s+selected\b|\bselected\s+\d+\s+items\b",
    re.IGNORECASE,
)


@dataclass(frozen=True)
class Target:
    key: str
    locator: Locator
    row: Row

    @property
    def label(self) -> str:
        return self.row.summary.title[:80]

    @property
    def folder(self) -> str:
        return self.row.summary.folder


@dataclass(frozen=True)
class Place:
    summary: Summary
    alike: int
    around: frozenset[str]

    @classmethod
    def of(cls, summary: Summary, rows: Sequence[Row]) -> Place:
        keys = [shared_key(row.summary) for row in rows]
        own = shared_key(summary)
        return cls(summary, keys.count(own), frozenset(key for key in keys if key != own))

    def left_by(self, rows: Sequence[Row]) -> bool:
        own = shared_key(self.summary)
        same = [row for row in rows if shared_key(row.summary) == own]
        if len(same) >= self.alike and not any(self._refiled(row) for row in same):
            return False
        shown = [shared_key(row.summary) for row in rows]
        if self.around and not self.around.intersection(shown):
            return False
        return not self._changed_in_place(rows, shown)

    def _refiled(self, row: Row) -> bool:
        folder = normalize(row.summary.folder)
        return bool(folder) and folder != normalize(self.summary.folder)

    def _changed_in_place(self, rows: Sequence[Row], shown: Sequence[str]) -> bool:
        known = self.around | {shared_key(self.summary)}
        last = max((n for n, key in enumerate(shown) if key in self.around), default=-1)
        subject = subject_tail(self.summary.title)
        return any(
            key not in known and subject_tail(row.summary.title) == subject
            for row, key in zip(rows[:last], shown[:last], strict=True)
        )


class RowWatch:
    def __init__(self, outlook: OutlookGateway, waiter: Waiter, today: Callable[[], date]) -> None:
        self._outlook = outlook
        self._waiter = waiter
        self._today = today
        self._dates: dict[str, str | None] = {}
        self._twins: set[str] = set()
        self._snoozed: dict[tuple[str, str], str] = {}

    def follow(self, row: Row) -> None:
        self._dates[row.summary.key] = row.summary.date
        if has_twins(row.summary):
            self._twins.add(row.summary.key)
        content = content_of(row.summary)
        if SNOOZED in row.summary.flags:
            self._snoozed[content] = row.summary.key
        elif self._snoozed.get(content) != row.summary.key:
            self._snoozed.pop(content, None)

    def around(self, key: str) -> list[Row]:
        return self._read(lambda rows: any(row.summary.key == key for row in rows[:-1]))

    def find(self, key: str) -> Row | None:
        date_seen = self._dates.get(key)

        def enough(rows: Sequence[Row]) -> bool:
            return any(row.summary.key == key for row in rows) or older_than(rows, date_seen)

        found = next((row for row in self._read(enough) if row.summary.key == key), None)
        if found is not None:
            self.follow(found)
        return found

    def selected_rows(self, key: str = "") -> list[Row]:
        count = len(self._outlook.selected_rows())
        if count == 0:
            return []

        def enough(nodes: list[Node]) -> bool:
            if sum(1 for node in nodes[:-1] if node.selected) < count:
                return False
            return key not in self._twins or self._past_day_of(key, nodes)

        rows = self._outlook.message_rows(enough)
        return [row for row in self._parse(rows) if row.node.selected]

    def _past_day_of(self, key: str, nodes: list[Node]) -> bool:
        return older_than(self._parse(nodes), self._dates.get(key))

    def selected_keys(self, key: str = "") -> list[str]:
        return [row.summary.key for row in self.selected_rows(key)]

    def multi_selection_shown(self) -> bool:
        return shows_multi_selection(self._outlook.reading_pane(with_body=False))

    def wait_selected(self, key: str, timeout: float = SELECT_WAIT) -> bool:
        return bool(self._waiter.until(lambda: self.selected_keys(key) == [key], timeout))

    def place_of(self, row: Row) -> Place:
        return Place.of(row.summary, self._read_day(row.summary.date))

    def wait_left(self, place: Place, timeout: float = GONE_WAIT) -> bool:
        return bool(self._waiter.until(lambda: self._has_left(place), timeout))

    def _has_left(self, place: Place) -> bool:
        rows = self._read_day(place.summary.date)
        if rows:
            return place.left_by(rows)
        return not place.around and self._stays_empty()

    def _stays_empty(self) -> bool:
        if self._outlook.mode() not in LIST_MODES:
            return False
        return self._waiter.settle(self._outlook.message_count, stable_rounds=EMPTY_ROUNDS) == 0

    def _read_day(self, day: str | None) -> list[Row]:
        return self._read(lambda rows: older_than(rows, day))

    def wait_for(
        self, key: str, check: Callable[[Summary], bool], timeout: float = STATE_WAIT
    ) -> bool:
        return bool(self._waiter.until(lambda: self._matches(key, check), timeout))

    def _matches(self, key: str, check: Callable[[Summary], bool]) -> bool:
        row = self.find(key)
        return row is not None and check(row.summary)

    def _read(self, enough: Callable[[Sequence[Row]], bool]) -> list[Row]:
        return self._parse(self._outlook.message_rows(lambda nodes: enough(self._parse(nodes))))

    def _parse(self, nodes: list[Node]) -> list[Row]:
        rows = parse_rows(nodes, self._today())
        return with_snoozed_keys(rows, self._snoozed) if self._snoozed else rows


def content_of(summary: Summary) -> tuple[str, str]:
    return normalize(subject_tail(summary.title)), summary.preview[:CONTENT_CHARS]


def with_snoozed_keys(rows: list[Row], snoozed: Mapping[tuple[str, str], str]) -> list[Row]:
    contents = [content_of(row.summary) for row in rows]
    return [
        replace(row, summary=replace(row.summary, key=snoozed[content]))
        if content in snoozed and contents.count(content) == 1
        else row
        for row, content in zip(rows, contents, strict=True)
    ]


def is_unread(summary: Summary) -> bool:
    return summary.unread


def is_read(summary: Summary) -> bool:
    return not summary.unread


def is_flagged(summary: Summary) -> bool:
    return summary.flagged


def is_unflagged(summary: Summary) -> bool:
    return not summary.flagged and COMPLETED not in summary.flags


def shows_multi_selection(pane: Node | None) -> bool:
    if pane is None:
        return False
    return any(
        MULTI_SELECTION.search(part)
        for node in pane.walk()
        for part in (node.title, node.value, node.description)
        if part
    )
