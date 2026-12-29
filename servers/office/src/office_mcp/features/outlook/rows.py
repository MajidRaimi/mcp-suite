from __future__ import annotations

import re
import threading
from collections import Counter, OrderedDict
from collections.abc import Callable, Sequence
from dataclasses import dataclass, replace
from datetime import date
from enum import StrEnum
from typing import TYPE_CHECKING

from office_mcp.features.outlook.listing import (
    PINNED_GROUP,
    TOP_RESULTS,
    folder_pairs,
    has_twins,
    in_top_results,
    parse_rows,
    pick_folder_pair,
    same_place,
    shared_key,
)
from office_mcp.features.outlook.models import Folder, Row, Summary
from office_mcp.features.outlook.notices import Notices
from office_mcp.features.outlook.place import mail_title
from office_mcp.features.outlook.window import FocusedTab, OutlookMode, OutlookModule
from office_mcp.shared.errors import (
    AmbiguousTargetError,
    TargetError,
    TargetNotFoundError,
    UiTimeoutError,
)
from office_mcp.shared.focus import FrontHook
from office_mcp.shared.node import Node
from office_mcp.shared.runner import Deadline
from office_mcp.shared.text import normalize
from office_mcp.shared.waiting import Waiter

if TYPE_CHECKING:
    from office_mcp.features.outlook.gateway import OutlookGateway

KEY_PATTERN = re.compile(r"^[0-9a-f]{12}$")
DEFAULT_FOLDER = "Inbox"
DEFAULT_CAPACITY = 5000
MAX_LOAD_MORE = 20
HEAD_ROWS = 5
TAB_SECONDS = 3.0
LIST_SECONDS = 5.0
SEARCH_SECONDS = 8.0
REFRESH_PAGES = 5
MAX_CANDIDATES = 6
SEARCH_SETTLE_ROUNDS = 2
KEYS_ONLY = "use the key from outlook_conversations or outlook_search"
UNSORTED_GROUPS = frozenset({TOP_RESULTS, PINNED_GROUP})
SEARCH_UNSURE = (
    "Outlook opened the search but its list did not change in time, so these results can be "
    "incomplete or still show the folder's own mail; search again before relying on them"
)
KEY_GONE = "the conversation changed or a day passed; list or search again"


class SearchScope(StrEnum):
    CURRENT_FOLDER = "Current Folder"
    SUBFOLDERS = "Subfolders"
    MAILBOX = "Current Mailbox"
    ALL = "All Mailboxes"


@dataclass(frozen=True)
class SearchState:
    query: str
    scope: SearchScope


@dataclass(frozen=True)
class FolderLocator:
    folder: str
    view: FocusedTab | None = None


@dataclass(frozen=True)
class SearchLocator:
    query: str
    scope: SearchScope


Locator = FolderLocator | SearchLocator
Enough = Callable[[Sequence[Row]], bool]


def is_key(ref: str) -> bool:
    return KEY_PATTERN.match(ref) is not None


@dataclass(frozen=True)
class Known:
    locator: Locator
    summary: Summary
    alone_in_folder: bool

    def twin_in(self, folder: str) -> str | None:
        if not self.alone_in_folder or not has_twins(self.summary):
            return None
        same = isinstance(self.locator, SearchLocator) and same_place(self.summary.folder, folder)
        return shared_key(self.summary) if same else None


class RefRegistry:
    def __init__(self, capacity: int = DEFAULT_CAPACITY) -> None:
        self._capacity = max(capacity, 1)
        self._entries: OrderedDict[str, Known] = OrderedDict()
        self._lock = threading.Lock()

    def remember(self, rows: Sequence[Row], locator: Locator) -> None:
        copies = Counter(
            (shared_key(row.summary), row.summary.folder) for row in rows if not in_top_results(row)
        )
        with self._lock:
            for row in rows:
                summary = row.summary
                alone = copies[(shared_key(summary), summary.folder)] <= 1
                self._entries[summary.key] = Known(locator, summary, alone)
                self._entries.move_to_end(summary.key)
            while len(self._entries) > self._capacity:
                self._entries.popitem(last=False)

    def known(self, key: str) -> Known | None:
        with self._lock:
            found = self._entries.get(key)
            if found is not None:
                self._entries.move_to_end(key)
            return found

    def forget_folder(self, *names: str) -> int:
        gone = {normalize(name) for name in names}
        with self._lock:
            keys = [key for key, known in self._entries.items() if places_of(known) & gone]
            for key in keys:
                del self._entries[key]
        return len(keys)

    def locate(self, key: str) -> Locator | None:
        found = self.known(key)
        return found.locator if found is not None else None


def places_of(known: Known) -> set[str]:
    listed = known.locator.folder if isinstance(known.locator, FolderLocator) else ""
    return {normalize(name) for name in (known.summary.folder, listed) if name}


def list_head(gateway: OutlookGateway) -> tuple[str, ...]:
    nodes = gateway.message_rows(lambda _nodes: True)
    return tuple(node.description for node in nodes[:HEAD_ROWS])


def open_folder(gateway: OutlookGateway, waiter: Waiter, name: str) -> None:
    before = list_head(gateway)
    if not select_folder(gateway, waiter, name) or not before:
        return
    if not waiter.until(lambda: list_head(gateway) != before, LIST_SECONDS):
        raise UiTimeoutError(
            f"Outlook opened {name!r} but kept showing the mail of the folder before it, so "
            "nothing was read"
        )


def select_folder(gateway: OutlookGateway, waiter: Waiter, name: str) -> bool:
    pairs = folder_pairs(gateway.folder_rows())
    if not pairs and normalize(mail_title(gateway).folder) == normalize(name):
        return False
    chosen = pick_folder_pair(pairs, name)
    if chosen is None:
        known = ", ".join(dict.fromkeys(folder.name for _, folder in pairs))
        raise TargetNotFoundError(f"no folder named {name!r}. Folders: {known}")
    node, folder = chosen
    if folder_shown(gateway, folder):
        return False
    gateway.select(node)
    waiter.require(
        lambda: folder_shown(gateway, folder),
        lambda: UiTimeoutError(f"Outlook did not open the folder {name!r} in time"),
    )
    return True


def folder_shown(gateway: OutlookGateway, wanted: Folder) -> bool:
    if normalize(mail_title(gateway).folder) != normalize(wanted.name):
        return False
    pairs = folder_pairs(gateway.folder_rows())
    selected = next((folder for node, folder in pairs if node.selected), None)
    if selected is None or normalize(selected.path) == normalize(wanted.path):
        return True
    return selected.favorite and only_named(wanted, [folder for _, folder in pairs])


def only_named(wanted: Folder, folders: Sequence[Folder]) -> bool:
    name = normalize(wanted.name)
    named = [folder for folder in folders if not folder.favorite and normalize(folder.name) == name]
    return len(named) == 1


def expired(deadline: Deadline | None) -> bool:
    return deadline is not None and deadline.expired()


def remaining(deadline: Deadline | None) -> float | None:
    return None if deadline is None else deadline.remaining()


def past_twins(key: str, rows: Sequence[Row]) -> bool:
    found = [row for row in rows if row.summary.key == key]
    if not found:
        return False
    return older_than(rows, found[-1].summary.date)


def older_than(rows: Sequence[Row], day: str | None) -> bool:
    days = dated_days(rows)
    if day is None or not days or days != sorted(days, reverse=True):
        return False
    return days[-1] < day


def dated_days(rows: Sequence[Row]) -> list[str]:
    return [
        row.summary.date
        for row in rows
        if row.summary.date is not None and normalize(row.summary.group) not in UNSORTED_GROUPS
    ]


def outside_top_results(rows: Sequence[Row]) -> Row | None:
    groups = [normalize(row.summary.group) for row in rows]
    if TOP_RESULTS not in groups or len(set(groups)) != len(groups):
        return None
    rest = [row for row, group in zip(rows, groups, strict=True) if group != TOP_RESULTS]
    return rest[0] if len(rest) == 1 else None


def single_by_key(ref: str, rows: Sequence[Row]) -> Row:
    if len(rows) == 1:
        return rows[0]
    listed = outside_top_results(rows)
    if listed is None:
        raise candidates_error(ref, rows)
    return listed


def refuse_twins(key: str, rows: Sequence[Row]) -> None:
    twins = [row for row in rows if is_key(key) and shared_key(row.summary) == key]
    if twins:
        raise candidates_error(key, twins)


def candidates_error(ref: str, rows: Sequence[Row]) -> AmbiguousTargetError:
    titles = [row.summary.title[:60] for row in rows[:MAX_CANDIDATES]]
    return AmbiguousTargetError(f"{ref!r} matches several conversations", titles)


class RowFinder:
    def __init__(
        self,
        gateway: OutlookGateway,
        waiter: Waiter,
        today: Callable[[], date],
        registry: RefRegistry,
        front: FrontHook | None = None,
        notices: Notices | None = None,
    ) -> None:
        self._notices = notices if notices is not None else Notices()
        self._gateway = gateway
        self._waiter = waiter
        self._today = today
        self._registry = registry
        self._elsewhere: set[tuple[str, str]] = set()
        self._front = front or FrontHook()

    def rows(
        self,
        locator: Locator,
        enough: Enough | None = None,
        pages: int = 0,
        deadline: Deadline | None = None,
    ) -> list[Row]:
        view = self._show(locator)
        nodes = self._load(enough, pages, deadline)
        return self._remember(parse_rows(nodes, self._today()), locator, view)

    def peek(self, enough: Enough | None = None) -> list[Row]:
        return parse_rows(self._read(enough), self._today())

    def glance(self, locator: Locator, enough: Enough | None = None) -> list[Row]:
        self._show(locator)
        return self.peek(enough)

    def register(self, row: Row, locator: Locator) -> None:
        self._registry.remember([row], locator)

    def shown_tab(self, locator: Locator) -> FocusedTab | None:
        return self._show(locator)

    def forget_folder(self, *names: str) -> int:
        return self._registry.forget_folder(*names)

    def open_folder(self, name: str) -> None:
        open_folder(self._gateway, self._waiter, name)

    def current_locator(self) -> Locator:
        search = self._gateway.search_state()
        if search is not None:
            return SearchLocator(search.query, search.scope)
        folder = mail_title(self._gateway).folder or DEFAULT_FOLDER
        return FolderLocator(folder, self._gateway.focused_tab())

    def locator_for(self, key: str, fallback_folder: str | None) -> Locator:
        return self.places_for(key, fallback_folder)[0]

    def is_filed_in(self, key: str, folder: str | None, wanted: str) -> bool:
        known = self._registry.known(key)
        listed = known.summary.folder if known is not None else ""
        return same_place(folder or listed or self._shown_folder(), wanted)

    def _shown_folder(self) -> str:
        return mail_title(self._gateway).folder

    def places_for(self, key: str, folder: str | None) -> tuple[Locator, ...]:
        known = self._registry.locate(key)
        if not folder:
            return (known if known is not None else self.current_locator(),)
        if known is None:
            return (FolderLocator(folder),)
        if isinstance(known, FolderLocator) and same_place(known.folder, folder):
            return (known,)
        if (key, normalize(folder)) in self._elsewhere:
            return (known,)
        return (FolderLocator(folder), known)

    def locate(self, key: str, places: Sequence[Locator]) -> tuple[Locator, Row]:
        for place in places[:-1]:
            try:
                return place, self.refresh(key, place)
            except TargetNotFoundError:
                if isinstance(place, FolderLocator):
                    self._elsewhere.add((key, normalize(place.folder)))
        return places[-1], self.refresh(key, places[-1])

    def resolve_for_read(self, ref: str, rows: list[Row]) -> Row:
        by_key = [row for row in rows if row.summary.key == ref]
        if by_key:
            return single_by_key(ref, by_key)
        refuse_twins(ref, rows)
        if ref.isdigit():
            by_index = [row for row in rows if row.summary.index == int(ref)]
            if by_index:
                return by_index[0]
        wanted = normalize(ref)
        by_text = [row for row in rows if wanted and wanted in normalize(row.summary.title)]
        if len(by_text) == 1:
            return by_text[0]
        if by_text:
            raise candidates_error(ref, by_text)
        raise TargetNotFoundError(f"no conversation matches {ref!r}; list conversations again")

    def resolve_for_write(self, key: str, rows: list[Row]) -> Row:
        if not is_key(key):
            raise TargetError(KEYS_ONLY)
        matches = [row for row in rows if row.summary.key == key]
        if not matches:
            refuse_twins(key, rows)
            raise TargetNotFoundError(KEY_GONE)
        return single_by_key(key, matches)

    def refresh(self, key: str, locator: Locator) -> Row:
        if not is_key(key):
            raise TargetError(KEYS_ONLY)
        known = self._registry.known(key)
        folder = locator.folder if isinstance(locator, FolderLocator) else ""
        wanted = (known.twin_in(folder) if known is not None else None) or key
        day = known.summary.date if known is not None else None
        view = self._show(locator)

        def enough(rows: Sequence[Row]) -> bool:
            return past_twins(wanted, rows) or older_than(rows, day)

        nodes = self._load(enough, REFRESH_PAGES, None, wanted)
        rows = self._remember(parse_rows(nodes, self._today()), locator, view)
        return self.resolve_for_write(wanted, rows)

    def _show(self, locator: Locator) -> FocusedTab | None:
        if isinstance(locator, SearchLocator):
            self._show_search(locator)
            return None
        self._leave_search_and_calendar()
        if locator.folder:
            self.open_folder(locator.folder)
        tab = self._gateway.focused_tab()
        if locator.view is not None and tab is not None and tab != locator.view:
            self._switch_tab(locator.view)
            return locator.view
        return tab

    def _switch_tab(self, tab: FocusedTab) -> None:
        before = list_head(self._gateway)
        self._front.bring_front()
        self._gateway.switch_tab(tab)
        changed = self._waiter.until(lambda: list_head(self._gateway) != before, TAB_SECONDS)
        if before and not changed:
            raise UiTimeoutError(
                f"Outlook marked the {tab.value} tab but kept showing the other tab's mail, so "
                "nothing was read from it"
            )

    def _show_search(self, locator: SearchLocator) -> None:
        wanted = SearchState(locator.query, locator.scope)
        if self._gateway.search_state() == wanted:
            return
        if self._gateway.search_state() is not None:
            self._gateway.cancel_search()
        before = list_head(self._gateway)
        self._gateway.run_search(locator.query, locator.scope)
        if before and not self._waiter.until(
            lambda: list_head(self._gateway) != before, SEARCH_SECONDS
        ):
            self._notices.add((SEARCH_UNSURE,))
        self._waiter.settle(
            self._gateway.message_count, minimum=1, stable_rounds=SEARCH_SETTLE_ROUNDS
        )

    def _leave_search_and_calendar(self) -> None:
        mode = self._gateway.mode()
        if mode is OutlookMode.SEARCH:
            self._gateway.cancel_search()
        elif mode is not OutlookMode.MAIL:
            self._gateway.show_module(OutlookModule.MAIL)

    def _load(
        self,
        enough: Enough | None,
        pages: int,
        deadline: Deadline | None,
        key: str | None = None,
    ) -> list[Node]:
        nodes = self._read(enough)
        for _ in range(max(pages, 0)):
            found = self._satisfied(nodes, enough) or (key and self._has_key(nodes, key))
            if found or not self._load_more(deadline):
                break
            nodes = self._read(enough)
        return nodes

    def _read(self, enough: Enough | None) -> list[Node]:
        if enough is None:
            return self._gateway.message_rows()
        return self._gateway.message_rows(lambda nodes: self._satisfied(nodes, enough))

    def _satisfied(self, nodes: list[Node], enough: Enough | None) -> bool:
        return enough is not None and enough(parse_rows(nodes, self._today()))

    def _load_more(self, deadline: Deadline | None) -> bool:
        more = None if expired(deadline) else self._gateway.load_more_row()
        if more is None:
            return False
        count = self._gateway.message_count()
        self._gateway.press(more)
        grown = self._waiter.until(
            lambda: self._gateway.message_count() > count, remaining(deadline)
        )
        return grown is True or self._gateway.load_more_row() is None

    def _has_key(self, nodes: list[Node], key: str) -> bool:
        return any(row.summary.key == key for row in parse_rows(nodes, self._today()))

    def _remember(self, rows: list[Row], locator: Locator, view: FocusedTab | None) -> list[Row]:
        labelled = [label_row(row, locator, view) for row in rows]
        self._registry.remember(labelled, locator)
        return labelled


def label_row(row: Row, locator: Locator, view: FocusedTab | None) -> Row:
    if isinstance(locator, SearchLocator):
        return row
    summary = replace(
        row.summary,
        folder=row.summary.folder or locator.folder,
        view=view.value if view is not None else row.summary.view,
    )
    return Row(summary=summary, node=row.node)
