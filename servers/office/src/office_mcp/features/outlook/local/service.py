from __future__ import annotations

from collections import OrderedDict
from collections.abc import Callable, Sequence
from dataclasses import dataclass
from datetime import date, timedelta, tzinfo
from itertools import groupby

from office_mcp.features.outlook.listing import has_twins, same_place
from office_mcp.features.outlook.local.layout import FolderType, MailTables, StoredFolder
from office_mcp.features.outlook.local.letters import Letters
from office_mcp.features.outlook.local.mailbox import (
    BuiltMessages,
    Describe,
    Mailbox,
    MailList,
    MailRow,
    message_key,
    open_mailbox,
)
from office_mcp.features.outlook.local.search import MailSearch, Match, question, shown
from office_mcp.features.outlook.local.texts import BodyTexts
from office_mcp.features.outlook.local.words import uses_operators
from office_mcp.features.outlook.mail.filters import SearchFilters
from office_mcp.features.outlook.mail.search import FOLDER_AREAS, SearchArea, SearchResult
from office_mcp.features.outlook.models import Email, Row, Summary
from office_mcp.features.outlook.rows import (
    FolderLocator,
    Locator,
    RefRegistry,
    SearchLocator,
    SearchScope,
    is_key,
)
from office_mcp.features.outlook.service import (
    Listing,
    ListRequest,
    MailView,
    PanePage,
    is_wanted,
    merge_newest_first,
)
from office_mcp.features.outlook.window import FocusedTab
from office_mcp.shared.changes import Settling
from office_mcp.shared.local_store import LocalStore, Warnings
from office_mcp.shared.node import Node

HANDED_OUT = 2000
ROWS_IN_REACH = 40
LOAD_OLDER = "pass load_more to have Outlook load older mail"
NO_NODE = Node(role="")
NOT_SEARCHED = frozenset({FolderType.DRAFTS})

ShownTab = Callable[[], FocusedTab | None]


@dataclass(frozen=True)
class SearchRequest:
    query: str
    area: SearchArea
    folder: str | None
    limit: int
    offset: int
    filters: SearchFilters


class HandedOut:
    def __init__(self, capacity: int = HANDED_OUT) -> None:
        self._capacity = capacity
        self._places: OrderedDict[str, FolderLocator] = OrderedDict()

    def note(self, key: str, place: FolderLocator) -> None:
        self._places[key] = place
        self._places.move_to_end(key)
        if len(self._places) > self._capacity:
            self._places.popitem(last=False)

    def place(self, key: str) -> FolderLocator | None:
        return self._places.get(key)


class LocalMail:
    def __init__(
        self,
        store: LocalStore,
        tables: MailTables,
        letters: Letters,
        texts: BodyTexts,
        registry: RefRegistry,
        shown_tab: ShownTab,
        settling: Settling,
        today: Callable[[], date],
        zone: tzinfo,
        invitation: Describe | None = None,
    ) -> None:
        self._store = store
        self._tables = tables
        self._letters = letters
        self._texts = texts
        self._registry = registry
        self._shown_tab = shown_tab
        self._settling = settling
        self._today = today
        self._zone = zone
        self._invitation = invitation
        self._handed_out = HandedOut()
        self._built: tuple[date, BuiltMessages] | None = None
        self._opened: tuple[int, date, Mailbox] | None = None

    def prepare(self, revision: int) -> None:
        mailbox = self._mailbox(revision)
        if mailbox is not None:
            mailbox.prepare()
        self._letters.index(revision)

    def listing(self, request: ListRequest) -> tuple[Listing, Warnings] | None:
        if request.only is not None or not request.folder or request.load_more:
            return None
        answer = self._store.answer(lambda revision: self._list(revision, request), self._settling)
        if answer is None:
            return None
        (listing, notes), warnings = answer
        return listing, (*warnings, *notes)

    def read(self, ref: str, folder: str | None, page: PanePage) -> tuple[Email, Warnings] | None:
        if not is_key(ref):
            return None
        return self._store.answer(
            lambda revision: self._read(revision, ref, folder, page), self._settling
        )

    def search(
        self,
        request: SearchRequest,
    ) -> tuple[SearchResult, Warnings] | None:
        query, area, folder = request.query, request.area, request.folder
        if uses_operators(query) or not self._texts.complete:
            return None
        if area in FOLDER_AREAS and not folder:
            return None
        asked = question(query, request.filters)
        if query.strip() and not asked.words:
            return None
        request.filters.typed(query)

        def work(revision: int) -> SearchResult | None:
            mailbox = self._mailbox(revision)
            folders = searched(mailbox, area, folder) if mailbox is not None else frozenset()
            if mailbox is None or not folders:
                return None
            self._letters.index(revision)
            self._texts.catch_up()
            search = MailSearch(
                mailbox, self._letters.people, self._letters.files, self._texts.of, self._zone
            )
            found = search.results(self._tables.details.records(), folders, asked)
            if not found:
                return None
            end = request.offset + request.limit
            keys = keys_apart(found)
            matches = list(zip(found, keys, strict=True))[request.offset : end]
            page = tuple(
                shown(match, at, key, mailbox.own_key(match.message))
                for at, (match, key) in enumerate(matches, request.offset + 1)
            )
            self._remember([match.row for match, key in matches if key == match.row.summary.key])
            applied = request.filters.applied_here()
            return SearchResult(
                query, area, page, request.offset, len(found) > end, applied, search.without_text
            )

        return self._store.answer(work, self._settling)

    def _list(self, revision: int, request: ListRequest) -> tuple[Listing, Warnings] | None:
        mailbox = self._mailbox(revision)
        folder = mailbox.tree.named(request.folder or "") if mailbox is not None else None
        if mailbox is None or folder is None or folder.type == FolderType.DRAFTS:
            return None
        tab = self._shown_tab() if request.view is MailView.CURRENT else None
        places = asked_places(mailbox, folder, request.view, tab)
        if not places:
            return None
        groups = [self._kept(mailbox, place, request) for place in places]
        found = groups[0] if len(groups) == 1 else merge_newest_first(*groups)
        end = request.end
        page = found[request.offset : end]
        shown_rows = {
            (row.place.view, row.summary.key): row
            for place in places
            for row in mailbox.rows(place)
        }
        self._remember([shown_rows[item.view, item.key] for item in page])
        listing = Listing(tuple(page), request.offset, end is not None and len(found) > end)
        oldest = min((row.summary.date or "" for row in shown_rows.values()), default="")
        return listing, coverage_note(oldest, request.days, self._today())

    def _kept(self, mailbox: Mailbox, place: MailList, request: ListRequest) -> list[Summary]:
        today = self._today()
        return [
            row.summary for row in mailbox.rows(place) if is_wanted(row.summary, request, today)
        ]

    def _read(self, revision: int, ref: str, folder: str | None, page: PanePage) -> Email | None:
        mailbox = self._mailbox(revision)
        row = self._find(mailbox, ref, folder) if mailbox is not None else None
        if mailbox is None or row is None or row.place.folder.type == FolderType.DRAFTS:
            return None
        self._letters.index(revision)
        return self._letters.email(mailbox, row, page, self._today())

    def _find(self, mailbox: Mailbox, ref: str, folder: str | None) -> MailRow | None:
        for places in self._likely_places(mailbox, ref, folder):
            found = mailbox.find(ref, places)
            if found:
                return only_message(found)
        found = mailbox.find_message(ref)
        here = [row for row in found if folder and same_place(row.summary.folder, folder)]
        return only_message(here or found)

    def _likely_places(
        self, mailbox: Mailbox, ref: str, folder: str | None
    ) -> list[Sequence[MailList]]:
        likely: list[Sequence[MailList]] = []
        asked = mailbox.tree.named(folder) if folder else None
        if asked is not None:
            likely.append(mailbox.places(asked))
        known = self._handed_out.place(ref) or self._registry.locate(ref)
        if isinstance(known, FolderLocator):
            listed = mailbox.tree.named(known.folder)
            likely.append(
                [
                    place
                    for place in (mailbox.places(listed) if listed is not None else ())
                    if known.view is None or place.tab in (None, known.view)
                ]
            )
        return [*likely, mailbox.all_places]

    def _mailbox(self, revision: int) -> Mailbox | None:
        today = self._today()
        if self._opened is not None and self._opened[:2] == (revision, today):
            return self._opened[2]
        if self._built is None or self._built[0] != today:
            self._built = (today, {})
        built = self._built[1]
        mailbox = open_mailbox(self._tables, today, self._zone, self._invitation, built)
        self._opened = (revision, today, mailbox) if mailbox is not None else None
        return mailbox

    def _remember(self, rows: Sequence[MailRow]) -> None:
        for place, group in groupby(rows, key=place_in_outlook):
            found = list(group)
            self._registry.remember([Row(row.summary, NO_NODE) for row in found], place)
            for row in found:
                self._handed_out.note(row.summary.key, folder_place(row))


def keys_apart(found: Sequence[Match]) -> list[str]:
    owners: dict[str, int] = {}
    keys: list[str] = []
    for match in found:
        row = match.row
        owner = owners.setdefault(row.summary.key, row.header.message)
        keys.append(row.summary.key if owner == row.header.message else message_key(row))
    return keys


def coverage_note(oldest: str, days: int | None, today: date) -> Warnings:
    if days is None or not oldest or oldest <= (today - timedelta(days=days)).isoformat():
        return ()
    return (f"Outlook keeps this list on this Mac only since {oldest}; {LOAD_OLDER}",)


def folder_place(row: MailRow) -> FolderLocator:
    return FolderLocator(row.summary.folder, row.place.tab)


def place_in_outlook(row: MailRow) -> Locator:
    summary = row.summary
    if summary.index <= ROWS_IN_REACH or summary.date is None or has_twins(summary):
        return folder_place(row)
    day = date.fromisoformat(summary.date)
    asked = SearchFilters(subject=row.header.subject, since=day, until=day)
    return SearchLocator(asked.typed(""), SearchScope.MAILBOX)


def only_message(rows: Sequence[MailRow]) -> MailRow | None:
    messages = {row.header.message for row in rows}
    return rows[0] if len(messages) == 1 else None


def asked_places(
    mailbox: Mailbox, folder: StoredFolder, view: MailView, shown: FocusedTab | None
) -> list[MailList]:
    if view is MailView.BOTH:
        return mailbox.places(folder)
    tab = (shown or FocusedTab.FOCUSED) if view is MailView.CURRENT else FocusedTab(view.value)
    place = mailbox.place(folder, tab)
    return [place] if place is not None else []


def searched(mailbox: Mailbox, area: SearchArea, folder: str | None) -> frozenset[int]:
    if area not in FOLDER_AREAS:
        return frozenset(item.key for item in mailbox.tree.own if item.type not in NOT_SEARCHED)
    asked = mailbox.tree.named(folder or "")
    if asked is None or asked.type in NOT_SEARCHED:
        return frozenset()
    if area is SearchArea.SUBFOLDERS:
        return frozenset(
            item.key for item in mailbox.tree.below(asked) if item.type not in NOT_SEARCHED
        )
    return frozenset({asked.key})
