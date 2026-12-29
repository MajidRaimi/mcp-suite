from __future__ import annotations

import re
from collections.abc import Callable, Iterator, Sequence
from contextlib import contextmanager
from dataclasses import dataclass, replace
from datetime import date, datetime, timedelta
from enum import StrEnum
from typing import Any, Protocol

from office_mcp.features.outlook.conversation import THREAD_BUSY, LatestMessage
from office_mcp.features.outlook.gateway import OutlookGateway
from office_mcp.features.outlook.health import OutlookHealth, read_health, unknown_health_record
from office_mcp.features.outlook.listing import (
    expanded_header_of,
    listed_member,
    parse_folders,
    parse_summary,
    same_place,
    shared_key,
)
from office_mcp.features.outlook.matching import (
    PaneIdentity,
    has_preview,
    names_a_clock,
    pane_identity,
    preview_fits,
    same_conversation,
    sent_fits,
    subject_fits,
)
from office_mcp.features.outlook.models import Email, Folder, MessageFacts, Row, Summary
from office_mcp.features.outlook.notices import Notices
from office_mcp.features.outlook.reading import DEFAULT_MAX_BODY, DEFAULT_MAX_MESSAGES, parse_email
from office_mcp.features.outlook.rows import (
    MAX_LOAD_MORE,
    Enough,
    FolderLocator,
    Locator,
    RowFinder,
    is_key,
    older_than,
    past_twins,
)
from office_mcp.features.outlook.sorting import FILTER_STUCK, ListFilter, ListFilters
from office_mcp.features.outlook.thread import top_text
from office_mcp.features.outlook.window import FocusedTab
from office_mcp.shared.errors import (
    ComposeBusyError,
    ElementNotFoundError,
    OfficeError,
    TargetError,
    TargetNotFoundError,
    UiTimeoutError,
    error_text,
)
from office_mcp.shared.menus import MenuBar
from office_mcp.shared.node import Node
from office_mcp.shared.runner import Deadline
from office_mcp.shared.scope import ScopeFactory, ScopeOptions, UiScope
from office_mcp.shared.text import normalize
from office_mcp.shared.waiting import Waiter

DRAFTS = "Drafts"
MARK_AS_UNREAD = ("Message", "Mark as Unread")
TOOLBAR_MARK_UNREAD = "Mark Unread"
HEADER_SECONDS = 10.0
BODY_SECONDS = 10.0
PREVIEW_SECONDS = 3.0
SAME_HEADER_SECONDS = 1.5
OPEN_ATTEMPTS = 2
UNREAD_WAIT_SECONDS = 3.0
UNREAD_ATTEMPTS = 2
READ_SETTLE_SECONDS = 1.5
COLLAPSE_SECONDS = 2.0
COLLAPSE_ATTEMPTS = 2
SELECT_SECONDS = 2.0
FAVORITES = "favorites"
BODY_MISSING = (
    "Outlook had not loaded the text of this message, so the body is empty here; read it again"
)
NEWEST_SHOWN = (
    "this is the newest message of the conversation; the one that the list shows could not be told "
    "apart, look for it in messages"
)
CLOCK = re.compile(r"^(?P<hour>\d{1,2}):(?P<minute>\d{2})(?:\s*(?P<half>[AP]M))?$", re.IGNORECASE)
HALF_DAY_MINUTES = 12 * 60
LEAVE_CONVERSATION = "leave the conversation"
REMOVE_FILTER = "remove the filter from the message list"
FILTER_ROUNDS = 2
ONE_TAB_ONLY = "this filter works on one tab at a time; pass view focused or other"


class MailView(StrEnum):
    CURRENT = "current"
    FOCUSED = "focused"
    OTHER = "other"
    BOTH = "both"


@dataclass(frozen=True)
class ListRequest:
    folder: str | None = None
    unread_only: bool = False
    days: int | None = None
    limit: int = 0
    offset: int = 0
    load_more: int = 0
    view: MailView = MailView.CURRENT
    keep: Callable[[Summary], bool] | None = None
    only: ListFilter | None = None

    @property
    def end(self) -> int | None:
        return self.offset + self.limit if self.limit > 0 else None

    @property
    def pages(self) -> int:
        reaches_back = self.days is not None or self.offset > 0
        return MAX_LOAD_MORE if reaches_back else self.load_more


@dataclass(frozen=True)
class Listing:
    summaries: tuple[Summary, ...]
    offset: int = 0
    more: bool = False


class UnreadMarker(Protocol):
    def mark_unread(self) -> None: ...


class MenuUnreadMarker:
    def __init__(self, menus: MenuBar) -> None:
        self._menus = menus

    def mark_unread(self) -> None:
        self._menus.press(MARK_AS_UNREAD)


class ToolbarUnreadMarker:
    def __init__(self, gateway: OutlookGateway) -> None:
        self._gateway = gateway

    def mark_unread(self) -> None:
        button = self._gateway.toolbar_button(TOOLBAR_MARK_UNREAD)
        if button is None:
            raise ElementNotFoundError("the Outlook Mark Unread button was not found")
        self._gateway.press_button(button)


@dataclass(frozen=True)
class OpenedEmail:
    row: Row
    locator: Locator
    email: Email
    pane: Node


Observe = Callable[[UiScope, OpenedEmail], MessageFacts]


@dataclass(frozen=True)
class Shown:
    summary: Summary
    conversation: Row | None = None
    newer: int = 0

    @property
    def strict(self) -> bool:
        return self.conversation is not None

    @property
    def is_message(self) -> bool:
        return self.conversation is not None and self.summary is not self.conversation.summary


@dataclass(frozen=True)
class PanePage:
    max_body: int = DEFAULT_MAX_BODY
    max_messages: int = DEFAULT_MAX_MESSAGES
    body_offset: int = 0
    message: int | None = None

    def parse(self, pane: Node) -> Email | None:
        return parse_email(pane, self.max_body, self.max_messages, self.body_offset, self.message)


class OpenConversation:
    def __init__(
        self,
        service: OutlookService,
        ui: UiScope,
        row: Row,
        locator: Locator,
        restore_unread: bool,
    ) -> None:
        self._service = service
        self._ui = ui
        self.row = row
        self.locator = locator
        self._restore_unread = restore_unread
        self._visited: tuple[Summary, ...] = ()
        self._loaded: tuple[Email, Node] | None = None
        self._closed = False

    def visit(self, shown: Shown, keep_unread: bool) -> None:
        if shown.strict:
            self._restore_unread = False
            new = shown.is_message and shown.summary not in self._visited
            if keep_unread and shown.summary.unread and new:
                self._visited = (*self._visited, shown.summary)

    def load(self, email: Email, pane: Node) -> None:
        self._loaded = (email, pane)

    @property
    def opened(self) -> OpenedEmail:
        if self._loaded is None:
            raise UiTimeoutError(
                f"Outlook did not show the conversation {self.row.summary.title!r}"
            )
        email, pane = self._loaded
        return OpenedEmail(self.row, self.locator, email, pane)

    def close(self) -> tuple[str, ...]:
        if self._closed:
            return ()
        self._closed = True
        notes = self._service.leave_members(self._ui, self.row, self._visited)
        return (
            *notes,
            *self._service.leave(self._ui, self.row, self.locator, self._restore_unread),
        )

    def close_quietly(self) -> None:
        self._service.notice(self.close())


class OutlookService:
    def __init__(
        self,
        gateway: OutlookGateway,
        rows: RowFinder,
        scopes: ScopeFactory,
        waiter: Waiter,
        today: Callable[[], date],
        now: Callable[[], datetime],
        unread: UnreadMarker | None = None,
        notices: Notices | None = None,
        filters: ListFilters | None = None,
    ) -> None:
        self._filters = filters
        self._gateway = gateway
        self._rows = rows
        self._scopes = scopes
        self._waiter = waiter
        self._today = today
        self._now = now
        self._unread = unread if unread is not None else ToolbarUnreadMarker(gateway)
        self._notices = notices if notices is not None else Notices()

    def notice(self, texts: Sequence[str]) -> None:
        self._notices.add(texts)

    def warnings(self) -> tuple[str, ...]:
        return self._notices.take()

    def health(self, launch: bool = True) -> OutlookHealth:
        return read_health(self._gateway.status_labels(launch), self._now())

    def health_record(self) -> dict[str, Any]:
        try:
            return self.health(launch=False).to_record()
        except OfficeError as error:
            return unknown_health_record(str(error))

    @contextmanager
    def scope(self, foreground: bool = False) -> Iterator[UiScope]:
        with self._scopes(ScopeOptions(foreground=foreground)) as ui:
            yield ui

    def folders(self) -> list[Folder]:
        with self.scope():
            return listed_folders(self._gateway.folder_rows())

    def conversations(
        self,
        folder: str | None,
        unread_only: bool,
        days: int | None,
        limit: int,
        load_more: int = 0,
        view: MailView = MailView.CURRENT,
        deadline: Deadline | None = None,
    ) -> list[Summary]:
        request = ListRequest(folder, unread_only, days, limit, 0, load_more, view)
        found = self.listing(request, deadline)
        if days is not None and request.end is None and found.more:
            self.notice((days_not_covered(folder, days),))
        return list(found.summaries)

    def listing(self, request: ListRequest, deadline: Deadline | None = None) -> Listing:
        with self.scope() as ui:
            if request.only is not None:
                self._filter(ui, request, request.only)
            found = self.list_view(request, deadline)
        kept = [summary for summary in found.summaries if self._wanted(summary, request)]
        end = request.end
        page = kept[request.offset : end]
        more = found.more or (end is not None and len(kept) > end)
        return Listing(tuple(page), request.offset, more)

    def _filter(self, ui: UiScope, request: ListRequest, only: ListFilter) -> None:
        if self._filters is None:
            raise TargetError("this filter is not available here")
        if request.view is MailView.BOTH:
            raise TargetError(ONE_TAB_ONLY)
        filters = self._filters
        self._rows.shown_tab(viewed(self._folder_locator(request.folder), request.view))
        filters.require_free()
        ui.ensure_front()
        path = filters.path_of(only)
        ui.cleanup.push(REMOVE_FILTER, lambda: self._remove_filter(filters, path))
        filters.turn_on(path)
        self._waiter.settle(self._gateway.message_count, stable_rounds=FILTER_ROUNDS)

    def _remove_filter(self, filters: ListFilters, path: tuple[str, ...]) -> None:
        if not filters.turn_off(path):
            self.notice((FILTER_STUCK,))

    def _foreign_order(self, request: ListRequest) -> tuple[str, ...]:
        if self._filters is None or request.only is not None:
            return ()
        return self._filters.foreign_order()

    def list_view(self, request: ListRequest, deadline: Deadline | None) -> Listing:
        base = viewed(self._folder_locator(request.folder), request.view)
        shown = self._rows.shown_tab(base)
        self.notice(self._foreign_order(request))
        if request.view in (MailView.FOCUSED, MailView.OTHER):
            return self.list_rows(base, request, deadline)
        if shown is None:
            return self.list_rows(base, request, deadline)
        first = self.list_rows(pinned_to(base, shown), request, deadline)
        if request.view is MailView.CURRENT:
            return first
        second = self.list_rows(with_tab(base, other_tab(shown)), request, deadline)
        merged = merge_newest_first(first.summaries, second.summaries)
        return Listing(tuple(merged), more=first.more or second.more)

    def list_rows(
        self, locator: Locator, request: ListRequest, deadline: Deadline | None = None
    ) -> Listing:
        rows = self._rows.rows(locator, self._enough(request), request.pages, deadline)
        covered = request.days is not None and covers(rows, request.days, self._today())
        unloaded = not covered and self._gateway.load_more_row() is not None
        return Listing(tuple(row.summary for row in rows), more=unloaded)

    def _enough(self, request: ListRequest) -> Enough | None:
        end = request.end
        days = request.days
        if end is None and days is None:
            return None

        def enough(rows: Sequence[Row]) -> bool:
            if days is not None and covers(rows, days, self._today()):
                return True
            kept = sum(1 for row in rows if self._wanted(row.summary, request))
            return end is not None and kept > end

        return enough

    def _wanted(self, summary: Summary, request: ListRequest) -> bool:
        return is_wanted(summary, request, self._today())

    def read(
        self,
        ref: str,
        folder: str | None,
        keep_unread: bool = True,
        max_body: int = DEFAULT_MAX_BODY,
        max_messages: int = DEFAULT_MAX_MESSAGES,
        body_offset: int = 0,
        message: int | None = None,
        observe: Observe | None = None,
    ) -> Email:
        page = PanePage(max_body, max_messages, body_offset, message)
        with self.scope() as ui:
            conversation = self.open(ui, ref, folder, keep_unread, page)
            require_message(conversation.opened.email)
            facts = observe(ui, conversation.opened) if observe is not None else MessageFacts()
            notes = conversation.close()
        opened = conversation.opened
        return replace(
            opened.email,
            summary=opened.row.summary,
            notes=opened.email.notes + notes,
            facts=facts,
        )

    def latest_message(self, key: str, folder: str | None) -> LatestMessage:
        with self.scope() as ui:
            conversation = self.open(
                ui, key, folder, True, PanePage(max_messages=1), keys_only=True, newest=True
            )
            conversation.close_quietly()
        return latest_from(conversation.opened)

    def open(
        self,
        ui: UiScope,
        ref: str,
        folder: str | None,
        keep_unread: bool,
        page: PanePage,
        keys_only: bool = False,
        newest: bool = False,
    ) -> OpenConversation:
        locator, row = self._locate(ref, folder, keys_only)
        restore = keep_unread and row.summary.unread
        conversation = OpenConversation(self, ui, row, locator, restore)
        before = self._shown_before(row.summary)
        ui.cleanup.push(LEAVE_CONVERSATION, conversation.close_quietly)
        shown = self._select(row, locator)
        conversation.visit(shown, keep_unread)
        shown = self._select_member(shown, newest)
        conversation.visit(shown, keep_unread)
        email, pane = self._load_email(shown, page, before)
        notes = () if newest else newer_notes(shown)
        conversation.load(replace(email, notes=(*email.notes, *notes)), pane)
        return conversation

    def _shown_before(self, summary: Summary) -> PaneIdentity | None:
        if self._selection_is(summary):
            return None
        pane = self._gateway.reading_pane()
        return pane_identity(parse_email(pane)) if pane is not None else None

    def _select(self, row: Row, locator: Locator) -> Shown:
        node = row.node
        for _ in range(OPEN_ATTEMPTS):
            self._gateway.select(node)
            shown = self._waiter.until(lambda: self._shown_for(row.summary), SELECT_SECONDS)
            if shown is not None:
                return shown
            node = self._rows.refresh(row.summary.key, locator).node
        raise UiTimeoutError(
            f"Outlook did not select {row.summary.title[:60]!r}, so it was not read"
        )

    def _select_member(self, shown: Shown, newest: bool) -> Shown:
        conversation = shown.conversation
        if conversation is None:
            return shown
        if newest and same_place(conversation.members[0].summary.folder, DRAFTS):
            raise ComposeBusyError(THREAD_BUSY)
        listed = None if newest else listed_member(conversation)
        member = listed or conversation.members[0]
        wanted = Shown(member.summary, conversation, conversation.members.index(member))
        if member.node.selected:
            return wanted
        self._gateway.select(member.node)
        self._waiter.require(
            lambda: self._only_selected(member.summary),
            lambda: UiTimeoutError(
                f"Outlook did not select the message of {member.summary.title[:60]!r} that was "
                "asked for, so it was not read"
            ),
            SELECT_SECONDS,
        )
        return wanted

    def _only_selected(self, summary: Summary) -> bool:
        selected = self._selected()
        return len(selected) == 1 and shared_key(selected[0]) == shared_key(summary)

    def _selected(self) -> list[Summary]:
        return [
            found
            for node in self._gateway.selected_rows()
            if (found := parse_summary(node.description, 0, "", self._today())) is not None
        ]

    def _selection_is(self, summary: Summary) -> bool:
        selected = self._selected()
        return len(selected) == 1 and same_conversation(selected[0], summary)

    def _shown_for(self, summary: Summary) -> Shown | None:
        if len(self._selected()) != 1:
            return None
        conversation = self._conversation(summary)
        if conversation is None:
            return Shown(summary) if self._selection_is(summary) else None
        opened = next((row for row in conversation.members if row.node.selected), None)
        if opened is not None:
            return Shown(opened.summary, conversation)
        return Shown(conversation.summary, conversation) if conversation.node.selected else None

    def _conversation(self, summary: Summary) -> Row | None:
        def shown(rows: Sequence[Row]) -> list[Row]:
            return [row for row in rows if row.members and same_header(row.summary, summary)]

        opened = shown(self._rows.peek(lambda rows: older_than(rows, summary.date)))
        return opened[0] if len(opened) == 1 else None

    def leave_members(self, ui: UiScope, row: Row, visited: Sequence[Summary]) -> tuple[str, ...]:
        notes: list[str] = []
        for summary in visited:
            title = summary.title[:60]
            try:
                kept = self._keep_member_unread(ui, row.summary, summary)
            except OfficeError as error:
                notes.append(f"could not mark {title!r} unread again: {error_text(error)}")
                continue
            if not kept:
                notes.append(f"could not mark {title!r} unread again; it is now read")
        return tuple(notes)

    def _keep_member_unread(self, ui: UiScope, listed: Summary, summary: Summary) -> bool:
        def member() -> Row | None:
            conversation = self._conversation(listed)
            members = conversation.members if conversation is not None else ()
            wanted = shared_key(summary)
            return next((row for row in members if shared_key(row.summary) == wanted), None)

        for _ in range(UNREAD_ATTEMPTS):
            found = member()
            if found is None:
                return False
            ui.ensure_front()
            self._gateway.select(found.node)
            if not self._waiter.until(lambda: self._only_selected(summary), SELECT_SECONDS):
                continue
            if self._selected_is_read():
                self._unread.mark_unread()
                self._waiter.until(lambda: not self._selected_is_read(), UNREAD_WAIT_SECONDS)
            self._gateway.deselect(found.node)
            if not self._waiter.until(lambda: member_is_read(member()), READ_SETTLE_SECONDS):
                return True
        return False

    def _selected_is_read(self) -> bool:
        return not any(summary.unread for summary in self._selected())

    def leave(
        self, ui: UiScope, row: Row, locator: Locator, restore_unread: bool
    ) -> tuple[str, ...]:
        notes = self._collapse(row.summary)
        if not restore_unread:
            self._gateway.deselect(row.node)
            return notes
        return (*notes, *self._restore_unread(ui, row.summary, locator))

    def _collapse(self, summary: Summary) -> tuple[str, ...]:
        if not self._gateway.frontmost() or not self._shows_expanded(summary):
            return ()
        title = summary.title[:60]
        try:
            for _ in range(COLLAPSE_ATTEMPTS):
                self._hold_conversation(summary)
                self._gateway.collapse_selected()
                if self._waiter.until(lambda: not self._shows_expanded(summary), COLLAPSE_SECONDS):
                    return ()
        except OfficeError as error:
            return (f"could not collapse {title!r} again: {error_text(error)}",)
        return (f"{title!r} was left expanded in the message list",)

    def _hold_conversation(self, summary: Summary) -> None:
        conversation = self._conversation(summary)
        if conversation is None or self._gateway.selected_rows():
            return
        read = next((row for row in conversation.members if not row.summary.unread), None)
        if read is None:
            return
        self._gateway.select(read.node)
        self._waiter.until(lambda: self._only_selected(read.summary), SELECT_SECONDS)

    def _shows_expanded(self, summary: Summary) -> bool:
        def shown(rows: Sequence[Row]) -> bool:
            return any(expanded_header_of(row.summary, summary) for row in rows)

        def enough(rows: Sequence[Row]) -> bool:
            return shown(rows) or past_twins(summary.key, rows)

        return shown(self._rows.peek(enough))

    def _restore_unread(self, ui: UiScope, summary: Summary, locator: Locator) -> tuple[str, ...]:
        title = summary.title[:60]
        try:
            ui.ensure_front()
            restored = self._keep_unread(summary.key, locator)
        except OfficeError as error:
            return (f"could not mark {title!r} unread again: {error_text(error)}",)
        if not restored:
            return (f"could not mark {title!r} unread again; it is now read",)
        return ()

    def _keep_unread(self, key: str, locator: Locator) -> bool:
        for attempt in range(UNREAD_ATTEMPTS):
            if attempt:
                self._reselect(key, locator)
            marked = self._mark_unread_verified(key, locator)
            self._gateway.deselect(self._rows.refresh(key, locator).node)
            if marked and not self._turns_read(key, locator):
                return True
        return False

    def _reselect(self, key: str, locator: Locator) -> None:
        self._gateway.select(self._rows.refresh(key, locator).node)
        self._waiter.until(lambda: self._rows.refresh(key, locator).node.selected, SELECT_SECONDS)

    def _turns_read(self, key: str, locator: Locator) -> bool:
        return bool(
            self._waiter.until(lambda: not self._is_unread(key, locator), READ_SETTLE_SECONDS)
        )

    def _mark_unread_verified(self, key: str, locator: Locator) -> bool:
        if self._is_unread(key, locator):
            return True
        self._unread.mark_unread()
        return bool(self._waiter.until(lambda: self._is_unread(key, locator), UNREAD_WAIT_SECONDS))

    def _is_unread(self, key: str, locator: Locator) -> bool:
        return self._rows.refresh(key, locator).summary.unread

    def locate(self, ref: str, folder: str | None) -> Row:
        return self._locate(ref, folder, keys_only=False)[1]

    def is_filed_in(self, ref: str, folder: str | None, wanted: str) -> bool:
        return self._rows.is_filed_in(ref, folder, wanted)

    def _locate(self, ref: str, folder: str | None, keys_only: bool) -> tuple[Locator, Row]:
        if keys_only or is_key(ref):
            return self._rows.locate(ref, self._rows.places_for(ref, folder))
        locator = self._folder_locator(folder)
        return locator, self._rows.resolve_for_read(ref, self._rows.rows(locator))

    def _folder_locator(self, folder: str | None) -> Locator:
        return FolderLocator(folder) if folder else self._rows.current_locator()

    def _load_email(
        self, shown: Shown, page: PanePage, before: PaneIdentity | None
    ) -> tuple[Email, Node]:
        summary = shown.summary
        self._waiter.require(
            lambda: self._header_shown(shown, before),
            lambda: UiTimeoutError(
                f"Outlook did not show the conversation {summary.title[:60]!r}, so nothing was "
                "read; list or search again"
            ),
            HEADER_SECONDS,
        )
        self._gateway.show_all_recipients()
        started = self._waiter.clock()

        def ready() -> tuple[Email, Node] | None:
            pane = self._gateway.reading_pane()
            email = page.parse(pane) if pane is not None else None
            if pane is None or email is None or not self._opened(email, shown, before):
                return None
            waited = self._waiter.clock() - started
            if waited < SAME_HEADER_SECONDS and may_be_a_twin(email, summary, before):
                return None
            old_body = before is not None and email.lead == before.lead
            settled = preview_fits(email, summary) or (waited >= PREVIEW_SECONDS and not old_body)
            if email.body_length and settled:
                return email, pane
            if waited >= PREVIEW_SECONDS and not has_preview(summary):
                return email, pane
            if waited < BODY_SECONDS:
                return None
            return replace(email, body="", notes=(*email.notes, BODY_MISSING)), pane

        return self._waiter.require(
            ready,
            lambda: UiTimeoutError(
                f"Outlook stopped showing the conversation {summary.title[:60]!r} while it was "
                "being read, so nothing was returned; read it again"
            ),
            BODY_SECONDS + HEADER_SECONDS,
        )

    def _header_shown(self, shown: Shown, before: PaneIdentity | None) -> bool:
        pane = self._gateway.reading_pane(with_body=False)
        email = parse_email(pane) if pane is not None else None
        return email is not None and self._opened(email, shown, before)

    def _opened(self, email: Email, shown: Shown, before: PaneIdentity | None) -> bool:
        summary = shown.summary
        if not subject_fits(email, summary):
            return False
        pane = pane_identity(email)
        same = before is not None and pane is not None and pane.same_header(before)
        if not shown.strict and not same:
            return True
        return sent_fits(email.sent, summary, self._today())


def is_wanted(summary: Summary, request: ListRequest, today: date) -> bool:
    if request.unread_only and not summary.unread:
        return False
    if request.keep is not None and not request.keep(summary):
        return False
    if request.days is None:
        return True
    since = (today - timedelta(days=request.days)).isoformat()
    return summary.date is not None and summary.date >= since


def same_header(shown: Summary, listed: Summary) -> bool:
    return shown.key == listed.key or expanded_header_of(shown, listed)


def member_is_read(member: Row | None) -> bool:
    return member is not None and not member.summary.unread


def newer_notes(shown: Shown) -> tuple[str, ...]:
    if shown.conversation is None:
        return ()
    if listed_member(shown.conversation) is None:
        return (NEWEST_SHOWN,)
    if not shown.newer:
        return ()
    return (newer_messages_note(shown.newer),)


def newer_messages_note(count: int) -> str:
    return f"newer messages in this conversation: {count}"


def may_be_a_twin(email: Email, summary: Summary, before: PaneIdentity | None) -> bool:
    shown = pane_identity(email)
    if before is None or shown is None or names_a_clock(summary):
        return False
    return shown.same_header(before)


def listed_folders(nodes: list[Node]) -> list[Folder]:
    return [
        folder
        for folder in parse_folders(nodes)
        if not folder.favorite and normalize(folder.path) != FAVORITES
    ]


def viewed(locator: Locator, view: MailView) -> Locator:
    if view in (MailView.FOCUSED, MailView.OTHER):
        return with_tab(locator, FocusedTab(view.value))
    return locator


def with_tab(locator: Locator, tab: FocusedTab) -> Locator:
    return replace(locator, view=tab) if isinstance(locator, FolderLocator) else locator


def pinned_to(locator: Locator, tab: FocusedTab) -> Locator:
    if isinstance(locator, FolderLocator) and locator.view is None:
        return with_tab(locator, tab)
    return locator


def other_tab(tab: FocusedTab) -> FocusedTab:
    return FocusedTab.OTHER if tab is FocusedTab.FOCUSED else FocusedTab.FOCUSED


def merge_newest_first(*groups: Sequence[Summary]) -> list[Summary]:
    seen: set[str] = set()
    merged: list[Summary] = []
    for group in groups:
        merged.extend(summary for summary in group if summary.key not in seen)
        seen.update(summary.key for summary in group)
    return sorted(merged, key=recency, reverse=True)


def recency(summary: Summary) -> tuple[str, int]:
    return (summary.date or "", clock_minutes(summary.time_label))


def clock_minutes(label: str) -> int:
    match = CLOCK.match(label.strip())
    if match is None:
        return -1
    hour, minute = int(match["hour"]), int(match["minute"])
    half = (match["half"] or "").upper()
    if half:
        hour = hour % 12 + (12 if half == "PM" else 0)
    minutes = hour * 60 + minute
    return minutes if minutes < 2 * HALF_DAY_MINUTES else -1


def days_not_covered(folder: str | None, days: int) -> str:
    return (
        f"Outlook did not load all of the last {days} days of {folder or 'this folder'} in time, "
        "so older mail is missing here"
    )


def covers(rows: Sequence[Row], days: int, today: date) -> bool:
    return older_than(rows, (today - timedelta(days=days)).isoformat())


def require_message(email: Email) -> None:
    if email.message is not None and not email.messages:
        raise TargetNotFoundError(
            f"this conversation shows no message number {email.message}; read it without "
            "message to see how many there are"
        )


def latest_from(opened: OpenedEmail) -> LatestMessage:
    email = opened.email
    return LatestMessage(
        key=opened.row.summary.key,
        subject=email.subject,
        sender=email.sender,
        to=tuple(email.recipients.get("to", [])),
        cc=tuple(email.recipients.get("cc", [])),
        hidden_recipients=sum(email.hidden_recipients.values()),
        body_top=top_text(email.body),
        sent=email.sent,
        folder=opened.row.summary.folder,
        files=len(email.attachments),
    )
