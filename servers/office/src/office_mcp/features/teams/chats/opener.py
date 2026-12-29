from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass

from office_mcp.features.teams.chats.models import ChatRow
from office_mcp.features.teams.chats.service import ChatService
from office_mcp.features.teams.gateway import TeamsGateway
from office_mcp.features.teams.header import (
    ThreadKind,
    chat_header,
    header_name,
    open_thread_id,
    thread_kind,
)
from office_mcp.features.teams.identity import ThreadIdentity, already_fresh
from office_mcp.features.teams.loading import ChildCount, PaneLoading, QuietNeeded
from office_mcp.features.teams.looks import grafted
from office_mcp.features.teams.messages.parse import message_pane, shown_message_ids
from office_mcp.features.teams.patience import Patience
from office_mcp.shared.errors import (
    AmbiguousTargetError,
    ForbiddenActionError,
    TargetError,
    UiTimeoutError,
)
from office_mcp.shared.node import Node
from office_mcp.shared.text import normalize
from office_mcp.shared.waiting import Waiter

WRITE_TARGET_HINT = "use the thread id or the exact chat name from teams_chats"
CHANNEL_REFUSAL = "office-mcp never writes in Teams channels or other teams' threads"
MAX_CANDIDATES = 8
CHAT_TAB_ID = "com.microsoft.chattabs.chat"
NOTHING: frozenset[str] = frozenset()


@dataclass(frozen=True)
class OpenedChat:
    row: ChatRow
    root: Node
    thread_id: str


def refuse_channel(thread_id: str) -> None:
    if thread_kind(thread_id) is ThreadKind.CHANNEL:
        raise ForbiddenActionError(CHANNEL_REFUSAL)


def resolve_for_write(query: str, rows: list[ChatRow]) -> ChatRow:
    wanted = query.strip()
    refuse_channel(wanted)
    by_id = [row for row in rows if row.chat.thread_id == wanted]
    if by_id:
        refuse_channel(by_id[0].chat.thread_id)
        return by_id[0]
    name = normalize(wanted)
    by_name = [row for row in rows if name and normalize(row.chat.name) == name]
    if len(by_name) > 1:
        names = [row.chat.name for row in by_name[:MAX_CANDIDATES]]
        raise AmbiguousTargetError(f"{query!r} names several chats; use the thread id", names)
    if not by_name:
        raise TargetError(WRITE_TARGET_HINT)
    refuse_channel(by_name[0].chat.thread_id)
    return by_name[0]


def shows_thread(root: Node, row: ChatRow) -> bool:
    return open_thread_id(root) == row.chat.thread_id


def chat_tab(root: Node) -> Node | None:
    return root.find(lambda node: node.dom_id == CHAT_TAB_ID)


class ChatOpener:
    def __init__(
        self,
        gateway: TeamsGateway,
        chats: ChatService,
        waiter: Waiter,
        renew: Callable[[], None] = already_fresh,
        count_children: ChildCount | None = None,
    ) -> None:
        self._gateway = gateway
        self._chats = chats
        self.loading = PaneLoading(gateway, waiter, count_children or self._children_shown)
        self._patience = Patience(gateway, waiter)
        self._identity = ThreadIdentity(gateway, waiter, renew)

    def open(self, query: str, for_write: bool) -> OpenedChat:
        rows = self._chats.rows()
        row = resolve_for_write(query, rows) if for_write else self._chats.resolve(query, rows)
        return self.open_row(row)

    def open_to_read(
        self, query: str, quiet_needed: Callable[[ChatRow], QuietNeeded]
    ) -> OpenedChat:
        row = self._chats.resolve(query, self._chats.rows())
        opened, stale = self._shown(row)
        root = self._read(row, opened, stale or NOTHING, quiet_needed(row))
        return OpenedChat(row, root, row.chat.thread_id)

    def open_row(self, row: ChatRow) -> OpenedChat:
        opened, stale = self._shown(row)
        root = opened if stale is None else self._filled(row, opened, stale)
        return OpenedChat(row=row, root=root, thread_id=row.chat.thread_id)

    def _shown(self, row: ChatRow) -> tuple[Node, frozenset[str] | None]:
        root = self._gateway.snapshot()
        if not shows_thread(root, row):
            stale = frozenset(shown_message_ids(root))
        elif message_pane(root) is None:
            stale = NOTHING
        else:
            return root, None
        return self._reach(row, stale, root), stale

    def show_row(self, row: ChatRow) -> None:
        root = self._gateway.snapshot()
        if not shows_thread(root, row):
            self._reach(row, frozenset(shown_message_ids(root)), root)

    def find_self(self, thread_id: str) -> ChatRow | None:
        return listed_row(self._chats.rows(), thread_id)

    def _reach(self, row: ChatRow, stale: frozenset[str], root: Node) -> Node:
        was_open = shows_thread(root, row)
        return self._patience.reach(
            lambda current: self._press(current, row),
            lambda current: self._landed(current, row, stale, was_open),
            lambda: UiTimeoutError(f"Teams did not open the chat {row.chat.name!r} in time"),
            root,
        )

    def _press(self, root: Node, row: ChatRow) -> None:
        if shows_thread(root, row):
            tab = chat_tab(root)
            if message_pane(root) is None and tab is not None:
                self._gateway.press(tab)
            return
        fresh = listed_row(self._chats.listed(root), row.chat.thread_id)
        self._gateway.press((fresh or row).node)
        self.loading.await_switch(root)
        self._identity.renew()

    def _landed(
        self, current: Node, row: ChatRow, stale: frozenset[str], was_open: bool
    ) -> Node | None:
        if not moved(current, stale):
            return None
        thread_id, name = row.chat.thread_id, row.chat.name
        if was_open:
            root = self._identity.confirm(thread_id, name)
        else:
            root = self._identity.confirm_switch(current, thread_id, name)
        return root if root is not None and moved(root, stale) else None

    def _filled(self, row: ChatRow, opened: Node, stale: frozenset[str]) -> Node:
        pane = message_pane(opened)
        if pane is None:
            return opened
        self.loading.filled(row.chat.thread_id, pane, stale)
        return self._confirmed(row, stale)

    def _confirmed(self, row: ChatRow, stale: frozenset[str]) -> Node:
        root = self._identity.confirm(row.chat.thread_id, row.chat.name)
        if root is None or not moved(root, stale):
            raise left_while_loading(row)
        return root

    def _read(
        self, row: ChatRow, opened: Node, stale: frozenset[str], quiet_needed: QuietNeeded
    ) -> Node:
        pane = message_pane(opened)
        if pane is None:
            return opened
        filled = self.loading.filled(row.chat.thread_id, pane, stale, quiet_needed)
        first = frozenset(shown_message_ids(pane))
        if not first:
            return self._confirmed(row, stale)
        root = grafted(opened, pane, filled)
        same_messages = not first.isdisjoint(shown_message_ids(filled))
        if not same_messages or not moved(root, stale) or not self._same_header(opened):
            raise left_while_loading(row)
        return root

    def _same_header(self, opened: Node) -> bool:
        header = chat_header(opened)
        if header is None:
            return False
        now = self._gateway.look(header)
        return (now.dom_id, header_name(now)) == (header.dom_id, header_name(header))

    def _children_shown(self, node: Node) -> int:
        return len(self._gateway.look(node).children)


def left_while_loading(row: ChatRow) -> UiTimeoutError:
    return UiTimeoutError(
        f"Teams left the chat {row.chat.name!r} while its messages were loading, so nothing was "
        "read from it"
    )


def listed_row(rows: list[ChatRow], thread_id: str) -> ChatRow | None:
    return next((row for row in rows if row.chat.thread_id == thread_id), None)


def moved(root: Node, stale: frozenset[str]) -> bool:
    return message_pane(root) is not None and stale.isdisjoint(shown_message_ids(root))
