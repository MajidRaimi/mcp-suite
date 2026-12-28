from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass

from office_mcp.features.teams.chats.models import Chat
from office_mcp.features.teams.chats.recency import ChatOrder, ordered
from office_mcp.features.teams.chats.sections import SectionRow, more_row, section_rows
from office_mcp.features.teams.chats.service import ChatService, narrowed
from office_mcp.features.teams.gateway import TeamsGateway
from office_mcp.shared.cleanup import CleanupStack
from office_mcp.shared.errors import UiTimeoutError
from office_mcp.shared.node import Node
from office_mcp.shared.runner import Deadline
from office_mcp.shared.waiting import Waiter

MAX_LOADS = 8
LOAD_WAIT = 8.0
TOGGLE_WAIT = 4.0
STOPPED = "Teams did not load more chats after See more was pressed"
OUT_OF_TIME = "the time for this call ran out before every older chat was loaded"


@dataclass(frozen=True)
class ChatQuery:
    unread_only: bool = False
    section: str | None = None
    order: ChatOrder = ChatOrder.SECTION
    limit: int = 0
    offset: int = 0
    expand: bool = False

    def select(self, chats: list[Chat]) -> list[Chat]:
        return ordered(narrowed(chats, self.unread_only, self.section), self.order)

    def satisfied_by(self, chats: list[Chat]) -> bool:
        return self.limit > 0 and len(self.select(chats)) >= self.offset + self.limit


@dataclass(frozen=True)
class ChatListing:
    chats: tuple[Chat, ...]
    offset: int
    total: int
    collapsed: tuple[str, ...]
    more_available: bool
    notes: tuple[str, ...] = ()


class ChatLister:
    def __init__(self, gateway: TeamsGateway, chats: ChatService, waiter: Waiter) -> None:
        self._gateway = gateway
        self._chats = chats
        self._waiter = waiter

    def read(
        self, cleanup: CleanupStack, query: ChatQuery, deadline: Deadline | None = None
    ) -> ChatListing:
        root = self._chats.shown()
        notes: tuple[str, ...] = ()
        if query.expand:
            notes = self._expand(cleanup, query, deadline)
            root = self._gateway.snapshot()
        picked = query.select(self._shown(root))
        end = query.offset + query.limit if query.limit > 0 else None
        return ChatListing(
            chats=tuple(picked[query.offset : end]),
            offset=query.offset,
            total=len(picked),
            collapsed=tuple(section.name for section in self._collapsed(root)),
            more_available=more_row(root) is not None,
            notes=notes,
        )

    def _expand(
        self, cleanup: CleanupStack, query: ChatQuery, deadline: Deadline | None
    ) -> tuple[str, ...]:
        for section in self._collapsed(self._gateway.snapshot()):
            cleanup.push(f"collapse the section {section.name}", self._collapse_again(section.id))
            self._toggle(section.id, open_it=True)
        for _ in range(MAX_LOADS):
            root = self._gateway.snapshot()
            chats = self._shown(root)
            more = more_row(root)
            if more is None or query.satisfied_by(chats):
                return ()
            if deadline is not None and deadline.remaining() < LOAD_WAIT:
                return (OUT_OF_TIME,)
            self._gateway.press(more)
            if not self._waiter.until(self._longer_than(len(chats)), LOAD_WAIT):
                return (STOPPED,)
        return ()

    def _shown(self, root: Node) -> list[Chat]:
        return [row.chat for row in self._chats.listed(root)]

    def _collapsed(self, root: Node) -> list[SectionRow]:
        return [item for item in section_rows(root) if self._gateway.expanded(item.node) is False]

    def _longer_than(self, count: int) -> Callable[[], bool]:
        return lambda: len(self._shown(self._gateway.snapshot())) > count

    def _collapse_again(self, section_id: str) -> Callable[[], None]:
        return lambda: self._toggle(section_id, open_it=False)

    def _toggle(self, section_id: str, open_it: bool) -> None:
        section = self._section(section_id)
        if section is None or self._gateway.expanded(section.node) is open_it:
            return
        self._gateway.press(section.node)
        self._waiter.require(
            lambda: self._is_open(section_id) is open_it,
            lambda: UiTimeoutError(
                f"the Teams section {section.name!r} did not {'open' if open_it else 'close'}"
            ),
            TOGGLE_WAIT,
        )

    def _is_open(self, section_id: str) -> bool | None:
        section = self._section(section_id)
        return self._gateway.expanded(section.node) if section is not None else None

    def _section(self, section_id: str) -> SectionRow | None:
        rows = section_rows(self._gateway.snapshot())
        return next((section for section in rows if section.id == section_id), None)
