from __future__ import annotations

from collections.abc import Iterable
from dataclasses import dataclass
from datetime import tzinfo

from office_mcp.features.teams.chats.models import ChatRow
from office_mcp.features.teams.chats.opener import ChatOpener, OpenedChat
from office_mcp.features.teams.gateway import TeamsGateway
from office_mcp.features.teams.header import open_thread_id
from office_mcp.features.teams.messages.models import Conversation, Message
from office_mcp.features.teams.messages.newest import quiet_for_newest
from office_mcp.features.teams.messages.parse import first_content, parse_messages
from office_mcp.shared.node import Node
from office_mcp.shared.runner import Deadline
from office_mcp.shared.waiting import Waiter

OLDER_WAIT = 5.0
MAX_AUTO_PAGES = 5


@dataclass(frozen=True)
class ChatRead:
    row: ChatRow
    root: Node
    messages: list[Message]
    conversation: Conversation


class MessageService:
    def __init__(
        self, gateway: TeamsGateway, opener: ChatOpener, zone: tzinfo, waiter: Waiter
    ) -> None:
        self._gateway = gateway
        self._opener = opener
        self._zone = zone
        self._waiter = waiter

    def read(self, query: str, limit: int, older: int) -> Conversation:
        return self.open_and_read(query, limit, older).conversation

    def open_and_read(
        self,
        query: str,
        limit: int,
        older: int,
        deadline: Deadline | None = None,
        before: str | None = None,
    ) -> ChatRead:
        wanted = limit if limit > 0 and older <= 0 and before is None else None
        opened = self._opener.open_to_read(
            query, lambda row: quiet_for_newest(wanted, row.chat, self._zone)
        )
        pages = LoadedPages(parse_messages(opened.root, self._zone))
        root = self._load_pages(opened, pages, limit, max(older, 0), deadline, before)
        messages = pages.messages(before)
        shown = messages[-limit:] if limit > 0 else messages
        conversation = Conversation(chat=opened.row.chat, messages=shown, loaded=len(pages))
        return ChatRead(
            row=opened.row, root=root, messages=pages.messages(None), conversation=conversation
        )

    def _load_pages(
        self,
        opened: OpenedChat,
        pages: LoadedPages,
        limit: int,
        older: int,
        deadline: Deadline | None,
        before: str | None,
    ) -> Node:
        root = opened.root
        wanted = max(limit, 1)
        for turn in range(max(older, MAX_AUTO_PAGES if before is not None else 0)):
            if turn >= older and len(pages.messages(before)) >= wanted:
                break
            if deadline is not None and deadline.remaining() < OLDER_WAIT:
                break
            loaded = self._load_older(root, opened.thread_id)
            if loaded is None:
                break
            root = loaded
            pages.add(parse_messages(root, self._zone))
        return root

    def _load_older(self, root: Node, thread_id: str) -> Node | None:
        first = first_content(root)
        if first is None:
            return None
        self._gateway.scroll_into_view(first)
        return self._waiter.until(lambda: self._changed_first(first.dom_id, thread_id), OLDER_WAIT)

    def _changed_first(self, previous_id: str, thread_id: str) -> Node | None:
        root = self._gateway.snapshot()
        if open_thread_id(root) != thread_id:
            return None
        return root if changed_first(root, previous_id) else None


class LoadedPages:
    def __init__(self, messages: Iterable[Message]) -> None:
        self._messages: list[Message] = []
        self.add(messages)

    def __len__(self) -> int:
        return len(self._messages)

    def add(self, messages: Iterable[Message]) -> None:
        latest = list(messages)
        fresh = {message.id for message in latest}
        kept = [message for message in self._messages if message.id not in fresh]
        merged = [*latest, *kept]
        dated = all(message.id.isdigit() for message in merged)
        self._messages = sorted(merged, key=sent_order) if dated else merged

    def messages(self, before: str | None) -> list[Message]:
        if before is None:
            return list(self._messages)
        limit = int(before)
        return [item for item in self._messages if item.id.isdigit() and sent_order(item) < limit]


def sent_order(message: Message) -> int:
    return int(message.id)


def changed_first(root: Node, previous_id: str) -> bool:
    first = first_content(root)
    return first is not None and first.dom_id != previous_id
