from __future__ import annotations

from office_mcp.features.teams.chats.models import Chat, ChatRow
from office_mcp.features.teams.chats.opener import listed_row
from office_mcp.features.teams.header import ThreadKind, thread_kind
from office_mcp.features.teams.writing.address import AddressResolver
from office_mcp.features.teams.writing.context import WriteContext
from office_mcp.features.teams.writing.newchat import (
    NOTES_THREAD,
    Recipient,
    chips,
    draft_thread_id,
)
from office_mcp.features.teams.writing.targets import OpenedTarget
from office_mcp.shared.errors import TargetError, TargetNotFoundError
from office_mcp.shared.recipients import normalize_email
from office_mcp.shared.scope import UiScope

NO_NOTES = "the chat with yourself is not in the Teams chat list; nothing was sent"


class DirectChats:
    def __init__(self, context: WriteContext, resolver: AddressResolver, own_address: str) -> None:
        self._context = context
        self._resolver = resolver
        self._own_address = normalize_email(own_address)

    def require_allowed(self, address: str) -> None:
        self._context.recipients.require_emails([address])

    def open(self, scope: UiScope, address: str) -> OpenedTarget:
        rows = self._context.targets.rows()
        if address == self._own_address:
            return self._open_notes(rows)
        named = chat_named_by_address(rows, address)
        if named is not None:
            self._context.recipients.require_thread(named.chat.thread_id)
            return self._context.targets.open(named)
        recipient = self._resolver.resolve(scope.cleanup, address)
        self._context.recipients.require_thread(recipient.thread_id)
        known = listed_row(rows, recipient.thread_id)
        if known is not None:
            self._resolver.clear()
            return self._context.targets.open(known)
        return self._open_draft(recipient)

    def _open_notes(self, rows: list[ChatRow]) -> OpenedTarget:
        self._context.recipients.require_thread(NOTES_THREAD)
        notes = listed_row(rows, NOTES_THREAD)
        if notes is None:
            raise TargetNotFoundError(NO_NOTES)
        return self._context.targets.open(notes)

    def _open_draft(self, recipient: Recipient) -> OpenedTarget:
        targets = self._context.targets
        root = self._context.gateway.snapshot()
        picked = chips(root)
        if draft_thread_id(root) != recipient.thread_id or len(picked) != 1:
            raise TargetError(
                f"Teams does not show a new message to {recipient.address}; nothing was sent"
            )
        return OpenedTarget(
            row=ChatRow(chat=draft_chat(recipient), node=picked[0]),
            root=root,
            messages=targets.messages(root),
            members=len(picked),
            new_message=True,
        )


def chat_named_by_address(rows: list[ChatRow], address: str) -> ChatRow | None:
    named = [
        row
        for row in rows
        if thread_kind(row.chat.thread_id) is ThreadKind.CHAT
        and normalize_email(row.chat.name) == address
    ]
    return named[0] if len(named) == 1 else None


def draft_chat(recipient: Recipient) -> Chat:
    return Chat(
        thread_id=recipient.thread_id,
        name=recipient.name,
        kind=ThreadKind.CHAT.value,
        section="",
        unread=False,
        muted=False,
        presence="",
        preview="",
        last_sender="",
        from_me=False,
        time_label="",
        last_active=None,
    )
