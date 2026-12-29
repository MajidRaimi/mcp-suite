from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass
from datetime import date
from typing import Any

from office_mcp.features.teams.activity.models import ActivityFilter, ActivityItem
from office_mcp.features.teams.activity.service import ActivityReader
from office_mcp.features.teams.channels.models import Channel, ChannelPosts
from office_mcp.features.teams.channels.service import ChannelReader
from office_mcp.features.teams.chats.listing import ChatLister, ChatListing, ChatQuery
from office_mcp.features.teams.chats.models import Chat
from office_mcp.features.teams.chats.service import ChatService
from office_mcp.features.teams.messages.models import Conversation
from office_mcp.features.teams.messages.newest import is_behind_list, is_listed_text
from office_mcp.features.teams.messages.service import ChatRead, MessageService
from office_mcp.features.teams.reading.unread import UnreadKeeper
from office_mcp.features.teams.reading.view import ReadScope, ReadScopeFactory
from office_mcp.features.teams.replies.service import needs_reply
from office_mcp.features.teams.scoped import (
    Afterwards,
    Finished,
    LeavingNotes,
    answer_in_scope,
    at_once,
)
from office_mcp.features.teams.search.models import SearchResult
from office_mcp.features.teams.search.service import SearchReader, checked_query
from office_mcp.shared.runner import Deadline
from office_mcp.shared.scope import ScopeOptions

RESTORING = ScopeOptions(foreground=False, restore_view=True)
BEHIND_LIST = (
    "the chat list shows newer activity than the last message here, so the newest message may be "
    "missing; read the chat again"
)
NO_MESSAGES = "Teams shows no messages in this chat"
NOTHING_OLDER = "Teams loaded no messages older than {before}"


@dataclass(frozen=True)
class ChatReading:
    conversation: Conversation
    restored_unread: bool
    notes: tuple[str, ...] = ()

    def to_record(self) -> dict[str, Any]:
        return {
            **self.conversation.to_record(),
            "restored_unread": self.restored_unread,
            "notes": list(self.notes),
        }


@dataclass(frozen=True)
class Noted[T]:
    value: T
    notes: tuple[str, ...] = ()


@dataclass(frozen=True)
class TeamsReaders:
    chats: ChatService
    lister: ChatLister
    messages: MessageService
    unread: UnreadKeeper
    activity: ActivityReader
    search: SearchReader
    channels: ChannelReader


def behind_notes(read: ChatRead, before: str | None) -> tuple[str, ...]:
    messages = read.conversation.messages
    if before is not None or not messages:
        return ()
    newest, chat = messages[-1], read.conversation.chat
    behind = is_behind_list(newest.sent_at, chat) and not is_listed_text(newest.text, chat)
    return (BEHIND_LIST,) if behind else ()


def empty_notes(read: ChatRead, before: str | None) -> tuple[str, ...]:
    if read.conversation.messages:
        return ()
    return (NO_MESSAGES if before is None else NOTHING_OLDER.format(before=before),)


class TeamsReadingService:
    def __init__(
        self,
        readers: TeamsReaders,
        scope: ReadScopeFactory,
        today: Callable[[], date],
        afterwards: Afterwards = at_once,
    ) -> None:
        self._readers = readers
        self._scope = scope
        self._today = today
        self._afterwards = afterwards
        self._leaving = LeavingNotes()

    def chats(self, unread_only: bool, section: str | None, limit: int) -> list[Chat]:
        return self._run(
            lambda _scope: self._readers.chats.filtered(unread_only, section, limit)
        ).value

    def list_chats(self, query: ChatQuery, deadline: Deadline | None = None) -> Noted[ChatListing]:
        return self._noted(
            lambda scope: self._readers.lister.read(scope.cleanup, query, deadline),
            lambda listing: listing.notes,
        )

    def read(
        self,
        chat: str,
        limit: int,
        older: int,
        keep_unread: bool,
        deadline: Deadline | None = None,
        before: str | None = None,
    ) -> ChatReading:
        done = self._run(
            lambda _scope: self._read_open(chat, limit, older, keep_unread, deadline, before)
        )
        reading = done.value
        return ChatReading(
            reading.conversation, reading.restored_unread, (*reading.notes, *done.warnings)
        )

    def needs_reply(self, days: int, include_meetings: bool) -> Noted[list[Chat]]:
        listed = self._noted(lambda _scope: self._readers.chats.filtered(False, None, 0))
        return Noted(needs_reply(listed.value, self._today(), days, include_meetings), listed.notes)

    def activity(self, wanted: ActivityFilter, limit: int) -> Noted[list[ActivityItem]]:
        return self._noted(lambda scope: self._readers.activity.read(scope, wanted, limit))

    def search(self, query: str) -> Noted[list[SearchResult]]:
        text = checked_query(query)
        found = self._noted(
            lambda scope: self._readers.search.search(scope, text), lambda answer: answer.notes
        )
        return Noted(list(found.value.results), found.notes)

    def channels(self, team: str | None, unread_only: bool) -> Noted[list[Channel]]:
        return self._noted(
            lambda scope: [
                row.channel for row in self._readers.channels.channels(scope, team, unread_only)
            ]
        )

    def channel_read(
        self, team: str, channel: str, limit: int, replies: bool, before: str | None = None
    ) -> Noted[ChannelPosts]:
        return self._noted(
            lambda scope: self._readers.channels.read(scope, team, channel, limit, replies, before)
        )

    def _read_open(
        self,
        chat: str,
        limit: int,
        older: int,
        keep_unread: bool,
        deadline: Deadline | None,
        before: str | None,
    ) -> ChatReading:
        read = self._readers.messages.open_and_read(chat, limit, older, deadline, before)
        notes = (*empty_notes(read, before), *behind_notes(read, before))
        if not keep_unread:
            return ChatReading(read.conversation, restored_unread=False, notes=notes)
        outcome = self._readers.unread.keep(read)
        return ChatReading(read.conversation, outcome.restored, (*notes, *outcome.notes))

    def _run[T](self, work: Callable[[ReadScope], T]) -> Finished[ReadScope, T]:
        return answer_in_scope(self._scope, RESTORING, work, self._leaving, self._afterwards)

    def _noted[T](
        self,
        work: Callable[[ReadScope], T],
        notes: Callable[[T], tuple[str, ...]] = lambda _value: (),
    ) -> Noted[T]:
        done = self._run(work)
        return Noted(done.value, (*notes(done.value), *done.warnings))
