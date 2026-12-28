from __future__ import annotations

from collections.abc import Callable, Sequence
from typing import Annotated, Any, Literal, Protocol

from pydantic import Field

from office_mcp.features.teams.activity.models import ActivityFilter
from office_mcp.features.teams.chats.listing import ChatListing, ChatQuery
from office_mcp.features.teams.chats.recency import ChatOrder
from office_mcp.features.teams.paging import Page, Record, cut_field, fill_page
from office_mcp.features.teams.reading import descriptions as text
from office_mcp.features.teams.reading.service import Noted, TeamsReadingService
from office_mcp.shared.errors import TargetError
from office_mcp.shared.owner import Owner
from office_mcp.shared.registry import Effect, ToolGroup, ToolSpec
from office_mcp.shared.runner import Deadline, Lazy, Runner

MAX_MESSAGES = 200
MAX_OLDER = 20
MAX_ACTIVITY = 100
MAX_SEARCH = 50
MAX_POSTS = 100
ItemId = Annotated[str, Field(min_length=1, max_length=20, pattern=r"^\s*\d+\s*$")]


class Recorded(Protocol):
    def to_record(self) -> dict[str, Any]: ...


def item_id(value: str | None) -> str | None:
    if value is None or not value.strip():
        return None
    if not value.strip().isdigit():
        raise TargetError("`before` must be an id from an earlier answer, such as next_before")
    return value.strip()


def page_record(name: str, page: Page, total: int, notes: Sequence[str]) -> Record:
    return {
        name: list(page.records),
        "returned": len(page.records),
        "total": total,
        "truncated": page.truncated,
        "notes": list(notes),
    }


def next_offset(page: Page, offset: int, total: int) -> int | None:
    end = offset + len(page.records)
    return end if page.records and end < total else None


def paged[T: Recorded](
    name: str,
    found: Noted[list[T]],
    long_field: str,
    offset: int,
    limit: int | None = None,
) -> Record:
    start = max(offset, 0)
    total = len(found.value)
    wanted = found.value[start : None if limit is None else start + limit]
    page = fill_page((item.to_record() for item in wanted), cut_field(long_field))
    return {
        **page_record(name, page, total, found.notes),
        "next_offset": next_offset(page, start, total),
    }


def listing_record(found: Noted[ChatListing]) -> Record:
    listing = found.value
    page = fill_page((chat.to_record() for chat in listing.chats), cut_field("preview"))
    return {
        **page_record("chats", page, listing.total, found.notes),
        "next_offset": next_offset(page, listing.offset, listing.total),
        "collapsed_sections": list(listing.collapsed),
        "more_available": listing.more_available,
    }


def clamp(value: int, low: int, high: int) -> int:
    return max(low, min(value, high))


class TeamsReadingTools:
    def __init__(self, runner: Runner, reading: Lazy[TeamsReadingService], owner: Owner) -> None:
        self._runner = runner
        self._reading = reading
        self._owner = owner

    def specs(self) -> list[ToolSpec]:
        return [
            self._spec(self.teams_chats, text.TEAMS_CHATS, Effect.READS),
            self._spec(self.teams_read, text.TEAMS_READ, Effect.MARKS_READ),
            self._spec(self.teams_needs_reply, text.teams_needs_reply(self._owner), Effect.READS),
            self._spec(self.teams_activity, text.TEAMS_ACTIVITY, Effect.MARKS_READ),
            self._spec(self.teams_search, text.TEAMS_SEARCH, Effect.READS),
            self._spec(self.teams_channels, text.TEAMS_CHANNELS, Effect.MARKS_READ),
            self._spec(self.teams_channel_read, text.TEAMS_CHANNEL_READ, Effect.MARKS_READ),
        ]

    def teams_chats(
        self,
        unread_only: bool = False,
        section: str | None = None,
        limit: int = 0,
        order: Literal["section", "recent"] = "section",
        expand: bool = False,
        offset: int = 0,
    ) -> Record:
        query = ChatQuery(
            unread_only=unread_only,
            section=section,
            order=ChatOrder(order),
            limit=max(limit, 0),
            offset=max(offset, 0),
            expand=expand,
        )
        return self._read(
            lambda deadline: listing_record(self._service().list_chats(query, deadline))
        )

    def teams_read(
        self,
        chat: str,
        limit: int = 30,
        older: int = 0,
        keep_unread: bool = False,
        before: ItemId | None = None,
    ) -> Record:
        count = clamp(limit, 1, MAX_MESSAGES) if limit > 0 else MAX_MESSAGES
        pages = clamp(older, 0, MAX_OLDER)

        def work(deadline: Deadline) -> Record:
            start = item_id(before)
            reading = self._service().read(chat, count, pages, keep_unread, deadline, start)
            return reading.to_record()

        return self._read(work)

    def teams_needs_reply(
        self, days: int = 7, include_meetings: bool = False, offset: int = 0
    ) -> Record:
        return self._read(
            lambda _deadline: paged(
                "chats", self._service().needs_reply(days, include_meetings), "preview", offset
            )
        )

    def teams_activity(
        self,
        filter: Literal["all", "unread", "mentions"] = "all",
        limit: int = 30,
        offset: int = 0,
    ) -> Record:
        wanted = ActivityFilter(filter)
        count = clamp(limit, 1, MAX_ACTIVITY)
        return self._read(
            lambda _deadline: paged(
                "items",
                self._service().activity(wanted, MAX_ACTIVITY),
                "preview",
                offset,
                count,
            )
        )

    def teams_search(self, query: str, limit: int = 15, offset: int = 0) -> Record:
        count = clamp(limit, 1, MAX_SEARCH)
        return self._read(
            lambda _deadline: paged("results", self._service().search(query), "text", offset, count)
        )

    def teams_channels(
        self, team: str | None = None, unread_only: bool = False, offset: int = 0
    ) -> Record:
        return self._read(
            lambda _deadline: paged(
                "channels", self._service().channels(team, unread_only), "channel", offset
            )
        )

    def teams_channel_read(
        self,
        team: str,
        channel: str,
        limit: int = 20,
        replies: bool = True,
        before: ItemId | None = None,
    ) -> Record:
        count = clamp(limit, 1, MAX_POSTS)

        def work(_deadline: Deadline) -> Record:
            start = item_id(before)
            found = self._service().channel_read(team, channel, count, replies, start)
            return {**found.value.to_record(), "notes": list(found.notes)}

        return self._read(work)

    def _service(self) -> TeamsReadingService:
        return self._reading.get()

    def _read[T](self, work: Callable[[Deadline], T]) -> T:
        return self._runner.read(work)

    @staticmethod
    def _spec(function: Callable[..., object], description: str, effect: Effect) -> ToolSpec:
        return ToolSpec(
            name=function.__name__,
            function=function,
            description=description,
            group=ToolGroup.READ,
            effect=effect,
        )
