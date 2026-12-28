from __future__ import annotations

from dataclasses import asdict, dataclass
from typing import Any

from office_mcp.features.teams.paging import cut_field, fill_page, printed_size
from office_mcp.shared.node import Node


@dataclass(frozen=True)
class Channel:
    team: str
    team_id: str
    channel: str
    channel_id: str
    unread: bool
    private: bool
    channels_listed: bool

    def to_record(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(frozen=True)
class ChannelRow:
    channel: Channel
    node: Node


@dataclass(frozen=True)
class ChannelReply:
    id: str
    author: str
    sent: str
    text: str

    def to_record(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(frozen=True)
class ChannelPost:
    post_id: str
    author: str
    sent: str
    subject: str
    text: str
    reply_count: int
    replies: tuple[ChannelReply, ...]

    def to_record(self) -> dict[str, Any]:
        return {
            "post_id": self.post_id,
            "author": self.author,
            "sent": self.sent,
            "subject": self.subject,
            "text": self.text,
            "reply_count": self.reply_count,
            "replies": [reply.to_record() for reply in self.replies],
        }


@dataclass(frozen=True)
class ChannelPosts:
    team: str
    channel: str
    posts: tuple[ChannelPost, ...]
    loaded: int = 0

    def to_record(self) -> dict[str, Any]:
        page = fill_page((post.to_record() for post in reversed(self.posts)), shorten_post)
        records = list(page.reversed().records)
        return {
            "team": self.team,
            "channel": self.channel,
            "loaded": self.loaded,
            "returned": len(records),
            "posts": records,
            "truncated": page.truncated,
            "next_before": records[0]["post_id"] if records else None,
        }


def shorten_post(record: dict[str, Any], room: int) -> dict[str, Any]:
    text_room = room // 2
    bare = cut_field("text")({**record, "replies": []}, text_room)
    replies = fill_page(reversed(record["replies"]), cut_field("text"), room - printed_size(bare))
    return {
        **bare,
        "replies": list(replies.reversed().records),
        "replies_truncated": replies.truncated,
    }
