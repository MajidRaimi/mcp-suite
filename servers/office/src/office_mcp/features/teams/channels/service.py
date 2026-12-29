from __future__ import annotations

from datetime import tzinfo

from office_mcp.features.teams.channels.models import ChannelPost, ChannelPosts, ChannelRow
from office_mcp.features.teams.channels.parse import parse_channels
from office_mcp.features.teams.channels.posts import parse_posts, posts_shown
from office_mcp.features.teams.gateway import TeamsGateway
from office_mcp.features.teams.loading import Compared, PaneLoading
from office_mcp.features.teams.looks import grafted
from office_mcp.features.teams.messages.parse import message_pane, shown_message_ids
from office_mcp.features.teams.patience import Patience
from office_mcp.features.teams.rail import TeamsApp
from office_mcp.features.teams.reading.view import ReadScope
from office_mcp.shared.errors import AmbiguousTargetError, TargetNotFoundError, UiTimeoutError
from office_mcp.shared.node import Node
from office_mcp.shared.text import normalize
from office_mcp.shared.waiting import Waiter

TITLE_SEPARATOR = " | "
TITLED_PARTS = 3
MAX_CANDIDATES = 8
POSTS_QUIET = {
    Compared.UNKNOWN: 1.1,
    Compared.LESS_THAN_BEFORE: 2.0,
    Compared.ALL_SEEN_BEFORE: 0.5,
}
NOTHING: frozenset[str] = frozenset()


def posts_quiet(_pane: Node, compared: Compared) -> float:
    return POSTS_QUIET[compared]


def name_matches(wanted: str, name: str, exact: bool) -> bool:
    target = normalize(wanted)
    folded = normalize(name)
    return folded == target if exact else bool(target) and target in folded


def filter_channels(
    rows: list[ChannelRow], team: str | None, unread_only: bool
) -> list[ChannelRow]:
    picked = rows
    if team:
        wanted = normalize(team)
        picked = [row for row in picked if wanted in normalize(row.channel.team)]
    if unread_only:
        picked = [row for row in picked if row.channel.unread]
    return picked


def resolve_channel(rows: list[ChannelRow], team: str, channel: str) -> ChannelRow:
    listed = [row for row in rows if row.channel.channels_listed]
    for exact in (True, False):
        found = [
            row
            for row in listed
            if name_matches(team, row.channel.team, exact)
            and name_matches(channel, row.channel.channel, exact)
        ]
        if len(found) == 1:
            return found[0]
        if len(found) > 1:
            names = [f"{row.channel.team} / {row.channel.channel}" for row in found]
            raise AmbiguousTargetError(
                f"{team!r} / {channel!r} matches several channels", names[:MAX_CANDIDATES]
            )
    raise TargetNotFoundError(not_found_message(rows, team, channel))


def not_found_message(rows: list[ChannelRow], team: str, channel: str) -> str:
    collapsed = [
        row.channel.team
        for row in rows
        if not row.channel.channels_listed and name_matches(team, row.channel.team, exact=False)
    ]
    if collapsed:
        return (
            f"the team {collapsed[0]!r} is collapsed in Teams, so its channels are not listed; "
            "expand it once in Teams and try again"
        )
    return f"no channel {channel!r} in a team named {team!r} is listed in Teams"


def shows_channel(root: Node, row: ChannelRow) -> bool:
    if not posts_shown(root):
        return False
    parts = [normalize(part) for part in root.title.split(TITLE_SEPARATOR)]
    if len(parts) >= TITLED_PARTS:
        team, channel = parts[-2:]
        return team == normalize(row.channel.team) and channel == normalize(row.channel.channel)
    current = next(
        (
            entry
            for entry in parse_channels(root)
            if entry.channel.channel_id == row.channel.channel_id
        ),
        None,
    )
    return current is not None and current.node.selected is True


def posts_before(posts: list[ChannelPost], before: str) -> list[ChannelPost]:
    limit = int(before)
    return [post for post in posts if post.post_id.isdigit() and int(post.post_id) < limit]


class ChannelReader:
    def __init__(
        self, gateway: TeamsGateway, waiter: Waiter, zone: tzinfo, loading: PaneLoading
    ) -> None:
        self._gateway = gateway
        self._loading = loading
        self._waiter = waiter
        self._zone = zone
        self._patience = Patience(gateway, waiter)

    def channels(self, scope: ReadScope, team: str | None, unread_only: bool) -> list[ChannelRow]:
        return filter_channels(self._listed(scope), team, unread_only)

    def read(
        self,
        scope: ReadScope,
        team: str,
        channel: str,
        limit: int,
        replies: bool,
        before: str | None = None,
    ) -> ChannelPosts:
        row = resolve_channel(self._listed(scope), team, channel)
        posts = parse_posts(self._open(row), self._zone, replies)
        wanted = posts if before is None else posts_before(posts, before)
        shown = wanted[-limit:] if limit > 0 else wanted
        return ChannelPosts(
            team=row.channel.team,
            channel=row.channel.channel,
            posts=tuple(shown),
            loaded=len(posts),
        )

    def _listed(self, scope: ReadScope) -> list[ChannelRow]:
        scope.show_app(TeamsApp.TEAMS)
        return self._patience.find(
            lambda root: parse_channels(root) or None,
            lambda: UiTimeoutError("the Teams list of teams and channels did not load in time"),
        )

    def _open(self, row: ChannelRow) -> Node:
        root = self._gateway.snapshot()
        stale = NOTHING
        if not shows_channel(root, row):
            stale = frozenset(shown_message_ids(root))
            root = self._patience.reach(
                lambda current: self._press(current, row),
                lambda current: current if shows_channel(current, row) else None,
                lambda: UiTimeoutError(
                    f"Teams did not open the channel {row.channel.channel!r} in time"
                ),
                root,
            )
        return self._filled(root, row, stale)

    def _press(self, root: Node, row: ChannelRow) -> None:
        if shows_channel(root, row):
            return
        listed = (
            entry
            for entry in parse_channels(root)
            if entry.channel.channel_id == row.channel.channel_id
        )
        self._gateway.press(next(listed, row).node)

    def _filled(self, root: Node, row: ChannelRow, stale: frozenset[str]) -> Node:
        pane = message_pane(root)
        first = frozenset(shown_message_ids(root))
        if pane is None or not first:
            settled = self._settled(root)
            self._require_moved(settled, row, stale)
            return settled
        filled = self._loading.filled(row.channel.channel_id, pane, stale, posts_quiet)
        self._require_moved(filled, row, stale)
        own = first - stale
        if own and own.isdisjoint(shown_message_ids(filled)):
            raise UiTimeoutError(
                f"Teams left the channel {row.channel.channel!r} while its posts were loading, so "
                "nothing was read from it"
            )
        return grafted(root, pane, filled)

    def _require_moved(self, shown: Node, row: ChannelRow, stale: frozenset[str]) -> None:
        if not stale.isdisjoint(shown_message_ids(shown)):
            raise UiTimeoutError(
                f"Teams still showed the posts of another channel after it opened "
                f"{row.channel.channel!r}, so nothing was read; try again"
            )

    def _settled(self, root: Node) -> Node:
        latest = [root]

        def sample() -> int:
            latest[0] = self._gateway.snapshot()
            return sum(1 for _ in latest[0].walk())

        self._waiter.settle(sample)
        return latest[0]
