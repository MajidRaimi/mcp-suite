from __future__ import annotations

from datetime import UTC
from typing import Any

import pytest
from fakes.clock import FakeClock
from fakes.drivers import fake_runtime, teams_rig
from fakes.lock import MemoryUiLock
from fakes.p6_trees import (
    ScriptedTeamsGateway,
    channel_post,
    channel_reply,
    channel_row,
    posts_pane,
    search_box,
    search_item,
    search_popup,
    team_row,
    teams_screen,
    teams_tree,
)
from fakes.teams_gateway import FakeTeamsGateway
from fakes.trees import chat_row, message, teams_window
from mcp.server.mcpserver.exceptions import ToolError

from office_mcp.features.teams.channels.posts import parse_posts
from office_mcp.features.teams.paging import MAX_RESULT_CHARS, cut_field, cut_text, fill_page
from office_mcp.features.teams.paging import printed_size as printed
from office_mcp.features.teams.rail import TeamsApp
from office_mcp.features.teams.reading.factory import build_teams_reading
from office_mcp.features.teams.reading.tools import TeamsReadingTools
from office_mcp.shared.node import Node
from office_mcp.shared.owner import Owner
from office_mcp.shared.runner import Lazy, Runner

OMAR = "19:omar@unq.gbl.spaces"
ROWS = [chat_row(OMAR, "Omar Haddad", "hello", "4:09 AM")]
FIRST = 1790000000000
STAMP = "October 19, 2026 9:00 AM"
CLIENT_LIMIT = 50_000


def tools(gateway: FakeTeamsGateway) -> TeamsReadingTools:
    clock = FakeClock()
    service = build_teams_reading(fake_runtime(), teams_rig(gateway).driver)
    runner = Runner(MemoryUiLock(clock), clock, lock_timeout=20, stale_after=10)
    return TeamsReadingTools(runner, Lazy(lambda: service), Owner("Jane Doe"))


def chat(numbers: range, text: str) -> Node:
    nodes = [
        node
        for number in numbers
        for node in message(str(FIRST + number), "Omar Haddad", f"{number} {text}", STAMP)
    ]
    return teams_window("Chat | Omar Haddad", ROWS, nodes, thread=OMAR)


def numbers(record: dict[str, Any]) -> list[int]:
    return [int(item["id"]) - FIRST for item in record["messages"]]


def test_a_short_text_is_left_alone_and_a_long_one_says_what_is_missing() -> None:
    assert cut_text("short", 100) == "short"

    cut = cut_text("a" * 500, 200)

    assert printed(cut) <= 200
    kept = cut.index(" [truncated: ")
    assert cut.endswith(f"[truncated: {500 - kept} more characters]")


def test_text_with_many_escapes_still_fits_the_room() -> None:
    assert printed(cut_text('"\n' * 400, 300)) <= 300


def test_a_page_always_holds_at_least_one_record() -> None:
    records = [{"id": "2", "text": "x" * 900}, {"id": "1", "text": "y"}]

    page = fill_page(records, cut_field("text"), room=300)

    assert [record["id"] for record in page.records] == ["2"]
    assert page.truncated is True and page.left_out == 1
    assert printed(page.records[0]) <= 300


def test_a_long_chat_is_cut_from_the_old_end_and_can_be_paged_back() -> None:
    gateway = FakeTeamsGateway([chat(range(60), "word " * 400)])
    reading = tools(gateway)

    newest = reading.teams_read("omar", limit=60)
    assert newest["truncated"] is True
    assert printed(newest) < CLIENT_LIMIT
    assert numbers(newest)[-1] == 59
    seen = numbers(newest)
    record = newest
    while numbers(record) and numbers(record)[0] > 0:
        record = reading.teams_read("omar", limit=60, before=record["next_before"])
        assert printed(record) < CLIENT_LIMIT
        seen = numbers(record) + seen

    assert seen == list(range(60))


def test_paging_back_scrolls_up_until_older_messages_are_loaded() -> None:
    older = chat(range(10, 30), "hi")

    class Scrolling(FakeTeamsGateway):
        def scroll_into_view(self, node: Node) -> None:
            super().scroll_into_view(node)
            self.show(older)

    gateway = Scrolling([chat(range(20, 40), "hi")])

    record = tools(gateway).teams_read("omar", limit=5, before=str(FIRST + 20))

    assert gateway.scrolled == [f"content-{FIRST + 20}"]
    assert numbers(record) == [15, 16, 17, 18, 19]
    assert record["loaded"] == 30


def test_paging_past_the_oldest_message_says_so() -> None:
    record = tools(FakeTeamsGateway([chat(range(5), "hi")])).teams_read("omar", before=str(FIRST))

    assert record["messages"] == [] and record["next_before"] is None
    assert record["notes"] == [f"Teams loaded no messages older than {FIRST}"]


def test_a_before_that_is_not_an_id_is_refused() -> None:
    with pytest.raises(ToolError, match="must be an id"):
        tools(FakeTeamsGateway([chat(range(5), "hi")])).teams_read("omar", before="yesterday")


def test_one_huge_message_is_shortened_with_a_marker() -> None:
    record = tools(FakeTeamsGateway([chat(range(1), "z" * 90_000)])).teams_read("omar")

    assert record["truncated"] is True
    assert "[truncated: " in record["messages"][0]["text"]
    assert printed(record) < CLIENT_LIMIT


def channel_screen(*posts: Node) -> Node:
    tree = teams_tree(
        team_row("19:atlas@thread.tacv2", "Project Atlas"),
        channel_row("19:general@thread.tacv2", "Project Atlas", "General", selected=True),
    )
    return teams_screen(
        TeamsApp.TEAMS,
        tree,
        posts_pane(*posts),
        title="Teams and Channels | Project Atlas | General",
    )


def test_channel_posts_are_capped_and_paged() -> None:
    posts = [
        node
        for number in range(12)
        for node in channel_post(
            str(FIRST + number), "Jane Doe", STAMP, "Plan", f"{number} " + "word " * 1200
        )
    ]
    reading = tools(FakeTeamsGateway([channel_screen(*posts)]))

    newest = reading.teams_channel_read("Project Atlas", "General", limit=100)
    older = reading.teams_channel_read(
        "Project Atlas", "General", limit=100, before=newest["next_before"]
    )

    assert newest["truncated"] is True and newest["loaded"] == 12
    assert printed(newest) < CLIENT_LIMIT
    assert newest["posts"][-1]["post_id"] == str(FIRST + 11)
    assert int(older["posts"][-1]["post_id"]) == int(newest["next_before"]) - 1


def test_a_post_with_too_many_replies_keeps_the_newest_ones() -> None:
    replies = [
        channel_reply(str(FIRST + 100 + number), "Omar Haddad", STAMP, "word " * 400)
        for number in range(60)
    ]
    root = channel_screen(
        *channel_post(str(FIRST), "Jane Doe", STAMP, "Plan", "Read this", replies=replies)
    )
    assert len(parse_posts(root, UTC, with_replies=True)[0].replies) == 60

    record = tools(FakeTeamsGateway([root])).teams_channel_read("Project Atlas", "General")

    post = record["posts"][0]
    assert record["truncated"] is True and post["replies_truncated"] is True
    assert post["replies"][-1]["id"] == str(FIRST + 159)
    assert printed(record) < CLIENT_LIMIT


def search_gateway(count: int) -> ScriptedTeamsGateway:
    items = tuple(
        search_item(f"Suggestion atlas {number} " + "w" * 2000, ("atlas",))
        for number in range(count)
    )
    idle = teams_screen(TeamsApp.CHAT, search_box())
    gateway = ScriptedTeamsGateway([idle])

    def on_value(_node: Node, value: str) -> None:
        shown = teams_screen(TeamsApp.CHAT, search_box(value), search_popup(*items))
        gateway.show(shown if value else idle)

    gateway.on_value = on_value
    return gateway


def test_search_results_are_capped_and_paged_by_offset() -> None:
    reading = tools(search_gateway(30))

    first = reading.teams_search("atlas", limit=50)
    second = reading.teams_search("atlas", limit=50, offset=first["next_offset"])

    assert first["truncated"] is True and first["total"] == 30
    assert printed(first) < CLIENT_LIMIT
    assert second["results"][0]["text"].startswith(f"atlas {first['returned']} ")
    assert first["returned"] + second["returned"] == 30
    assert second["next_offset"] is None


def test_the_cap_leaves_room_below_the_client_limit() -> None:
    assert MAX_RESULT_CHARS < CLIENT_LIMIT
