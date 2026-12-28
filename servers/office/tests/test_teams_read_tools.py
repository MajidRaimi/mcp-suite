from __future__ import annotations

import pytest
from fakes.clock import FakeClock
from fakes.drivers import fake_runtime, teams_rig
from fakes.lock import MemoryUiLock
from fakes.p6_chats import ALICE, OMAR, UnreadDesk
from fakes.teams_gateway import FakeTeamsGateway
from mcp.server.mcpserver.exceptions import ToolError

from office_mcp.features.teams.reading.factory import build_teams_reading
from office_mcp.features.teams.reading.service import Noted
from office_mcp.features.teams.reading.tools import TeamsReadingTools, paged
from office_mcp.features.teams.search.models import ResultType, SearchResult
from office_mcp.shared.node import Node
from office_mcp.shared.owner import Owner
from office_mcp.shared.registry import EXPERIMENTAL_PREFIX, Effect, Stability, ToolGroup
from office_mcp.shared.runner import Lazy, Runner

CHAT_KEYS = {
    "thread_id",
    "name",
    "kind",
    "section",
    "unread",
    "muted",
    "presence",
    "preview",
    "last_sender",
    "from_me",
    "time_label",
    "last_active",
}


def tools(gateway: FakeTeamsGateway) -> tuple[TeamsReadingTools, MemoryUiLock]:
    clock = FakeClock()
    lock = MemoryUiLock(clock)
    service = build_teams_reading(fake_runtime(), teams_rig(gateway).driver)
    runner = Runner(lock, clock, lock_timeout=20, stale_after=10)
    return TeamsReadingTools(runner, Lazy(lambda: service), Owner("Jane Doe")), lock


def test_specs_cover_the_seven_read_tools_with_their_effects() -> None:
    specs = tools(FakeTeamsGateway([]))[0].specs()

    assert {spec.name: spec.effect for spec in specs} == {
        "teams_chats": Effect.READS,
        "teams_read": Effect.MARKS_READ,
        "teams_needs_reply": Effect.READS,
        "teams_activity": Effect.MARKS_READ,
        "teams_search": Effect.READS,
        "teams_channels": Effect.MARKS_READ,
        "teams_channel_read": Effect.MARKS_READ,
    }
    assert all(spec.group is ToolGroup.READ for spec in specs)
    assert all(spec.stability is Stability.STABLE for spec in specs)
    assert all(spec.function.__name__ == spec.name for spec in specs)
    assert not any(spec.description.startswith(EXPERIMENTAL_PREFIX) for spec in specs)
    assert "Jane Doe" in next(s for s in specs if s.name == "teams_needs_reply").description


def test_side_effect_disclosures_are_in_the_descriptions() -> None:
    specs = {spec.name: spec.description for spec in tools(FakeTeamsGateway([]))[0].specs()}

    assert "top item" in specs["teams_activity"]
    assert "last channel" in specs["teams_channels"]
    assert "marks it read" in specs["teams_channel_read"]
    assert "marks it read" in specs["teams_read"]
    assert "nothing is marked read" in specs["teams_search"]
    for description in specs.values():
        assert chr(0x2013) not in description and chr(0x2014) not in description


def test_teams_chats_records_keep_their_fields() -> None:
    gateway = FakeTeamsGateway([])
    UnreadDesk(gateway)
    reading, lock = tools(gateway)

    answer = reading.teams_chats()

    records = answer["chats"]
    assert set(answer) == {
        "chats",
        "returned",
        "total",
        "truncated",
        "next_offset",
        "notes",
        "collapsed_sections",
        "more_available",
    }
    assert answer["truncated"] is False and answer["next_offset"] is None
    assert [record["thread_id"] for record in records] == [OMAR, "19:alice@unq.gbl.spaces"]
    assert all(set(record) == CHAT_KEYS for record in records)
    assert lock.acquired == lock.released == 1


def test_teams_read_adds_only_new_fields_and_caps_the_limit() -> None:
    gateway = FakeTeamsGateway([])
    UnreadDesk(gateway)

    record = tools(gateway)[0].teams_read("omar", limit=0, older=99)

    assert set(record) == {
        "chat",
        "loaded",
        "returned",
        "messages",
        "truncated",
        "next_before",
        "restored_unread",
        "notes",
    }
    assert record["truncated"] is False
    assert record["next_before"] == record["messages"][0]["id"]
    assert record["returned"] == 3
    assert record["restored_unread"] is False
    assert set(record["messages"][0]) == {
        "id",
        "author",
        "mine",
        "sent_at",
        "text",
        "quote",
        "edited",
    }


def test_teams_needs_reply_uses_the_chat_list_only() -> None:
    gateway = FakeTeamsGateway([])
    UnreadDesk(gateway)

    answer = tools(gateway)[0].teams_needs_reply(days=7)

    assert [record["name"] for record in answer["chats"]] == ["Omar Haddad", "Alice Example"]
    assert gateway.pressed == []


def test_office_errors_become_tool_errors() -> None:
    gateway = FakeTeamsGateway([])
    UnreadDesk(gateway)

    with pytest.raises(ToolError, match="2 to 200 characters"):
        tools(gateway)[0].teams_search("a")


def test_a_view_that_cannot_be_put_back_is_a_note_and_not_an_error() -> None:
    gateway = FakeTeamsGateway([])
    desk = UnreadDesk(gateway)

    def press(node: Node) -> None:
        if node.handle != ALICE:
            desk.press(node)

    gateway.on_press = press

    record = tools(gateway)[0].teams_read("omar")

    assert record["returned"] == 3
    assert len(record["notes"]) == 1
    assert "restore the Teams view failed" in record["notes"][0]
    assert "did not open the chat 'Alice Example'" in record["notes"][0]


def test_reading_a_chat_puts_the_open_chat_back() -> None:
    gateway = FakeTeamsGateway([])
    desk = UnreadDesk(gateway)

    record = tools(gateway)[0].teams_read("omar")

    assert record["notes"] == []
    assert desk.open == ALICE


def test_chats_that_need_a_reply_are_paged_with_an_offset() -> None:
    gateway = FakeTeamsGateway([])
    UnreadDesk(gateway)
    reading = tools(gateway)[0]

    everything = reading.teams_needs_reply(days=7)
    rest = reading.teams_needs_reply(days=7, offset=1)

    assert "next_offset" in reading.teams_chats()
    assert everything["next_offset"] is None
    assert rest["chats"] == everything["chats"][1:]
    assert rest["total"] == everything["total"] > 1


def test_a_list_cut_by_its_limit_names_the_next_offset_until_nothing_is_left() -> None:
    items = [SearchResult(ResultType.SUGGESTION, f"plan {number}") for number in range(5)]
    found = Noted(items, ())

    first = paged("items", found, "text", 0, 2)
    last = paged("items", found, "text", 4, 2)

    assert [item["text"] for item in first["items"]] == ["plan 0", "plan 1"]
    assert (first["total"], first["next_offset"]) == (5, 2)
    assert ([item["text"] for item in last["items"]], last["next_offset"]) == (["plan 4"], None)
