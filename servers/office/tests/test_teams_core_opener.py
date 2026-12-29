from __future__ import annotations

from dataclasses import replace
from datetime import UTC

import pytest
from conftest import TODAY
from fakes.clock import FakeClock, fake_waiter
from fakes.teams_gateway import FakeTeamsGateway
from fakes.trees import chat_header, chat_row, message, teams_window

from office_mcp.features.teams.chats.models import ChatRow
from office_mcp.features.teams.chats.opener import ChatOpener, resolve_for_write, shows_thread
from office_mcp.features.teams.chats.parse import parse_chats
from office_mcp.features.teams.chats.service import ChatService
from office_mcp.features.teams.header import open_thread_id
from office_mcp.features.teams.identity import ThreadIdentity
from office_mcp.features.teams.loading import QuietNeeded
from office_mcp.features.teams.messages.parse import parse_messages
from office_mcp.shared.errors import (
    AmbiguousTargetError,
    ForbiddenActionError,
    TargetError,
    UiTimeoutError,
)
from office_mcp.shared.node import Node
from office_mcp.shared.waiting import Waiter

TODAY_ROWS = [
    chat_row("19:bob@unq.gbl.spaces", "Bob Sample", "ok", "10/19"),
    chat_row("19:alice@unq.gbl.spaces", "Alice Example", "hi", "4:09 AM"),
    chat_row("19:sam1@unq.gbl.spaces", "Sam Alpha", "x", "10/18"),
    chat_row("19:sam2@unq.gbl.spaces", "Sam Alpha", "y", "10/17"),
]
ALICE = "19:alice@unq.gbl.spaces"
BOB = "19:bob@unq.gbl.spaces"
SAM = "19:sam1@unq.gbl.spaces"


def rows() -> list[ChatRow]:
    return parse_chats(teams_window("Chat", TODAY_ROWS, []), TODAY)


def opener_for(gateway: FakeTeamsGateway) -> ChatOpener:
    waiter = fake_waiter()
    return ChatOpener(gateway, ChatService(gateway, lambda: TODAY, waiter), waiter)


def alice_open() -> Node:
    return teams_window(
        "Chat | Alice Example",
        TODAY_ROWS,
        message("1780000000000", "Alice Example", "secret", "October 1, 2026 9:00 AM"),
        thread=ALICE,
    )


def bob_open() -> Node:
    return teams_window(
        "Chat | Bob Sample",
        TODAY_ROWS,
        message("1790000000000", "Bob Sample", "hello", "October 19, 2026 9:00 AM"),
        thread=BOB,
    )


def sam_open() -> Node:
    return teams_window(
        "Chat | Sam Alpha",
        TODAY_ROWS,
        message("1795000000000", "Sam Alpha", "private", "October 18, 2026 9:00 AM"),
        thread=SAM,
    )


@pytest.mark.parametrize("query", ["19:general@thread.tacv2", "19:old@thread.skype"])
def test_write_resolution_refuses_channels(query: str) -> None:
    with pytest.raises(ForbiddenActionError):
        resolve_for_write(query, rows())


def test_write_resolution_needs_an_exact_name_or_id() -> None:
    assert resolve_for_write(BOB, rows()).chat.name == "Bob Sample"
    assert resolve_for_write("  bob sample ", rows()).chat.thread_id == BOB
    with pytest.raises(TargetError, match="thread id or the exact chat name"):
        resolve_for_write("Bob", rows())
    with pytest.raises(AmbiguousTargetError):
        resolve_for_write("Sam Alpha", rows())


def test_shows_thread_prefers_the_header_id_over_the_title() -> None:
    bob = resolve_for_write(BOB, rows())
    alice = resolve_for_write("Alice Example", rows())
    wrong_header = teams_window("Chat | Bob Sample", [], [], thread=alice.chat.thread_id)

    assert shows_thread(bob_open(), bob)
    assert not shows_thread(wrong_header, bob)


def test_opener_presses_the_row_and_waits_for_the_thread() -> None:
    gateway = FakeTeamsGateway([teams_window("Chat", TODAY_ROWS, [])])
    gateway.on_press = lambda node: gateway.show(bob_open())

    opened = opener_for(gateway).open("Bob Sample", for_write=True)

    assert opened.thread_id == BOB
    assert gateway.pressed == [BOB]
    assert open_title(opened.root) == "Chat | Bob Sample"


def test_opener_skips_the_press_when_the_chat_is_already_open() -> None:
    gateway = FakeTeamsGateway([bob_open()])

    opened = opener_for(gateway).open(BOB, for_write=False)

    assert opened.row.chat.name == "Bob Sample"
    assert gateway.pressed == []


def test_opener_for_write_refuses_a_partial_name_before_any_press() -> None:
    gateway = FakeTeamsGateway([teams_window("Chat", TODAY_ROWS, [])])

    with pytest.raises(TargetError):
        opener_for(gateway).open("Bob", for_write=True)
    assert gateway.pressed == []


def test_opener_times_out_when_another_chat_opens() -> None:
    alice = teams_window("Chat | Alice Example", TODAY_ROWS, [], thread="19:alice@unq.gbl.spaces")
    gateway = FakeTeamsGateway([teams_window("Chat", TODAY_ROWS, [])])
    gateway.on_press = lambda node: gateway.show(alice)

    with pytest.raises(UiTimeoutError):
        opener_for(gateway).open(BOB, for_write=True)


class ReusedHeader:
    def __init__(self) -> None:
        self.gateway = FakeTeamsGateway([])
        self.gateway.on_press = self.press
        self.open = ALICE
        self.reported = ALICE
        self.gateway.show(self.render())

    def press(self, node: Node) -> None:
        self.open = str(node.handle)
        self.gateway.show(self.render())

    def renew(self) -> None:
        self.reported = self.open
        self.gateway.show(self.render())

    def render(self) -> Node:
        window, name = {
            BOB: (bob_open(), "Bob Sample"),
            ALICE: (alice_open(), "Alice Example"),
            SAM: (sam_open(), "Sam Alpha"),
        }[self.open]
        kids = [
            chat_header(self.reported, [name], name) if kid.dom_id.startswith("chat-h") else kid
            for kid in window.children
        ]
        return replace(window, children=tuple(kids))

    def opener(self) -> ChatOpener:
        waiter = fake_waiter()
        chats = ChatService(self.gateway, lambda: TODAY, waiter)
        return ChatOpener(self.gateway, chats, waiter, self.renew)


def test_a_reused_header_that_still_names_the_old_chat_does_not_block_the_opening() -> None:
    teams = ReusedHeader()

    opened = teams.opener().open(BOB, for_write=False)

    assert open_thread_id(opened.root) == BOB
    assert teams.gateway.pressed == [BOB]


def test_a_header_id_that_matches_by_accident_is_not_proof_of_the_open_chat() -> None:
    teams = ReusedHeader()
    identity = ThreadIdentity(teams.gateway, fake_waiter(), lambda: None)
    teams.open, teams.reported = ALICE, BOB
    teams.gateway.show(teams.render(), alice_open())

    assert identity.confirm(BOB, "Bob Sample") is None


@pytest.mark.parametrize(
    ("listed_name", "confirmed"),
    [("Bob Sample", False), ("Alice Example (External)", True), ("", True)],
)
def test_a_header_that_keeps_naming_somebody_else_never_confirms_a_personal_chat(
    listed_name: str, confirmed: bool
) -> None:
    teams = ReusedHeader()
    identity = ThreadIdentity(teams.gateway, fake_waiter(), lambda: None)
    teams.open, teams.reported = ALICE, BOB
    teams.gateway.show(teams.render())

    assert (identity.confirm(BOB, listed_name) is not None) is confirmed


def test_a_group_whose_header_lists_its_people_is_confirmed_by_its_id() -> None:
    group = "19:atlas@thread.v2"
    header = chat_header(group, ["Alice Example", "Bob Sample"], "Alice Example, Bob Sample")
    gateway = FakeTeamsGateway([Node(role="AXWindow", children=(header,))])

    identity = ThreadIdentity(gateway, fake_waiter(), lambda: None)

    assert identity.confirm(group, "Atlas team") is not None


def test_a_chat_switch_during_the_second_look_is_noticed() -> None:
    teams = ReusedHeader()
    teams.open = teams.reported = BOB
    teams.gateway.show(teams.render())
    clock = FakeClock()

    def switch_while_waiting(seconds: float) -> None:
        clock.sleep(seconds)
        teams.open = ALICE
        teams.gateway.show(teams.render())

    waiter = Waiter(clock, switch_while_waiting)
    identity = ThreadIdentity(teams.gateway, waiter, teams.renew)

    assert identity.confirm(BOB, "Bob Sample, HR") is None


def test_a_busy_chat_opens_when_its_pane_arrives_late() -> None:
    gateway = FakeTeamsGateway([alice_open()])
    waiting = Node(
        role="AXWindow",
        title="Chat | Bob Sample",
        children=(Node(role="AXGroup", children=tuple(TODAY_ROWS)),),
    )
    gateway.on_press = lambda node: gateway.show(*[waiting] * 12, bob_open())

    opened = opener_for(gateway).open(BOB, for_write=False)

    assert opened.thread_id == BOB
    assert [message.text for message in parse_messages(opened.root, UTC)] == ["hello"]


def test_a_press_that_opened_nothing_is_repeated_once_on_a_fresh_row() -> None:
    gateway = FakeTeamsGateway([alice_open()])
    presses: list[object] = []

    def press(node: Node) -> None:
        presses.append(node.handle)
        if len(presses) == 2:
            gateway.show(bob_open())

    gateway.on_press = press

    assert opener_for(gateway).open(BOB, for_write=False).thread_id == BOB
    assert presses == [BOB, BOB]
    assert gateway.close_calls == 1


def test_messages_of_the_previous_chat_are_never_taken_for_the_new_one() -> None:
    old_messages = message("1780000000000", "Alice Example", "secret", "October 1, 2026 9:00 AM")
    half_way = teams_window("Chat | Bob Sample", TODAY_ROWS, old_messages, thread=BOB)
    gateway = FakeTeamsGateway([alice_open()])
    gateway.on_press = lambda node: gateway.show(half_way, half_way, half_way, bob_open())

    opened = opener_for(gateway).open(BOB, for_write=False)

    assert [message.text for message in parse_messages(opened.root, UTC)] == ["hello"]


def test_a_chat_switch_while_the_messages_load_is_never_read_as_the_asked_chat() -> None:
    teams = ReusedHeader()
    clock = FakeClock()

    def switch_while_waiting(seconds: float) -> None:
        clock.sleep(seconds)
        teams.open = teams.reported = SAM
        teams.gateway.show(teams.render())

    waiter = Waiter(clock, switch_while_waiting)
    chats = ChatService(teams.gateway, lambda: TODAY, waiter)
    opener = ChatOpener(teams.gateway, chats, waiter, teams.renew)

    with pytest.raises(UiTimeoutError, match="nothing was read"):
        opener.open(BOB, for_write=False)


def full_after_a_moment(_row: ChatRow) -> QuietNeeded:
    return lambda _pane, _compared: 0.5


def test_a_read_ends_on_the_renewed_header_and_reads_only_the_pane_again() -> None:
    teams = ReusedHeader()

    opened = teams.opener().open_to_read(BOB, full_after_a_moment)

    assert open_thread_id(opened.root) == BOB
    assert [message.text for message in parse_messages(opened.root, UTC)] == ["hello"]
    assert teams.gateway.pressed == [BOB]


def test_a_chat_switch_while_a_read_loads_is_never_read_as_the_asked_chat() -> None:
    teams = ReusedHeader()
    clock = FakeClock()
    waiter = fake_waiter(clock)
    chats = ChatService(teams.gateway, lambda: TODAY, waiter)
    opener = ChatOpener(teams.gateway, chats, waiter, teams.renew)

    def switch() -> None:
        teams.open = SAM
        teams.gateway.show(teams.render())

    def switch_soon(_row: ChatRow) -> QuietNeeded:
        clock.alarms.append((clock() + 0.2, switch))
        return full_after_a_moment(_row)

    with pytest.raises(UiTimeoutError, match="nothing was read"):
        opener.open_to_read(BOB, switch_soon)


def test_a_chat_that_is_open_but_still_loading_is_awaited() -> None:
    clock = FakeClock()
    waiter = fake_waiter(clock)
    newest = message("1790000000000", "Bob Sample", "hello", "October 19, 2026 9:00 AM")
    earlier = message("1789000000000", "Bob Sample", "before", "October 18, 2026 9:00 AM")
    full = teams_window("Chat | Bob Sample", TODAY_ROWS, [*earlier, *newest], thread=BOB)
    gateway = FakeTeamsGateway([bob_open()])
    clock.alarms = [(0.3, lambda: gateway.show(full))]
    opener = ChatOpener(gateway, ChatService(gateway, lambda: TODAY, waiter), waiter)

    opened = opener.open_to_read(BOB, full_after_a_moment)

    assert gateway.pressed == []
    assert [message.text for message in parse_messages(opened.root, UTC)] == ["before", "hello"]


def test_a_header_that_turns_into_the_asked_chat_is_proof() -> None:
    teams = ReusedHeader()
    before = teams.render()
    teams.open = BOB
    teams.gateway.show(teams.render())
    identity = ThreadIdentity(teams.gateway, fake_waiter(), teams.renew)

    confirmed = identity.confirm_switch(before, BOB, "Bob Sample")

    assert confirmed is not None
    assert open_thread_id(confirmed) == BOB


def test_a_header_that_never_turns_or_names_somebody_else_is_no_proof() -> None:
    teams = ReusedHeader()
    before = teams.render()
    identity = ThreadIdentity(teams.gateway, fake_waiter(), teams.renew)

    assert identity.confirm_switch(before, BOB, "Bob Sample") is None
    teams.reported = BOB
    teams.gateway.show(teams.render())
    never_renewed = ThreadIdentity(teams.gateway, fake_waiter())
    assert never_renewed.confirm_switch(before, BOB, "Bob Sample") is None


def test_a_chat_left_on_another_tab_is_put_back_on_its_messages() -> None:
    tab = Node(role="AXRadioButton", dom_id="com.microsoft.chattabs.chat", handle="chat-tab")
    files = Node(
        role="AXWindow",
        title="Chat | Bob Sample",
        children=(chat_header(BOB), tab, Node(role="AXGroup", children=tuple(TODAY_ROWS))),
    )
    gateway = FakeTeamsGateway([files])
    gateway.on_press = lambda node: gateway.show(bob_open())

    opener_for(gateway).open(BOB, for_write=False)

    assert gateway.pressed == ["chat-tab"]


def test_a_chat_without_messages_still_opens() -> None:
    empty = teams_window("Chat | Bob Sample", TODAY_ROWS, [], thread=BOB)
    gateway = FakeTeamsGateway([alice_open()])
    gateway.on_press = lambda node: gateway.show(empty)

    assert opener_for(gateway).open(BOB, for_write=False).root is empty


def test_a_chat_with_the_right_title_but_no_header_is_not_confirmed() -> None:
    titled = teams_window("Chat | Bob Sample", TODAY_ROWS, [])
    gateway = FakeTeamsGateway([titled])

    with pytest.raises(UiTimeoutError):
        opener_for(gateway).open(BOB, for_write=False)


def test_find_self_looks_up_a_row_by_thread_id() -> None:
    opener = opener_for(FakeTeamsGateway([teams_window("Chat", TODAY_ROWS, [])]))

    found = opener.find_self(BOB)

    assert found is not None
    assert found.chat.name == "Bob Sample"
    assert opener.find_self("19:missing@unq.gbl.spaces") is None


def open_title(root: Node) -> str:
    return root.title
