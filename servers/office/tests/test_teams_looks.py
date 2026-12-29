from __future__ import annotations

from collections.abc import Callable
from dataclasses import replace

from conftest import TODAY
from fakes.ax_backend import FakeBackend, FakeProcesses, element
from fakes.clock import FakeClock, fake_waiter
from fakes.drivers import fake_runtime
from fakes.teams_gateway import FakeTeamsGateway
from fakes.trees import TEST_PID, chat_header, chat_row, message, teams_window

from office_mcp.features.teams.chats.opener import ChatOpener
from office_mcp.features.teams.chats.service import ChatService
from office_mcp.features.teams.driver import TeamsDriver, build_teams_driver
from office_mcp.features.teams.header import open_thread_id
from office_mcp.features.teams.looks import FRESH_SECONDS, ActionLog, SharedLooks, grafted
from office_mcp.features.teams.messages.parse import message_pane, shown_message_ids
from office_mcp.features.teams.reading.factory import build_teams_reading
from office_mcp.features.teams.reading.service import BEHIND_LIST
from office_mcp.shared.ax import ENHANCED_INTERFACE
from office_mcp.shared.node import Node
from office_mcp.shared.scope import ScopeOptions
from office_mcp.shared.waiting import Waiter

ALICE = "19:alice@unq.gbl.spaces"
BOB = "19:bob@unq.gbl.spaces"
NAMES = {ALICE: "Alice Example", BOB: "Bob Sample"}
IDS = {ALICE: "1780000000000", BOB: "1790000000000"}
ROWS = [chat_row(thread, name, "hi", "10/19") for thread, name in NAMES.items()]
RESTORING = ScopeOptions(foreground=False, restore_view=True)
READ_LIMIT = 8


class StaleHeaderTeams:
    def __init__(self, shown: str = ALICE) -> None:
        self.shown = shown
        self.header = shown
        self.log = ActionLog()
        self.clock = FakeClock()
        self.waiter: Waiter = fake_waiter(self.clock)
        self.gateway = FakeTeamsGateway([self.render()], self.press)
        self.looks = SharedLooks(self.gateway, self.log, self.clock)

    def render(self) -> Node:
        name = NAMES[self.shown]
        body = message(IDS[self.shown], name, "hello", "October 19, 2026 9:00 AM")
        window = teams_window(f"Chat | {name}", ROWS, body, thread=self.shown)
        reported = NAMES[self.header]
        kids = tuple(
            chat_header(self.header, [reported], reported)
            if kid.dom_id.startswith("chat-h")
            else kid
            for kid in window.children
        )
        return replace(window, children=kids)

    def press(self, node: Node) -> None:
        self.log.changes += 1
        self.log.presses += 1
        if node.handle in NAMES:
            self.shown = str(node.handle)
        self.gateway.show(self.render())

    def driver(self) -> TeamsDriver:
        backend = FakeBackend()
        root = backend.register(TEST_PID, element("AXApplication"))
        root.on_set[ENHANCED_INTERFACE] = self._enhance(root.attributes)
        runtime = replace(
            fake_runtime(backend, FakeProcesses({"com.microsoft.teams2": TEST_PID})),
            waiter=self.waiter,
        )
        built = build_teams_driver(runtime)
        chats = ChatService(self.looks, lambda: TODAY, self.waiter)
        return replace(
            built,
            gateway=self.looks,
            chats=chats,
            opener=ChatOpener(self.looks, chats, self.waiter, built.renew),
            presses=lambda: self.log.presses,
        )

    def _enhance(self, attributes: dict[str, object]) -> Callable[[object], None]:
        def switched(value: object) -> None:
            attributes[ENHANCED_INTERFACE] = value
            self.log.changes += 1
            if value is True:
                self.header = self.shown
                self.gateway.show(self.render())

        return switched


def test_looks_are_shared_until_something_acts_or_time_passes() -> None:
    teams = StaleHeaderTeams()
    first = teams.looks.snapshot()

    assert teams.looks.snapshot() is first
    teams.log.changes += 1
    teams.looks.snapshot()
    assert teams.gateway.snapshots == 2
    teams.clock.advance(FRESH_SECONDS + 0.01)
    teams.looks.snapshot()
    assert teams.gateway.snapshots == 3


class BusyTeams(FakeTeamsGateway):
    def __init__(self, screen: Node, log: ActionLog) -> None:
        super().__init__([screen])
        self.log = log

    def snapshot(self) -> Node:
        root = super().snapshot()
        self.log.changes += 1
        return root


def test_a_look_taken_while_something_acted_is_not_shared() -> None:
    log = ActionLog()
    busy = BusyTeams(StaleHeaderTeams().render(), log)
    looks = SharedLooks(busy, log, FakeClock())

    looks.snapshot()
    looks.snapshot()

    assert busy.snapshots == 2


def test_the_real_driver_counts_only_presses_as_a_possible_change_of_view() -> None:
    backend = FakeBackend()
    backend.register(TEST_PID, element("AXApplication"))
    built = build_teams_driver(
        fake_runtime(backend, FakeProcesses({"com.microsoft.teams2": TEST_PID}))
    )

    built.renew()
    built.app.perform(element("AXRow"), "AXScrollToVisible")
    assert built.presses() == 0
    built.app.perform(element("AXRow"), "AXPress")

    assert built.presses() == 1


def test_a_read_and_the_way_back_need_few_looks_and_end_on_the_first_chat() -> None:
    teams = StaleHeaderTeams()
    driver = teams.driver()
    reading = build_teams_reading(fake_runtime(clock=teams.clock), driver)

    done = reading.read(BOB, 5, 0, keep_unread=False)

    assert [item.id for item in done.conversation.messages] == [IDS[BOB]]
    assert done.notes == (BEHIND_LIST,)
    assert teams.shown == ALICE
    assert teams.gateway.pressed == [BOB, ALICE]
    assert teams.gateway.snapshots <= READ_LIMIT


def test_a_header_seen_before_the_renewal_never_confirms_the_chat() -> None:
    teams = StaleHeaderTeams()
    driver = teams.driver()

    with driver.scope(ScopeOptions(foreground=False, restore_view=False)):
        opened = driver.opener.open(BOB, for_write=False)

    assert open_thread_id(opened.root) == BOB
    assert teams.header == BOB


def test_nothing_is_renewed_on_the_way_out_when_nothing_was_pressed() -> None:
    teams = StaleHeaderTeams()
    with teams.driver().scope(RESTORING):
        looked = teams.gateway.snapshots

    assert teams.gateway.snapshots == looked
    assert teams.gateway.pressed == []


def test_messages_that_arrive_after_the_chat_opened_are_in_the_answer() -> None:
    teams = StaleHeaderTeams(BOB)
    root = teams.render()
    pane = message_pane(root)
    assert pane is not None
    longer = replace(
        pane, children=(*pane.children, *message("1790000000001", "Bob Sample", "b", "x"))
    )

    joined = grafted(root, pane, longer)

    assert shown_message_ids(joined) == [IDS[BOB], "1790000000001"]
    assert open_thread_id(joined) == BOB
    assert grafted(root, Node(role=""), longer) is root
