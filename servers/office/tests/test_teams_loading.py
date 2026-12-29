from __future__ import annotations

from dataclasses import dataclass, field
from functools import partial

import pytest
from fakes.clock import FakeClock, fake_waiter
from fakes.teams_gateway import FakeTeamsGateway
from fakes.trees import chat_header, message, teams_window

from office_mcp.features.teams.loading import (
    FILL_WAIT,
    UNSURE_QUIET_SECONDS,
    Compared,
    PaneLoading,
    unsure_quiet,
)
from office_mcp.features.teams.messages.parse import message_pane, shown_message_ids
from office_mcp.shared.errors import UiTimeoutError
from office_mcp.shared.node import Node

PLACE = "19:bob@unq.gbl.spaces"
NOTHING: frozenset[str] = frozenset()
FIRST, SECOND, THIRD = ("1790000000000", "1790000001000", "1790000002000")
QUIET = {
    Compared.UNKNOWN: 0.7,
    Compared.LESS_THAN_BEFORE: 2.0,
    Compared.ALL_SEEN_BEFORE: 0.4,
}


def pane_with(*ids: str) -> Node:
    kids = [node for item in ids for node in message(item, "Bob Sample", "hello", "9:00 AM")]
    pane = message_pane(teams_window("Chat | Bob Sample", [], kids))
    assert pane is not None
    return pane


def by_memory(_pane: Node, compared: Compared) -> float:
    return QUIET[compared]


@dataclass
class ArrivingPane:
    clock: FakeClock = field(default_factory=FakeClock)
    gateway: FakeTeamsGateway = field(default_factory=lambda: FakeTeamsGateway([]))

    def __post_init__(self) -> None:
        self.loading = PaneLoading(self.gateway, fake_waiter(self.clock), self.count)

    def count(self, _pane: Node) -> int:
        return len(self.gateway.screens[0].children)

    def load(
        self, *arrivals: tuple[float, tuple[str, ...]], stale: frozenset[str] = NOTHING
    ) -> Node:
        started = self.clock()
        panes = [(at, pane_with(*ids)) for at, ids in arrivals]
        self.gateway.show(panes[0][1])
        self.clock.alarms = [
            (started + at, partial(self.gateway.show, pane)) for at, pane in panes[1:]
        ]
        shown = self.loading.filled(PLACE, panes[0][1], stale, by_memory)
        self.took = self.clock() - started
        return shown


def test_messages_that_arrive_in_parts_are_all_awaited() -> None:
    pane = ArrivingPane()

    shown = pane.load((0, (THIRD,)), (0.5, (SECOND, THIRD)), (1.0, (FIRST, SECOND, THIRD)))

    assert shown_message_ids(shown) == [FIRST, SECOND, THIRD]
    assert pane.took == pytest.approx(1.7, abs=0.15)


def test_a_pane_that_once_held_more_is_given_more_time() -> None:
    pane = ArrivingPane()
    pane.load((0, (FIRST, SECOND, THIRD)))

    shown = pane.load((0, (THIRD,)), (1.6, (FIRST, SECOND, THIRD)))

    assert shown_message_ids(shown) == [FIRST, SECOND, THIRD]


def test_a_pane_that_holds_all_it_ever_held_needs_less_time() -> None:
    pane = ArrivingPane()
    pane.load((0, (SECOND, THIRD)))

    pane.load((0, (FIRST, SECOND, THIRD)))

    assert pane.took == pytest.approx(0.4, abs=0.1)


def test_a_pane_that_stays_smaller_is_not_expected_to_grow_the_next_time() -> None:
    pane = ArrivingPane()
    pane.load((0, (FIRST, SECOND)))
    pane.load((0, (SECOND,)))
    slow = pane.took

    pane.load((0, (SECOND,)))

    assert slow == pytest.approx(2.0, abs=0.1)
    assert pane.took == pytest.approx(0.7, abs=0.1)


def test_messages_of_the_chat_before_are_never_the_end_of_the_wait() -> None:
    pane = ArrivingPane()

    shown = pane.load((0, (FIRST,)), (3.0, (SECOND, THIRD)), stale=frozenset({FIRST}))

    assert shown_message_ids(shown) == [SECOND, THIRD]


def test_an_unknown_pane_waits_longer_when_it_is_empty() -> None:
    assert unsure_quiet(pane_with(FIRST), Compared.UNKNOWN) == UNSURE_QUIET_SECONDS
    assert unsure_quiet(pane_with(), Compared.UNKNOWN) == FILL_WAIT


def test_a_pane_that_never_stops_growing_ends_with_the_time_limit() -> None:
    pane = ArrivingPane()
    ids = [str(1790000000000 + number) for number in range(40)]

    pane.load(*((number * 0.3, tuple(ids[: number + 1])) for number in range(40)))

    assert pane.took == pytest.approx(FILL_WAIT, abs=0.2)


def test_the_switch_ends_as_soon_as_the_header_shows_another_name() -> None:
    clock = FakeClock()
    before = Node(role="AXWindow", children=(chat_header(PLACE, name="Alice Example"),))
    after = Node(role="AXWindow", children=(chat_header(PLACE, name="Bob Sample"),))
    gateway = FakeTeamsGateway([before])
    clock.alarms = [(0.3, lambda: gateway.show(after))]

    PaneLoading(gateway, fake_waiter(clock), lambda _pane: 0).await_switch(before)

    assert clock() == pytest.approx(0.3, abs=0.05)


def test_a_pane_that_goes_away_ends_the_wait() -> None:
    clock = FakeClock()
    gateway = FakeTeamsGateway([Node(role="AXWindow", title="Calendar")])
    loading = PaneLoading(gateway, fake_waiter(clock), lambda _: 0)

    with pytest.raises(UiTimeoutError, match="nothing was read"):
        loading.filled(PLACE, pane_with(FIRST), NOTHING, by_memory)

    assert clock() <= FILL_WAIT + 0.5


def test_a_pane_that_never_rests_is_returned_at_the_deadline() -> None:
    clock = FakeClock()
    gateway = FakeTeamsGateway([pane_with(FIRST)])

    def always_more(_pane: Node) -> int:
        clock.sleep(0.2)
        return 99

    loading = PaneLoading(gateway, fake_waiter(clock), always_more)

    assert shown_message_ids(loading.filled(PLACE, pane_with(FIRST), NOTHING, by_memory)) == [FIRST]
