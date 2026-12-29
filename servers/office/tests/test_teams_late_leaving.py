from __future__ import annotations

from collections.abc import Callable

import pytest
from fakes.drivers import fake_runtime, teams_rig
from fakes.p6_chats import ALICE, UnreadDesk
from fakes.teams_gateway import FakeTeamsGateway

from office_mcp.features.teams.chats.listing import ChatQuery
from office_mcp.features.teams.reading.factory import build_teams_reading
from office_mcp.features.teams.reading.service import TeamsReadingService
from office_mcp.shared.errors import OfficeError
from office_mcp.shared.node import Node


class Later:
    def __init__(self) -> None:
        self.waiting: list[Callable[[], None]] = []

    def __call__(self, finish: Callable[[], None]) -> None:
        self.waiting.append(finish)

    def run(self) -> None:
        while self.waiting:
            self.waiting.pop()()


def desk_and_reading(later: Later) -> tuple[UnreadDesk, FakeTeamsGateway, TeamsReadingService]:
    gateway = FakeTeamsGateway([])
    desk = UnreadDesk(gateway)
    return desk, gateway, build_teams_reading(fake_runtime(), teams_rig(gateway).driver, later)


def test_the_answer_is_ready_before_teams_goes_back_to_its_chat() -> None:
    later = Later()
    desk, _gateway, reading = desk_and_reading(later)

    done = reading.read("omar", 5, 0, keep_unread=False)

    assert len(done.conversation.messages) == 3
    assert desk.open != ALICE
    later.run()
    assert desk.open == ALICE


def test_a_way_back_that_failed_is_told_with_the_next_answer_and_only_once() -> None:
    later = Later()
    desk, gateway, reading = desk_and_reading(later)

    def stuck(node: Node) -> None:
        if node.handle != ALICE:
            desk.press(node)

    gateway.on_press = stuck
    first = reading.read("omar", 5, 0, keep_unread=False)
    later.run()
    gateway.on_press = desk.press
    with pytest.raises(OfficeError):
        reading.read("nobody of this name", 5, 0, keep_unread=False)
    second = reading.list_chats(ChatQuery())
    later.run()
    third = reading.list_chats(ChatQuery())

    assert first.notes == ()
    assert len(second.notes) == 1
    assert "after the last Teams answer" in second.notes[0]
    assert "restore the Teams view failed" in second.notes[0]
    assert third.notes == ()


def test_work_that_failed_puts_teams_back_at_once() -> None:
    later = Later()
    desk, _gateway, reading = desk_and_reading(later)

    with pytest.raises(OfficeError):
        reading.read("nobody of this name", 5, 0, keep_unread=False)

    assert later.waiting == []
    assert desk.open == ALICE
