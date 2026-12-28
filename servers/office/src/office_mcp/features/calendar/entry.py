from __future__ import annotations

from collections.abc import Callable
from contextlib import AbstractContextManager
from dataclasses import replace

from office_mcp.features.calendar.forms import PageCloser, refuse_unfinished_work
from office_mcp.features.calendar.gateway import CalendarScope, CalendarScopeFactory
from office_mcp.features.teams.ax import find_popup
from office_mcp.features.teams.driver import TeamsDriver
from office_mcp.features.teams.gateway import TeamsGateway
from office_mcp.shared.events import Shortcut
from office_mcp.shared.node import Node
from office_mcp.shared.scope import ScopeOptions
from office_mcp.shared.waiting import Waiter

FRESH_SECONDS = 0.25


class CarefulTeams:
    def __init__(self, teams: TeamsGateway, waiter: Waiter) -> None:
        self._teams = teams
        self._clock = waiter.clock
        self._closer = PageCloser(self, waiter)
        self._latest: tuple[float, Node] | None = None

    def snapshot(self) -> Node:
        if self._latest is not None and self._clock() - self._latest[0] <= FRESH_SECONDS:
            return self._latest[1]
        root = self._teams.snapshot()
        self._latest = (self._clock(), root)
        return root

    def look(self, node: Node) -> Node:
        return self._teams.look(node)

    def press(self, node: Node) -> None:
        self._act(lambda: self._teams.press(node))

    def scroll_into_view(self, node: Node) -> None:
        self._act(lambda: self._teams.scroll_into_view(node))

    def focus(self, node: Node) -> None:
        self._act(lambda: self._teams.focus(node))

    def set_value(self, node: Node, text: str) -> None:
        self._act(lambda: self._teams.set_value(node, text))

    def show_menu(self, node: Node) -> Node:
        return self._act(lambda: self._teams.show_menu(node))

    def press_key(self, shortcut: Shortcut) -> None:
        self._act(lambda: self._teams.press_key(shortcut))

    def close_popups(self) -> int:
        refuse_unfinished_work(self.snapshot())
        closed = int(self._closer.close())
        if find_popup(self.snapshot()) is None:
            return closed
        return closed + self._act(self._teams.close_popups)

    def element(self, node: Node) -> object:
        return self._teams.element(node)

    def expanded(self, node: Node) -> bool | None:
        return self._teams.expanded(node)

    def pressable(self, node: Node) -> bool:
        return self._teams.pressable(node)

    def _act[T](self, action: Callable[[], T]) -> T:
        self._latest = None
        try:
            return action()
        finally:
            self._latest = None


def calendar_scope(teams: TeamsDriver) -> CalendarScopeFactory:
    def enter(options: ScopeOptions) -> AbstractContextManager[CalendarScope]:
        careful = CarefulTeams(teams.gateway, teams.waiter)
        return replace(teams, gateway=careful).scope(options)

    return enter
