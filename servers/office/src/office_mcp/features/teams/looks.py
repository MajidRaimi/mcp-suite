from __future__ import annotations

from collections.abc import Callable, Sequence
from dataclasses import dataclass, replace

from office_mcp.features.teams.ax import PRESS, find_popup
from office_mcp.features.teams.gateway import TeamsGateway
from office_mcp.shared.ax import AxBackend
from office_mcp.shared.events import InputEvents, Shortcut
from office_mcp.shared.node import Node

FRESH_SECONDS = 0.25


@dataclass
class ActionLog:
    changes: int = 0
    presses: int = 0


class LoggedBackend:
    def __init__(self, inner: AxBackend, log: ActionLog) -> None:
        self._inner = inner
        self._log = log

    def is_trusted(self) -> bool:
        return self._inner.is_trusted()

    def application(self, pid: int) -> object:
        return self._inner.application(pid)

    def copy(self, element: object, name: str) -> tuple[int, object]:
        return self._inner.copy(element, name)

    def copy_many(
        self, element: object, names: Sequence[str]
    ) -> tuple[int, Sequence[object] | None]:
        return self._inner.copy_many(element, names)

    def set(self, element: object, name: str, value: object) -> int:
        self._log.changes += 1
        return self._inner.set(element, name, value)

    def perform(self, element: object, action: str) -> int:
        self._log.changes += 1
        if action == PRESS:
            self._log.presses += 1
        return self._inner.perform(element, action)

    def action_names(self, element: object) -> tuple[str, ...]:
        return self._inner.action_names(element)

    def same(self, first: object, second: object) -> bool:
        return self._inner.same(first, second)

    def range_value(self, location: int, length: int) -> object:
        return self._inner.range_value(location, length)


class LoggedEvents:
    def __init__(self, inner: InputEvents, log: ActionLog) -> None:
        self._inner = inner
        self._log = log

    def press(self, pid: int, shortcut: Shortcut) -> None:
        self._log.changes += 1
        self._inner.press(pid, shortcut)

    def click(self, pid: int, point: tuple[float, float]) -> None:
        self._log.changes += 1
        self._log.presses += 1
        self._inner.click(pid, point)


@dataclass(frozen=True)
class Look:
    root: Node
    changes: int
    taken_at: float


class SharedLooks:
    def __init__(self, inner: TeamsGateway, log: ActionLog, clock: Callable[[], float]) -> None:
        self._inner = inner
        self._log = log
        self._clock = clock
        self._latest: Look | None = None

    def snapshot(self) -> Node:
        latest = self._latest
        if latest is not None and self._current(latest):
            return latest.root
        self._latest = None
        changes = self._log.changes
        root = self._inner.snapshot()
        self._latest = Look(root, changes, self._clock())
        return root

    def look(self, node: Node) -> Node:
        return self._inner.look(node)

    def press(self, node: Node) -> None:
        self._inner.press(node)

    def scroll_into_view(self, node: Node) -> None:
        self._inner.scroll_into_view(node)

    def focus(self, node: Node) -> None:
        self._inner.focus(node)

    def set_value(self, node: Node, text: str) -> None:
        self._inner.set_value(node, text)

    def show_menu(self, node: Node) -> Node:
        return self._inner.show_menu(node)

    def close_popups(self) -> int:
        return 0 if find_popup(self.snapshot()) is None else self._inner.close_popups()

    def press_key(self, shortcut: Shortcut) -> None:
        self._inner.press_key(shortcut)

    def element(self, node: Node) -> object:
        return self._inner.element(node)

    def expanded(self, node: Node) -> bool | None:
        return self._inner.expanded(node)

    def pressable(self, node: Node) -> bool:
        return self._inner.pressable(node)

    def _current(self, latest: Look) -> bool:
        age = self._clock() - latest.taken_at
        return latest.changes == self._log.changes and age <= FRESH_SECONDS


def grafted(root: Node, old: Node, new: Node) -> Node:
    if root is old:
        return new
    children = tuple(grafted(child, old, new) for child in root.children)
    same = all(now is before for now, before in zip(children, root.children, strict=True))
    return root if same else replace(root, children=children)
