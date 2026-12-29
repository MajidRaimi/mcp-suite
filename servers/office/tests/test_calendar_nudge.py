from __future__ import annotations

import pytest

from office_mcp.features.calendar.nudge import KeystrokeNudge
from office_mcp.shared.errors import TextEntryError
from office_mcp.shared.events import Key, Shortcut


class OneBox:
    def __init__(self, focused: object) -> None:
        self.focused = focused
        self.log: list[object] = []

    def application(self) -> object:
        return "app"

    def attribute(self, _element: object, _name: str) -> object:
        return self.focused

    def same(self, first: object, second: object) -> bool:
        return first == second

    def require_pid(self) -> int:
        return 7

    def focus(self, element: object) -> None:
        self.log.append(("focus", element))

    def press_in(self, element: object, shortcut: Shortcut) -> None:
        self.log.append((element, shortcut))

    def type_character(self, pid: int, character: str) -> None:
        self.log.append((pid, character))


def test_a_space_is_typed_and_removed_in_the_focused_box() -> None:
    box = OneBox("note")

    KeystrokeNudge(box, box, lambda: box).touch("note")

    assert box.log == [("focus", "note"), (7, " "), ("note", Shortcut(Key.DELETE))]


def test_nothing_is_typed_when_the_focus_is_elsewhere() -> None:
    box = OneBox("chat")

    with pytest.raises(TextEntryError, match="nothing was sent"):
        KeystrokeNudge(box, box, lambda: box).touch("note")

    assert box.log == [("focus", "note")]
