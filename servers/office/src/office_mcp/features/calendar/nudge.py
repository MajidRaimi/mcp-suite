from __future__ import annotations

from collections.abc import Callable
from importlib import import_module
from typing import Any, Protocol

from office_mcp.shared.errors import TextEntryError
from office_mcp.shared.events import Key, Shortcut

SPACE = " "
LOST_FOCUS = "the message box lost the focus while it was being filled in; nothing was sent"


class Typist(Protocol):
    def type_character(self, pid: int, character: str) -> None: ...


class QuartzTypist:
    def __init__(self, quartz: Any) -> None:
        self._quartz = quartz

    @classmethod
    def load(cls) -> QuartzTypist:
        return cls(import_module("Quartz"))

    def type_character(self, pid: int, character: str) -> None:
        for down in (True, False):
            event = self._quartz.CGEventCreateKeyboardEvent(None, 0, down)
            self._quartz.CGEventSetFlags(event, 0)
            self._quartz.CGEventKeyboardSetUnicodeString(event, len(character), character)
            self._quartz.CGEventPostToPid(pid, event)


class FocusReader(Protocol):
    def application(self) -> object: ...

    def attribute(self, element: object, name: str, /) -> object: ...

    def same(self, first: object, second: object, /) -> bool: ...

    def require_pid(self) -> int: ...


class FocusedText(Protocol):
    def focus(self, element: object) -> None: ...

    def press_in(self, element: object, shortcut: Shortcut) -> None: ...


class TextNudge(Protocol):
    def touch(self, element: object) -> None: ...


class KeystrokeNudge:
    def __init__(self, app: FocusReader, text: FocusedText, typist: Callable[[], Typist]) -> None:
        self._app = app
        self._text = text
        self._typist = typist

    def touch(self, element: object) -> None:
        self._text.focus(element)
        focused = self._app.attribute(self._app.application(), "AXFocusedUIElement")
        if focused is None or not self._app.same(focused, element):
            raise TextEntryError(LOST_FOCUS)
        self._typist().type_character(self._app.require_pid(), SPACE)
        self._text.press_in(element, Shortcut(Key.DELETE))
