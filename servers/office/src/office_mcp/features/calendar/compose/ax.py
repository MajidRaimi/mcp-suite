from __future__ import annotations

from contextlib import suppress
from importlib import import_module
from typing import Any

from office_mcp.features.calendar.ax import repeats_table_rows
from office_mcp.features.calendar.compose.gateway import Typist
from office_mcp.features.calendar.compose.page import (
    MENU_ITEM,
    PAGE_TITLE,
    POPUP,
    WEB_AREA,
    find_page,
    folded,
)
from office_mcp.features.teams.gateway import TeamsGateway
from office_mcp.shared.ax import AxApp
from office_mcp.shared.errors import (
    ElementNotFoundError,
    ForbiddenActionError,
    OfficeError,
    TextEntryError,
)
from office_mcp.shared.events import InputEvents, Key, Modifier, Shortcut
from office_mcp.shared.node import Node
from office_mcp.shared.pasteboard import PLAIN_TEXT_TYPE, Pasteboard, preserved
from office_mcp.shared.text_input import TextWriter
from office_mcp.shared.waiting import Waiter

SELECT_ALL = Shortcut(Key.A, Modifier.COMMAND)
COPY = Shortcut(Key.C, Modifier.COMMAND)
COLLAPSE = Shortcut(Key.RIGHT)
ESCAPE = Shortcut(Key.ESCAPE)
COPY_WAIT = 3.0
COPY_MARK = "office-mcp is reading the attendee list"
KEY_GAP = 0.02
FOCUS_TRIES = 12
FOCUS_LOOK = 0.15
NO_PAGE = "the Teams calendar page is not open"
LOST_FOCUS = "the attendee box lost keyboard focus while typing, so typing stopped"
MENU_CHOICES = frozenset({"tentative"})
NEVER_PRESSED = frozenset(
    {
        "send",
        "send update",
        "save",
        "save as draft",
        "cancel",
        "delete",
        "accept",
        "decline",
        "tentative",
        "follow",
        "join",
        "join with an id",
        "meet now",
        "chat",
        "chat with participants",
        "rsvp with note",
        "propose new time",
        "duplicate event",
        "share",
        "open in new window",
    }
)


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


class AxFormGateway:
    def __init__(
        self,
        app: AxApp,
        teams: TeamsGateway,
        text: TextWriter,
        events: InputEvents,
        typist: Typist,
        pasteboard: Pasteboard,
        waiter: Waiter,
    ) -> None:
        self._app = app
        self._teams = teams
        self._text = text
        self._events = events
        self._typist = typist
        self._pasteboard = pasteboard
        self._waiter = waiter
        self._page: object | None = None

    def forget_page(self) -> None:
        self._page = None

    def page(self) -> Node:
        if self._page is not None and self._is_page(self._page):
            page = self._app.snapshot(self._page, prune=repeats_table_rows)
            if page.children:
                return page
        self._page = None
        found = find_page(self._teams.snapshot())
        if found is None or found.handle is None:
            raise ElementNotFoundError(NO_PAGE)
        self._page = found.handle
        return found

    def press(self, node: Node) -> None:
        if folded(node) in NEVER_PRESSED and not self._is_choice(node):
            raise ForbiddenActionError(f"office-mcp does not press {node.label()[:60]!r} here")
        self._app.perform(self._handle(node), "AXPress", node.label())

    def commit(self, node: Node, allowed: frozenset[str]) -> None:
        if folded(node) not in allowed:
            raise ForbiddenActionError(f"{node.label()[:60]!r} is not the expected final button")
        self._app.perform(self._handle(node), "AXPress", node.label())

    def open_menu(self, node: Node) -> None:
        self._app.perform(self._handle(node), "AXShowMenu", node.label())

    def set_text(self, node: Node, text: str) -> None:
        self._text.set_value(self._handle(node), text)

    def focus(self, node: Node) -> None:
        element = self._handle(node)
        self._ask_for_focus(element)
        self._text.focus(element)

    def press_in(self, node: Node, shortcut: Shortcut) -> None:
        element = self._handle(node)
        self._ask_for_focus(element)
        self._text.press_in(element, shortcut)

    def escape(self, node: Node | None) -> None:
        if node is not None:
            with suppress(OfficeError):
                self._text.focus(self._handle(node))
        self._teams.press_key(ESCAPE)

    def type_in(self, node: Node, text: str) -> None:
        element = self._handle(node)
        self._text.focus(element)
        pid = self._app.require_pid()
        for character in text:
            if not self._focused(element):
                raise TextEntryError(LOST_FOCUS)
            self._typist.type_character(pid, character)
            self._waiter.sleep(KEY_GAP)

    def copy_all(self, node: Node) -> str:
        element = self._handle(node)
        self._text.focus(element)
        pid = self._app.require_pid()
        with preserved(self._pasteboard):
            self._pasteboard.write_transient_text(COPY_MARK)
            for shortcut in (SELECT_ALL, COPY):
                if not self._focused(element):
                    raise TextEntryError(LOST_FOCUS)
                self._events.press(pid, shortcut)
            copied = self._waiter.until(self._copied, COPY_WAIT)
            if self._focused(element):
                self._events.press(pid, COLLAPSE)
        return copied or ""

    def _copied(self) -> str | None:
        items = self._pasteboard.snapshot().items
        data = items[0].get(PLAIN_TEXT_TYPE) if items else None
        text = data.decode("utf-8", "replace") if data is not None else ""
        return None if text in ("", COPY_MARK) else text

    def _ask_for_focus(self, element: object) -> None:
        for _ in range(FOCUS_TRIES):
            with suppress(OfficeError):
                self._app.set_attribute(element, "AXFocused", True)
            if self._waiter.until(lambda: self._focused(element), FOCUS_LOOK):
                return

    def _focused(self, element: object) -> bool:
        focused = self._app.attribute(self._app.application(), "AXFocusedUIElement")
        return focused is not None and self._app.same(focused, element)

    @staticmethod
    def _is_choice(node: Node) -> bool:
        return node.role in (MENU_ITEM, POPUP) and folded(node) in MENU_CHOICES

    def _is_page(self, element: object) -> bool:
        return self._app.text(element, "AXRole") == WEB_AREA and (
            PAGE_TITLE.match(self._app.text(element, "AXTitle")) is not None
        )

    def _handle(self, node: Node) -> object:
        if node.handle is None:
            raise ElementNotFoundError("cannot act on an event form element without a handle")
        return node.handle
