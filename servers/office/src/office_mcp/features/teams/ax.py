from __future__ import annotations

from collections.abc import Iterator
from contextlib import suppress

from office_mcp.features.teams.rail import TeamsApp, rail_button
from office_mcp.features.teams.whole_tree import WholeTrees
from office_mcp.shared.ax import MENU_OPEN_CODES, AxApp, as_bool, as_sequence
from office_mcp.shared.errors import ElementNotFoundError, MenuStuckError, OfficeError
from office_mcp.shared.events import InputEvents, Key, Shortcut
from office_mcp.shared.menus import ITEM_ROLES
from office_mcp.shared.node import Node
from office_mcp.shared.waiting import Waiter

TEAMS_BUNDLE = "com.microsoft.teams2"
TEAMS_APP_NAME = "Microsoft Teams"
STANDARD_WINDOW = "AXStandardWindow"
MENU_ROLE = "AXMenu"
DIALOG = "AXApplicationDialog"
MAIN_TITLE_MARK = " | "
PRESS = "AXPress"
EXPANDED = "AXExpanded"
MENU_WAIT = 3.0
CLOSE_WAIT = 1.5
KEYBOARD_WAIT = 2.0
MAX_POPUP_ROUNDS = 5
ESCAPE = Shortcut(Key.ESCAPE)
KEYBOARD_ELSEWHERE = (
    "the keyboard is not in the main Teams window (another Teams window may be in front), so no "
    "key was pressed"
)
PERSISTENT_PANEL_PREFIXES = ("calv2-sf-tracking-view",)


def is_popup(node: Node) -> bool:
    return node.role in (MENU_ROLE, DIALOG) or node.subrole == DIALOG


def outside_panels(node: Node) -> Iterator[Node]:
    if node.dom_id.startswith(PERSISTENT_PANEL_PREFIXES):
        return
    yield node
    for child in node.children:
        yield from outside_panels(child)


def find_popup(root: Node) -> Node | None:
    return next((node for node in outside_panels(root) if is_popup(node)), None)


def find_menu(root: Node) -> Node | None:
    return root.find(lambda node: node.role == MENU_ROLE)


class AxTeams:
    def __init__(
        self,
        app: AxApp,
        events: InputEvents,
        waiter: Waiter,
        trees: WholeTrees | None = None,
    ) -> None:
        self._app = app
        self._events = events
        self._waiter = waiter
        self._trees = trees if trees is not None else WholeTrees(app, None)
        self._main: object | None = None

    def snapshot(self) -> Node:
        self._app.require_trust()
        windows = self._standard_windows()
        if len(windows) < 2:
            self._main = self._app.window_or_launch(self._is_standard)
            return self._trees.build(self._main)
        return self._main_window(windows)

    def look(self, node: Node) -> Node:
        return self._trees.build(self.element(node))

    def child_count(self, node: Node) -> int:
        return len(list(as_sequence(self._app.attribute(self.element(node), "AXChildren"))))

    def press(self, node: Node) -> None:
        self._app.perform(self.element(node), PRESS, node.label())

    def scroll_into_view(self, node: Node) -> None:
        self._app.perform(self.element(node), "AXScrollToVisible", node.label())

    def focus(self, node: Node) -> None:
        self._app.set_attribute(self.element(node), "AXFocused", True)

    def set_value(self, node: Node, text: str) -> None:
        self._app.set_attribute(self.element(node), "AXValue", text)

    def show_menu(self, node: Node) -> Node:
        self._app.perform(self.element(node), "AXShowMenu", node.label(), tolerate=MENU_OPEN_CODES)
        return self._waiter.require(
            lambda: find_menu(self.snapshot()),
            lambda: ElementNotFoundError(f"no menu opened for {node.label()[:60]!r} in Teams"),
            MENU_WAIT,
        )

    def close_popups(self) -> int:
        closed = 0
        for _ in range(MAX_POPUP_ROUNDS):
            popup = find_popup(self.snapshot())
            if popup is None:
                return closed
            self._escape(popup)
            if self._wait_closed(popup):
                closed += 1
        if find_popup(self.snapshot()) is not None:
            raise MenuStuckError("a Teams menu or dialog did not close")
        return closed

    def press_key(self, shortcut: Shortcut) -> None:
        self._require_keyboard()
        self._events.press(self._app.require_pid(), shortcut)

    def element(self, node: Node) -> object:
        if node.handle is None:
            raise ElementNotFoundError("cannot act on a Teams element without a handle")
        return node.handle

    def expanded(self, node: Node) -> bool | None:
        return as_bool(self._app.attribute(self.element(node), EXPANDED))

    def pressable(self, node: Node) -> bool:
        return PRESS in self._app.actions(self.element(node))

    def _require_keyboard(self) -> None:
        if self._main is None:
            self.snapshot()
        window = self._main
        if window is None:
            raise MenuStuckError(KEYBOARD_ELSEWHERE)
        if self._has_keyboard(window):
            return
        with suppress(OfficeError):
            self._app.set_attribute(window, "AXMain", True)
            self._app.perform(window, "AXRaise", "main window", tolerate=MENU_OPEN_CODES)
        if self._waiter.until(lambda: self._has_keyboard(window), KEYBOARD_WAIT) is None:
            raise MenuStuckError(KEYBOARD_ELSEWHERE)

    def _has_keyboard(self, window: object) -> bool:
        focused = self._app.attribute(self._app.application(), "AXFocusedWindow")
        return focused is not None and self._app.same(focused, window)

    def _escape(self, popup: Node) -> None:
        target = popup.find(lambda node: node is not popup and node.role in ITEM_ROLES) or popup
        with suppress(OfficeError):
            self.focus(target)
        self.press_key(ESCAPE)

    def _wait_closed(self, popup: Node) -> bool:
        return bool(self._waiter.until(lambda: self._gone(popup), CLOSE_WAIT))

    def _gone(self, popup: Node) -> bool:
        return popup.handle is None or self._app.attribute(popup.handle, "AXRole") is None

    def _is_standard(self, window: object) -> bool:
        return self._app.text(window, "AXSubrole") == STANDARD_WINDOW

    def _standard_windows(self) -> list[object]:
        return [window for window in self._app.windows() if self._is_standard(window)]

    def _main_window(self, windows: list[object]) -> Node:
        roots: list[Node] = []
        for window in sorted(windows, key=self._unlikely_main):
            root = self._trees.build(window)
            if rail_button(root, TeamsApp.CHAT) is not None:
                self._main = window
                return root
            roots.append(root)
        self._main = None
        return roots[0]

    def _unlikely_main(self, window: object) -> int:
        if self._main is not None and self._app.same(self._main, window):
            return 0
        return 1 if MAIN_TITLE_MARK in self._app.text(window, "AXTitle") else 2
