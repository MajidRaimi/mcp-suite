from __future__ import annotations

from collections.abc import Callable
from contextlib import suppress

from office_mcp.features.outlook.driver import OutlookDriver
from office_mcp.features.outlook.settings.errors import (
    ALREADY_OPEN,
    SettingsWindowOpenError,
    not_loaded,
)
from office_mcp.features.outlook.settings.pages import DIRECT_MENUS, SETTINGS_MENU, Page
from office_mcp.shared.ax import as_sequence
from office_mcp.shared.errors import CleanupError, ElementNotFoundError, OfficeError
from office_mcp.shared.events import Key, Shortcut
from office_mcp.shared.node import Node
from office_mcp.shared.tree import find, find_all

WINDOW_ID = "SettingsIdentifier"
SIDEBAR = "Sidebar"
SPLITTER = "AXSplitter"
CLOSE_BUTTON = "AXCloseButton"
OPEN_SECONDS = 12.0
CLOSE_SECONDS = 5.0
DIRECT_SECONDS = 3.0
SPLIT_DEPTH = 6
SIDEBAR_DEPTH = 6
ROW_DEPTH = 5


class AxSettingsWindow:
    def __init__(self, driver: OutlookDriver) -> None:
        self._driver = driver
        self._app = driver.app

    def require_closed(self) -> None:
        if self._window() is not None:
            raise SettingsWindowOpenError(ALREADY_OPEN)

    def open(self, page: Page) -> None:
        self._driver.menus.press(DIRECT_MENUS.get(page, SETTINGS_MENU))
        self.require(self._window, lambda: not_loaded(page, "no settings window"), OPEN_SECONDS)
        if not self.until(
            lambda: self._shows(page) or None, DIRECT_SECONDS if page in DIRECT_MENUS else 0.0
        ):
            self._pick(page)
        self.require(
            lambda: self._shows(page) or None,
            lambda: not_loaded(page, "another page stayed in front"),
            OPEN_SECONDS,
        )

    def close(self) -> None:
        window = self._window()
        if window is None:
            return
        button = next(
            (
                child
                for child in as_sequence(self._app.attribute(window, "AXChildren"))
                if self._app.text(child, "AXSubrole") == CLOSE_BUTTON
            ),
            None,
        )
        if button is not None:
            with suppress(OfficeError):
                self._app.perform(button, "AXPress", "close the settings window")
        if not self.until(lambda: self._window() is None or None, CLOSE_SECONDS):
            raise CleanupError("the Outlook settings window stayed open; close it on the Mac")

    def content(self, page: Page) -> Node | None:
        window = self._window()
        if window is None or not self._shows(page):
            return None
        split = find(self._app, window, lambda e: self._role(e) == "AXSplitGroup", SPLIT_DEPTH)
        parts = as_sequence(self._app.attribute(split, "AXChildren")) if split is not None else ()
        after = False
        for part in parts:
            if after:
                return self._app.snapshot(part)
            after = self._role(part) == SPLITTER
        return None

    def press(self, node: Node) -> None:
        self._app.perform(self._handle(node), "AXPress", node.label() or node.role)

    def select(self, node: Node) -> None:
        self._app.set_attribute(self._handle(node), "AXSelected", True)

    def options(self, popup: Node) -> tuple[str, ...]:
        menu = self._driver.popups.open(self._handle(popup), "AXPress")
        try:
            return tuple(node.title for node in menu.walk() if node.role == "AXMenuItem")
        finally:
            self._driver.popups.close(menu)

    def choose(self, popup: Node, option: str) -> None:
        menu = self._driver.popups.open(self._handle(popup), "AXPress")
        try:
            self._driver.popups.choose(menu, (option,))
        finally:
            self._driver.popups.close(menu)

    def placeholder(self, node: Node) -> str:
        return self._app.text(self._handle(node), "AXPlaceholderValue")

    def type_text(self, field: Node, text: str) -> None:
        self._driver.text.write(self._handle(field), text)

    def set_text(self, field: Node, text: str) -> None:
        self._driver.text.set_value(self._handle(field), text)

    def confirm(self, field: Node) -> None:
        self._driver.text.press_in(self._handle(field), Shortcut(Key.RETURN))

    def until[T](self, ready: Callable[[], T | None], seconds: float) -> T | None:
        return self._driver.waiter.until(ready, seconds)

    def require[T](
        self, ready: Callable[[], T | None], failure: Callable[[], OfficeError], seconds: float
    ) -> T:
        return self._driver.waiter.require(ready, failure, seconds)

    def _pick(self, page: Page) -> None:
        row = self.require(
            lambda: self._sidebar_row(page), lambda: not_loaded(page, "not listed"), OPEN_SECONDS
        )
        with suppress(OfficeError):
            self._app.set_attribute(row, "AXSelected", True)

    def _sidebar_row(self, page: Page) -> object | None:
        window = self._window()
        if window is None:
            return None
        rows = find_all(self._app, window, self._is_sidebar, SIDEBAR_DEPTH, prune=self._is_content)
        for sidebar in rows:
            for row in as_sequence(self._app.attribute(sidebar, "AXChildren")):
                if find(self._app, row, lambda e: self._is_name(e, page), ROW_DEPTH) is not None:
                    found: object = row
                    return found
        return None

    def _is_sidebar(self, element: object) -> bool:
        return (
            self._role(element) == "AXOutline"
            and self._app.text(element, "AXDescription") == SIDEBAR
        )

    def _is_content(self, element: object) -> bool:
        return self._role(element) in {"AXOutline", "AXWebArea", "AXTable"}

    def _is_name(self, element: object, page: Page) -> bool:
        return self._role(element) == "AXStaticText" and self._app.text(element, "AXValue") == page

    def _shows(self, page: Page) -> bool:
        window = self._window()
        return window is not None and self._app.text(window, "AXTitle") == page

    def _window(self) -> object | None:
        return next(
            (
                window
                for window in self._app.windows()
                if self._app.text(window, "AXIdentifier") == WINDOW_ID
            ),
            None,
        )

    def _role(self, element: object) -> str:
        return self._app.text(element, "AXRole")

    def _handle(self, node: Node) -> object:
        if node.handle is None:
            raise ElementNotFoundError(f"{node.label() or node.role} has no element")
        return node.handle
