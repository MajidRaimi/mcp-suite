from __future__ import annotations

from collections.abc import Callable

from office_mcp.shared.ax import AxApp, as_bool
from office_mcp.shared.errors import ActionNotVerifiedError
from office_mcp.shared.events import Shortcut
from office_mcp.shared.menus import MenuBar, MenuEntry

KEYBOARD_SECONDS = 1.0
NOT_MAIN = (
    "another Outlook window, such as an open draft, keeps the menus, so nothing was pressed; "
    "close it or try again"
)


def has_keyboard(app: AxApp, element: object) -> bool:
    return as_bool(app.attribute(element, "AXFocused")) is True


def is_main(app: AxApp, window: object) -> bool:
    return as_bool(app.attribute(window, "AXMain")) is True


def make_main(app: AxApp, window: object, failure: str) -> None:
    if is_main(app, window):
        return
    app.set_attribute(window, "AXMain", True)
    app.waiter.require(
        lambda: is_main(app, window), lambda: ActionNotVerifiedError(failure), KEYBOARD_SECONDS
    )


class MailWindowMenus(MenuBar):
    def __init__(self, app: AxApp, window: Callable[[], object]) -> None:
        super().__init__(app)
        self._mail_app = app
        self._mail_window = window

    def entries(self, top: str) -> list[MenuEntry]:
        self._make_main()
        return super().entries(top)

    def press(self, path: tuple[str, ...], shortcut: Shortcut | None = None) -> None:
        self._make_main()
        self._mail_app.waiter.until(lambda: self.entry(path, shortcut).enabled, KEYBOARD_SECONDS)
        super().press(path, shortcut)

    def _make_main(self) -> None:
        make_main(self._mail_app, self._mail_window(), NOT_MAIN)


def take_keyboard(app: AxApp, window: object, element: object, failure: str) -> None:
    make_main(app, window, failure)
    app.set_attribute(element, "AXFocused", True)
    app.waiter.require(
        lambda: has_keyboard(app, element),
        lambda: ActionNotVerifiedError(failure),
        KEYBOARD_SECONDS,
    )
