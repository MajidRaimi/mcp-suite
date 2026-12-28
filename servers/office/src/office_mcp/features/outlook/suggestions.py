from __future__ import annotations

from office_mcp.shared.ax import AxApp
from office_mcp.shared.errors import CleanupError
from office_mcp.shared.events import InputEvents, Key, Shortcut
from office_mcp.shared.tree import find
from office_mcp.shared.waiting import Waiter

SUGGESTIONS_WINDOW = "Search Suggestions"
MESSAGE_LIST = "Message List"
SEARCH_FIELD = "Search"
SUGGESTION_CELL = "AXCell"
HEAVY_ROLES = frozenset({"AXTable", "AXOutline", "AXWebArea", "AXGrid", "AXTextField"})
CLOSE_SECONDS = 2.0
FOCUS_SECONDS = 1.0
CLOSE_ATTEMPTS = 2


def suggestions_open(app: AxApp) -> bool:
    return any(app.text(window, "AXDescription") == SUGGESTIONS_WINDOW for window in app.windows())


def close_suggestions(app: AxApp, events: InputEvents, waiter: Waiter, window: object) -> int:
    if not suggestions_open(app):
        return 0
    rest = resting_place(app, window)
    if rest is not None:
        app.set_attribute(rest, "AXFocused", True)
        if closed_in_time(app, waiter):
            return 1
    borrowed = not search_has_keys(app) and borrow_search_keys(app, waiter, window, rest)
    for _ in range(CLOSE_ATTEMPTS):
        if not search_has_keys(app):
            break
        events.press(app.require_pid(), Shortcut(Key.ESCAPE))
        if closed_in_time(app, waiter):
            if borrowed:
                app.set_attribute(rest, "AXFocused", True)
            return 1
    raise CleanupError("the Outlook search suggestions list stayed open")


def borrow_search_keys(app: AxApp, waiter: Waiter, window: object, rest: object | None) -> bool:
    focused = app.attribute(app.application(), "AXFocusedUIElement")
    if rest is None or focused is None or not app.same(focused, rest):
        return False
    field = search_field(app, window)
    if field is None:
        return False
    app.set_attribute(field, "AXFocused", True)
    return waiter.until(lambda: search_has_keys(app), FOCUS_SECONDS) is True


def search_field(app: AxApp, window: object) -> object | None:
    def is_field(element: object) -> bool:
        if app.text(element, "AXRole") != "AXTextField":
            return False
        return app.text(element, "AXDescription") == SEARCH_FIELD

    def is_heavy(element: object) -> bool:
        return app.text(element, "AXRole") in HEAVY_ROLES

    return find(app, window, is_field, prune=is_heavy)


def closed_in_time(app: AxApp, waiter: Waiter) -> bool:
    return waiter.until(lambda: not suggestions_open(app), CLOSE_SECONDS) is True


def resting_place(app: AxApp, window: object) -> object | None:
    def is_message_list(element: object) -> bool:
        if app.text(element, "AXRole") != "AXTable":
            return False
        return app.text(element, "AXDescription") == MESSAGE_LIST

    def is_folder_list(element: object) -> bool:
        return app.text(element, "AXRole") == "AXOutline"

    def is_heavy(element: object) -> bool:
        return app.text(element, "AXRole") in HEAVY_ROLES

    found = find(app, window, is_message_list, prune=is_heavy)
    return found if found is not None else find(app, window, is_folder_list, prune=is_heavy)


def search_has_keys(app: AxApp) -> bool:
    focused = app.attribute(app.application(), "AXFocusedUIElement")
    if focused is None:
        return False
    if app.text(focused, "AXRole") == SUGGESTION_CELL:
        return True
    return app.text(focused, "AXDescription") == SEARCH_FIELD
