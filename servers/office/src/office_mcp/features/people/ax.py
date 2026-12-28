from __future__ import annotations

from collections.abc import Callable

from office_mcp.features.outlook.driver import OutlookDriver
from office_mcp.features.outlook.window import OutlookMode
from office_mcp.features.people.card import NAME_ID
from office_mcp.features.people.matching import parse_hit
from office_mcp.features.people.models import DirectoryHit
from office_mcp.features.people.page import VIEW_PROFILE
from office_mcp.shared.ax import (
    AX_CANNOT_COMPLETE,
    AX_FAILURE,
    AxApp,
    as_bool,
    as_sequence,
)
from office_mcp.shared.errors import (
    ElementNotFoundError,
    ForbiddenActionError,
    TextEntryError,
    UiTimeoutError,
)
from office_mcp.shared.events import Key, Shortcut
from office_mcp.shared.node import Node
from office_mcp.shared.tree import by_role_and_label, find, find_all

STANDARD_WINDOW = "AXStandardWindow"
SUGGESTIONS_WINDOW = "Search Suggestions"
SEARCH_BAR_ID = "Search Bar"
SEARCH_FIELD = "Search"
SEARCH_SCOPE = "Search Scope"
EXPLORER = "Org Explorer"
TITLE_BREAK = " - "
MAIL = "Mail"
CALENDAR = "Calendar"
VIEW_CONTACT = "View Contact for "
KNOWN_MODES = frozenset({OutlookMode.MAIL, OutlookMode.SEARCH, OutlookMode.CALENDAR})
HEAVY_ROLES = frozenset({"AXTable", "AXOutline", "AXWebArea", "AXTextField"})
MODULE_DEPTH = 4
WEB_DEPTH = 9
PAGE_DEPTH = 24
ROW_DEPTH = 6
CARD_DEPTH = 8
NAME_DEPTH = 2
SWITCH_ATTEMPTS = 3
SWITCH_SECONDS = 5.0
FOCUS_SECONDS = 2.0
STEP_SECONDS = 1.5
CLOSE_SECONDS = 5.0
LINGER_SECONDS = 0.8
UNCERTAIN_PRESS = frozenset({AX_FAILURE, AX_CANNOT_COMPLETE})
FORBIDDEN_ON_PAGE = ("Feedback", "Expand team")
INFORMATION = " information"
NO_EXPLORER = (
    "The Org Explorer button is not shown in Outlook's left bar, so the org chart cannot be "
    "read. In Outlook open More Options in that bar and pin Org Explorer."
)
FOCUS_LOST = (
    "Keyboard focus was not on the Outlook people search, so no key was pressed. Try again."
)


class AxPeople:
    def __init__(self, outlook: OutlookDriver) -> None:
        self._outlook = outlook
        self._app: AxApp = outlook.app
        self._waiter = outlook.waiter
        self._main: object | None = None
        self._web: object | None = None
        self._module = MAIL
        self._known_windows: list[object] = []

    def account(self) -> str | None:
        return self._outlook.gateway.account()

    def open_explorer(self) -> None:
        self._main = self._outlook.gateway.main_probe().handle
        self._web = None
        self._known_windows = self._app.windows()
        self._module = CALENDAR if self._module_selected(CALENDAR) else MAIL
        if self._module_button(EXPLORER) is None:
            raise ElementNotFoundError(NO_EXPLORER)
        self._switch_to(EXPLORER, lambda: self._web_area() is not None)

    def leave_explorer(self) -> None:
        self._web = None
        self._switch_to(self._module, self._back_from_explorer)

    def _switch_to(self, module: str, arrived: Callable[[], bool]) -> None:
        for _ in range(SWITCH_ATTEMPTS):
            button = self._module_button(module)
            if button is not None:
                self._press(button, module)
            if self._waiter.until(arrived, SWITCH_SECONDS):
                return
        raise UiTimeoutError(f"Outlook did not switch to {module} in time")

    def _back_from_explorer(self) -> bool:
        return self._module_selected(self._module) and self._outlook.gateway.mode() in KNOWN_MODES

    def _press(self, element: object, label: str) -> None:
        self._app.perform(element, "AXPress", label, tolerate=UNCERTAIN_PRESS)

    def page_title(self) -> str:
        web = self._web_area()
        title = self._app.text(web, "AXDescription") if web is not None else ""
        return title.removesuffix(EXPLORER).removesuffix(TITLE_BREAK)

    def org_page(self) -> Node | None:
        web = self._web_area()
        return self._app.snapshot(web, max_depth=PAGE_DEPTH) if web is not None else None

    def press_on_page(self, node: Node) -> None:
        label = node.label()
        information = label.endswith(INFORMATION) and VIEW_PROFILE not in label
        if information or label.startswith(FORBIDDEN_ON_PAGE):
            raise ForbiddenActionError(f"{label!r} is never pressed by office-mcp")
        if node.handle is None:
            raise ElementNotFoundError("cannot press an element without a handle")
        self._press(node.handle, label)

    def focus_search(self) -> None:
        field = self._search_bar()
        self._app.set_attribute(field, "AXFocused", True)
        if self._waiter.until(self._search_has_keys, FOCUS_SECONDS) is None:
            self._outlook.text.focus(field)

    def type_query(self, query: str) -> None:
        self._app.set_attribute(self._search_bar(), "AXValue", query)

    def suggestions(self) -> tuple[str, ...]:
        return tuple(self._row_text(row) for row in self._rows())

    def choose(self, hit: DirectoryHit) -> None:
        self.focus_search()
        self._require_explorer_scope()
        for _ in range(len(self._rows()) + 1):
            if self._selected_address() == hit.address:
                break
            self._step_down()
        if self._selected_address() != hit.address:
            raise UiTimeoutError(f"Outlook did not select {hit.describe()} in its suggestions")
        self._press_key(Key.RETURN)

    def open_card(self, hit: DirectoryHit) -> None:
        row = next((row for row in self._rows() if self._address(row) == hit.address), None)
        if row is None:
            raise ElementNotFoundError(f"Outlook no longer suggests {hit.describe()}")
        button = find(self._app, row, self._is_view_contact, ROW_DEPTH)
        if button is None:
            raise ElementNotFoundError(f"Outlook shows no contact button for {hit.describe()}")
        self._press(button, VIEW_CONTACT)

    def clear_search(self) -> None:
        field = self._search_bar()
        if self._app.text(field, "AXValue"):
            self._app.set_attribute(field, "AXValue", "")
            self._waiter.until(lambda: self._list_window() is not None, LINGER_SECONDS)
        if self._list_window() is not None:
            self.focus_search()
        self._outlook.gateway.close_search_suggestions()

    def card(self) -> Node | None:
        window = next(iter(self._new_cards() or self._front_cards()), None)
        return self._app.snapshot(window, max_depth=CARD_DEPTH) if window is not None else None

    def close_cards(self) -> None:
        for window in self._new_cards():
            button = next(
                (
                    child
                    for child in as_sequence(self._app.attribute(window, "AXChildren"))
                    if self._app.text(child, "AXSubrole") == "AXCloseButton"
                ),
                None,
            )
            if button is None:
                raise ElementNotFoundError("the contact window has no close button")
            self._press(button, "close the contact window")
        self._waiter.require(
            lambda: not self._new_cards(),
            lambda: UiTimeoutError("an Outlook contact window stayed open"),
            CLOSE_SECONDS,
        )

    def _new_cards(self) -> list[object]:
        return [
            window
            for window in self._app.windows()
            if not any(self._app.same(window, known) for known in self._known_windows)
            and self._is_card(window)
        ]

    def _front_cards(self) -> list[object]:
        return [
            window
            for window in self._app.windows()
            if as_bool(self._app.attribute(window, "AXMain")) is True and self._is_card(window)
        ]

    def _is_card(self, window: object) -> bool:
        return (
            self._app.text(window, "AXSubrole") == STANDARD_WINDOW
            and find(self._app, window, self._is_card_name, NAME_DEPTH) is not None
        )

    def _is_card_name(self, element: object) -> bool:
        return self._app.text(element, "AXIdentifier") == NAME_ID

    def _main_window(self) -> object:
        if self._main is None:
            self._main = self._outlook.gateway.main_probe().handle
        return self._main

    def _module_button(self, name: str) -> object | None:
        return find(
            self._app,
            self._main_window(),
            lambda element: (
                self._app.text(element, "AXRole") == "AXButton"
                and self._app.text(element, "AXHelp") == name
            ),
            MODULE_DEPTH,
            prune=self._is_heavy,
        )

    def _module_selected(self, name: str) -> bool:
        button = self._module_button(name)
        return button is not None and as_bool(self._app.attribute(button, "AXSelected")) is True

    def _web_area(self) -> object | None:
        if self._web is not None and self._is_explorer(self._web):
            return self._web
        self._web = find(
            self._app,
            self._main_window(),
            self._is_explorer,
            WEB_DEPTH,
            prune=self._is_heavy,
        )
        return self._web

    def _is_explorer(self, element: object) -> bool:
        return self._app.text(element, "AXRole") == "AXWebArea" and self._app.text(
            element, "AXDescription"
        ).endswith(EXPLORER)

    def _is_heavy(self, element: object) -> bool:
        return self._app.text(element, "AXRole") in HEAVY_ROLES

    def _search_bar(self) -> object:
        field = find(
            self._app, self._main_window(), self._is_search_bar, MODULE_DEPTH, prune=self._is_heavy
        )
        if field is None:
            raise ElementNotFoundError("the Outlook search field was not found")
        return field

    def _is_search_bar(self, element: object) -> bool:
        return self._app.text(element, "AXRole") == "AXTextField" and (
            self._app.text(element, "AXIdentifier") == SEARCH_BAR_ID
            or self._app.text(element, "AXDescription") == SEARCH_FIELD
        )

    def _search_has_keys(self) -> bool:
        application = self._app.application()
        window = self._app.attribute(application, "AXFocusedWindow")
        focused = self._app.attribute(application, "AXFocusedUIElement")
        return (
            window is not None
            and self._app.same(window, self._main_window())
            and focused is not None
            and self._is_search_bar(focused)
        )

    def _require_explorer_scope(self) -> None:
        field = self._search_bar()
        parent = self._app.attribute(field, "AXParent") or field
        popup = find(
            self._app, parent, by_role_and_label(self._app, "AXPopUpButton", SEARCH_SCOPE), 2
        )
        shown = self._app.text(popup, "AXValue") if popup is not None else ""
        if shown != EXPLORER:
            raise ElementNotFoundError(
                f"the Outlook search is set to {shown or 'an unknown scope'}, not {EXPLORER}"
            )

    def _press_key(self, key: Key) -> None:
        if not self._search_has_keys():
            raise TextEntryError(FOCUS_LOST)
        self._outlook.events.press(self._app.require_pid(), Shortcut(key))

    def _step_down(self) -> None:
        before = self._selected_address()
        self._press_key(Key.DOWN)
        self._waiter.until(lambda: self._selected_address() != before, STEP_SECONDS)

    def _selected_address(self) -> str | None:
        return next(
            (
                self._address(row)
                for row in self._rows()
                if as_bool(self._app.attribute(row, "AXSelected")) is True
            ),
            None,
        )

    def _address(self, row: object) -> str | None:
        hit = parse_hit(self._row_text(row))
        return hit.address if hit is not None else None

    def _list_window(self) -> object | None:
        return next(
            (
                window
                for window in self._app.windows()
                if self._app.text(window, "AXDescription") == SUGGESTIONS_WINDOW
            ),
            None,
        )

    def _rows(self) -> list[object]:
        window = self._list_window()
        if window is None:
            return []
        return find_all(self._app, window, self._has_role("AXRow"), ROW_DEPTH)

    def _row_text(self, row: object) -> str:
        cells = list(as_sequence(self._app.attribute(row, "AXChildren")))
        return self._app.text(cells[0], "AXDescription") if cells else ""

    def _has_role(self, role: str) -> Callable[[object], bool]:
        return lambda element: self._app.text(element, "AXRole") == role

    def _is_view_contact(self, element: object) -> bool:
        return self._app.text(element, "AXRole") == "AXButton" and self._app.text(
            element, "AXDescription"
        ).startswith(VIEW_CONTACT)
