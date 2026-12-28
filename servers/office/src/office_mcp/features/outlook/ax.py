from __future__ import annotations

from collections.abc import Callable
from contextlib import suppress

from office_mcp.features.outlook.gateway import RowsEnough
from office_mcp.features.outlook.health import is_status_text
from office_mcp.features.outlook.keyboard import take_keyboard
from office_mcp.features.outlook.listing import LOAD_MORE, clean
from office_mcp.features.outlook.reading import HIDDEN_RECIPIENTS
from office_mcp.features.outlook.rows import SearchScope, SearchState
from office_mcp.features.outlook.suggestions import close_suggestions
from office_mcp.features.outlook.window import (
    FocusedTab,
    OutlookMode,
    OutlookModule,
    OutlookWindow,
    account_from_title,
    classify_window,
    detect_mode,
)
from office_mcp.shared.ax import AxApp, as_bool, as_int, as_sequence, custom_action_label
from office_mcp.shared.errors import (
    ElementNotFoundError,
    OfficeError,
    UiTimeoutError,
)
from office_mcp.shared.events import InputEvents, Key, Shortcut
from office_mcp.shared.menus import MenuBar, PopupMenus, refuse_forbidden
from office_mcp.shared.node import Node
from office_mcp.shared.tree import by_role_and_label, element_label, find, find_all
from office_mcp.shared.windows import WindowLocator, WindowProbe

OUTLOOK_BUNDLE = "com.microsoft.Outlook"
OUTLOOK_APP_NAME = "Microsoft Outlook"
MESSAGE_LIST = "Message List"
MESSAGE_LIST_HEADER = "Message List Header"
HEADER_DETAILS = "Message Header Details"
READING_PANE = "Reading Pane"
PANE_CLIMB = 4
SEARCH_FIELD = "Search"
SEARCH_SCOPE = "Search Scope"
PERFORM_SEARCH = "Perform Search"
CANCEL_SEARCH = "Cancel Search"
SEARCH_STUCK = "Outlook did not leave search in time"
ESCAPE_ATTEMPTS = 3
LEAVE_SECONDS = 3.0
SEARCH_DEPTH = 30
FIELD_DEPTH = 4
POPOVER_DEPTH = 12
HEADER_DEPTH = 8
LINK_DEPTH = 3
STATUS_SCAN_DEPTH = 5
STATUS_SCANS = 3
STATUS_SCAN_SKIP = frozenset({"AXTable", "AXOutline", "AXWebArea", "AXTextField"})
READ_APART = frozenset({MESSAGE_LIST, READING_PANE})
STATUS_ATTRIBUTES = {"AXButton": "AXDescription", "AXStaticText": "AXValue"}
HEAVY_ROLES = frozenset({"AXTable", "AXOutline", "AXWebArea", "AXGrid", "AXTextField"})
ROW_CHUNK = 30
TAIL_ROWS = 2
RECIPIENT_SECONDS = 3.0
NEW_MAIN_WINDOW = ("File", "New", "Main Window")
MAIN_GRACE_SECONDS = 2.0
OPEN_MAIN_SECONDS = 8.0
MAIL_MODES = frozenset({OutlookMode.MAIL, OutlookMode.SEARCH})
CALENDAR_MODES = frozenset({OutlookMode.CALENDAR})
MODULE_NAMES = frozenset(module.value for module in OutlookModule)
OTHER_MODES = frozenset({OutlookMode.OTHER})
MODULE_MODES = {OutlookModule.MAIL: MAIL_MODES, OutlookModule.CALENDAR: CALENDAR_MODES}
FOCUSED_SELECTED = "Focused Inbox Selected"
OTHER_SELECTED = "Other Inbox Selected"
TAB_TOGGLE_MARK = "Inbox Selected"
GOT_IT = "Got it"
CUSTOM_ACTION_PREFIX = "Name:"
NO_MAIN_WINDOW = (
    "The main Outlook mail window is not open, so Outlook's state could not be checked. Open "
    "the main mail window in Outlook."
)


class AxOutlook:
    def __init__(
        self, app: AxApp, windows: WindowLocator, popups: PopupMenus, events: InputEvents
    ) -> None:
        self._app = app
        self._windows = windows
        self._popups = popups
        self._events = events
        self._menus = MenuBar(app)
        self._main_handle: object | None = None
        self._account: tuple[int, str] | None = None

    def main_probe(self) -> WindowProbe:
        return self._windows.probe(self._main())

    def window_title(self) -> str:
        return self._noted_title(self._main())

    def account(self) -> str | None:
        pid = self._app.require_pid()
        self._noted_title(self._existing_main())
        if self._account is None or self._account[0] != pid:
            return None
        return self._account[1]

    def _noted_title(self, window: object) -> str:
        title = self._app.text(window, "AXTitle")
        shown = account_from_title(title)
        if shown is not None:
            self._account = (self._app.require_pid(), shown)
        return title

    def mode(self) -> OutlookMode:
        return detect_mode(self._windows.probe(self._existing_main()))

    def frontmost(self) -> bool:
        return as_bool(self._app.attribute(self._app.application(), "AXFrontmost")) is True

    def status_labels(self, launch: bool = True) -> list[str]:
        window = self._main() if launch else self._existing_main()
        labels: list[str | None] = []
        for _ in range(STATUS_SCANS):
            labels = self._scan_status(window)
            if None not in labels:
                break
        return [label for label in labels if label]

    def _scan_status(self, window: object) -> list[str | None]:
        shown = find_all(
            self._app,
            window,
            lambda element: self._role(element) in STATUS_ATTRIBUTES,
            STATUS_SCAN_DEPTH,
            prune=lambda element: self._role(element) in STATUS_SCAN_SKIP,
        )
        return [self._status_label(element) for element in shown]

    def _status_label(self, element: object) -> str | None:
        role = self._role(element)
        attribute = STATUS_ATTRIBUTES.get(role)
        if attribute is None:
            return None
        label = self._app.text(element, attribute).strip()
        return "" if role == "AXStaticText" and not is_status_text(label) else label

    def folder_rows(self) -> list[Node]:
        outline = self._find(self._main(), lambda e: self._role(e) == "AXOutline")
        return [self._folder_row(row) for row in self._rows(outline)] if outline else []

    def message_rows(self, enough: RowsEnough | None = None) -> list[Node]:
        table = self._message_table()
        if table is None:
            return []
        selected = self._selected_handles(table)
        nodes: list[Node] = []
        pause = ROW_CHUNK
        for row in self._rows(table):
            nodes.append(self._message_row(row, selected))
            if enough is not None and len(nodes) == pause:
                if enough(nodes):
                    break
                pause *= 2
        return nodes

    def message_count(self) -> int:
        table = self._message_table()
        return len(self._rows(table)) if table is not None else 0

    def selected_rows(self) -> list[Node]:
        table = self._message_table()
        if table is None:
            return []
        return [
            self._message_row(row, [row])
            for row in as_sequence(self._app.attribute(table, "AXSelectedRows"))
        ]

    def load_more_row(self) -> Node | None:
        table = self._message_table()
        tail = self._rows(table)[-TAIL_ROWS:] if table is not None else []
        nodes = (self._message_row(row, []) for row in tail)
        return next((node for node in nodes if clean(node.description) == LOAD_MORE), None)

    def select(self, node: Node) -> None:
        self._app.set_attribute(self._handle(node), "AXSelected", True)

    def deselect(self, node: Node) -> None:
        self._app.set_attribute(self._handle(node), "AXSelected", False)

    def collapse_selected(self) -> None:
        table = self._message_table()
        if table is None:
            raise ElementNotFoundError("the Outlook message list was not found")
        self._press_inside(table, Shortcut(Key.LEFT), "the Outlook message list")

    def press(self, node: Node) -> None:
        handle = self._handle(node)
        cells = list(as_sequence(self._app.attribute(handle, "AXChildren")))
        self._app.perform(cells[0] if cells else handle, "AXPress", node.label())

    def reading_pane(self, with_body: bool = True) -> Node | None:
        header = self._header_details()
        container = self._app.attribute(header, "AXParent") if header is not None else None
        if container is None:
            return None
        top = self._app.snapshot(container, prune=lambda n: n.description in READ_APART)
        web = self._reading_web_area(container) if with_body else None
        body = (self._app.snapshot(web),) if web is not None else ()
        return Node(role="AXGroup", children=(top, *body))

    def show_all_recipients(self) -> bool:
        more = self._hidden_recipients()
        if more is None:
            return False
        holder = self._app.attribute(more, "AXParent")
        link = (
            find(self._app, holder, lambda e: self._role(e) == "AXLink", LINK_DEPTH)
            if holder is not None
            else None
        )
        if link is None:
            return False
        self._app.perform(link, "AXPress", "Show Details")
        shown = self._app.waiter.until(lambda: self._hidden_recipients() is None, RECIPIENT_SECONDS)
        return shown is True

    def toolbar_button(self, name: str) -> Node | None:
        button = self._find(
            self._main(), lambda e: self._role(e) == "AXButton" and self._description(e) == name
        )
        return Node(role="AXButton", description=name, handle=button) if button else None

    def press_button(self, node: Node) -> None:
        self._app.perform(self._handle(node), "AXPress", node.label())

    def focused_tab(self) -> FocusedTab | None:
        toggle = self._tab_toggle()
        return tab_state(self._app, toggle) if toggle is not None else None

    def switch_tab(self, tab: FocusedTab) -> None:
        if self.focused_tab() == tab:
            return
        toggle = self._tab_toggle()
        if toggle is None:
            raise ElementNotFoundError("the Focused and Other switch is not shown in this folder")
        self._app.perform(toggle, "AXPress", "Focused and Other switch")
        self._app.waiter.require(
            lambda: self.focused_tab() == tab,
            lambda: UiTimeoutError(f"Outlook did not switch to the {tab.value} tab in time"),
        )

    def search_state(self) -> SearchState | None:
        if self.mode() is not OutlookMode.SEARCH:
            return None
        field = self._search_field()
        if field is None:
            return None
        query = self._app.text(field, "AXValue")
        return SearchState(query=query, scope=self._current_scope(field))

    def search_focused(self) -> bool:
        field = self._search_field()
        return field is not None and as_bool(self._app.attribute(field, "AXFocused")) is True

    def typed_query(self) -> str:
        field = self._search_field()
        return self._app.text(field, "AXValue") if field is not None else ""

    def type_query(self, text: str) -> None:
        field = self._search_field()
        if field is None:
            raise ElementNotFoundError("the Outlook search field was not found")
        if text:
            self._app.set_attribute(field, "AXFocused", True)
        self._app.set_attribute(field, "AXValue", text)

    def run_search(self, query: str, scope: SearchScope) -> None:
        self.cancel_search()
        field = self._search_field()
        if field is None:
            raise ElementNotFoundError("the Outlook search field was not found")
        self._app.set_attribute(field, "AXFocused", True)
        self._app.set_attribute(field, "AXValue", query)
        if self._current_scope(field) is not scope:
            self._choose_scope(field, scope)
        if self.mode() is not OutlookMode.SEARCH:
            self._perform_search(field)
        self._app.waiter.require(
            lambda: self.mode() is OutlookMode.SEARCH,
            lambda: UiTimeoutError("Outlook did not show search results in time"),
        )

    def _perform_search(self, field: object) -> None:
        if as_bool(self._app.attribute(field, "AXFocused")) is not True:
            self._app.set_attribute(field, "AXFocused", True)
        perform = self._app.waiter.require(
            lambda: self._find_in(field, PERFORM_SEARCH),
            lambda: ElementNotFoundError(f"the Outlook {PERFORM_SEARCH!r} button was not found"),
        )
        self._app.perform(perform, "AXPress", PERFORM_SEARCH)

    def cancel_search(self) -> None:
        if self.mode() is not OutlookMode.SEARCH:
            return
        button = find(
            self._app,
            self._main(),
            by_role_and_label(self._app, "AXButton", CANCEL_SEARCH),
            FIELD_DEPTH * 2,
            prune=self._is_heavy,
        )
        if button is not None:
            self._app.perform(button, "AXPress", CANCEL_SEARCH)
            self._app.waiter.require(self._left_search, lambda: UiTimeoutError(SEARCH_STUCK))
            return
        for _ in range(ESCAPE_ATTEMPTS):
            self.close_search_suggestions()
            self._escape_search()
            if self._app.waiter.until(self._left_search, LEAVE_SECONDS):
                return
        raise UiTimeoutError(SEARCH_STUCK)

    def _left_search(self) -> bool:
        return self.mode() is not OutlookMode.SEARCH

    def _escape_search(self) -> None:
        field = self._search_field()
        if field is None:
            raise ElementNotFoundError("the Outlook search field was not found to leave the search")
        self._press_inside(field, Shortcut(Key.ESCAPE), "the Outlook search field")

    def _press_inside(self, element: object, shortcut: Shortcut, place: str) -> None:
        failure = f"{place} did not take the keyboard, so no key was pressed"
        take_keyboard(self._app, self._main(), element, failure)
        self._events.press(self._app.require_pid(), shortcut)

    def shown_module(self) -> OutlookModule | None:
        button = self._find(self._existing_main(), self._is_selected_module)
        return OutlookModule(self._app.text(button, "AXHelp")) if button is not None else None

    def _is_selected_module(self, element: object) -> bool:
        if self._role(element) != "AXButton":
            return False
        if self._app.text(element, "AXHelp") not in MODULE_NAMES:
            return False
        return as_bool(self._app.attribute(element, "AXSelected")) is True

    def show_module(self, module: OutlookModule) -> None:
        button = self._find(self._main(), lambda e: self._is_module_button(e, module))
        if button is None:
            raise ElementNotFoundError(f"the {module.value} module button was not found")
        self._app.perform(button, "AXPress", module.value)
        wanted = MODULE_MODES.get(module, OTHER_MODES)
        self._app.waiter.require(
            lambda: self.mode() in wanted,
            lambda: UiTimeoutError(f"Outlook did not switch to {module.value} in time"),
        )

    def row_actions(self, row: Node) -> tuple[str, ...]:
        raw_names = self._app.actions(self._handle(row))
        return tuple(
            custom_action_label(raw) for raw in raw_names if raw.startswith(CUSTOM_ACTION_PREFIX)
        )

    def perform_row_action(self, row: Node, label: str) -> None:
        refuse_forbidden((label,))
        handle = self._handle(row)
        raw = self._app.custom_action(handle, label)
        if raw is None:
            raise ElementNotFoundError(f"the conversation row has no {label!r} action")
        self._app.perform(handle, raw, label)

    def alert_sheets(self) -> list[Node]:
        return [
            self._app.snapshot(child)
            for window in self._app.windows()
            for child in as_sequence(self._app.attribute(window, "AXChildren"))
            if self._role(child) == "AXSheet"
        ]

    def close_search_suggestions(self) -> int:
        return close_suggestions(self._app, self._events, self._app.waiter, self._main())

    def dismiss_known_popovers(self) -> int:
        dismissed = 0
        for window in self._app.windows():
            for popover in find_all(
                self._app,
                window,
                lambda e: self._role(e) == "AXPopover",
                POPOVER_DEPTH,
                prune=self._is_heavy,
            ):
                button = find(self._app, popover, by_role_and_label(self._app, "AXButton", GOT_IT))
                if button is not None:
                    self._app.perform(button, "AXPress", GOT_IT)
                    dismissed += 1
        return dismissed

    def _main(self) -> object:
        self._app.require_trust()
        found = self._known_main()
        return found if found is not None else self._open_main()

    def _existing_main(self) -> object:
        self._app.require_trust()
        found = self._known_main()
        if found is None:
            raise ElementNotFoundError(NO_MAIN_WINDOW)
        return found

    def _known_main(self) -> object | None:
        found = self._cached_main()
        if found is None:
            found = next((window for window in self._app.windows() if self._is_main(window)), None)
            self._main_handle = found
        return found

    def _open_main(self) -> object:
        found = self._main_from_menu() if self._app.running() else None
        if found is None:
            found = self._app.window_or_launch(self._is_main)
        self._main_handle = found
        return found

    def _main_from_menu(self) -> object | None:
        waiter = self._app.waiter
        found = waiter.until(self._known_main, MAIN_GRACE_SECONDS)
        if found is not None:
            return found
        with suppress(OfficeError):
            self._menus.press(NEW_MAIN_WINDOW)
        return waiter.until(self._known_main, OPEN_MAIN_SECONDS)

    def _cached_main(self) -> object | None:
        handle = self._main_handle
        if handle is not None and any(self._app.same(handle, w) for w in self._app.windows()):
            return handle
        self._main_handle = None
        return None

    def _is_main(self, window: object) -> bool:
        return classify_window(self._windows.probe(window)) is OutlookWindow.MAIN

    def _message_table(self) -> object | None:
        return self._find(self._main(), self._is_message_list)

    def _header_details(self) -> object | None:
        return self._find(self._main(), lambda e: self._description(e) == HEADER_DETAILS)

    def _hidden_recipients(self) -> object | None:
        header = self._header_details()
        if header is None:
            return None
        return find(self._app, header, self._is_hidden_recipients, HEADER_DEPTH)

    def _is_hidden_recipients(self, element: object) -> bool:
        if self._role(element) != "AXButton":
            return False
        labels = (self._app.text(element, name) for name in ("AXTitle", "AXValue"))
        return any(HIDDEN_RECIPIENTS.match(clean(label)) for label in labels)

    def _is_message_list(self, element: object) -> bool:
        return self._role(element) == "AXTable" and self._description(element) == MESSAGE_LIST

    def _is_module_button(self, element: object, module: OutlookModule) -> bool:
        return self._role(element) == "AXButton" and self._app.text(element, "AXHelp") == (
            module.value
        )

    def _tab_toggle(self) -> object | None:
        header = self._find(self._main(), lambda e: self._description(e) == MESSAGE_LIST_HEADER)
        if header is None:
            return None
        return find(self._app, header, self._is_tab_toggle, FIELD_DEPTH)

    def _is_tab_toggle(self, element: object) -> bool:
        return self._role(element) == "AXCheckBox" and TAB_TOGGLE_MARK in element_label(
            self._app, element
        )

    def _search_field(self) -> object | None:
        return find(
            self._app,
            self._main(),
            lambda e: self._role(e) == "AXTextField" and self._description(e) == SEARCH_FIELD,
            FIELD_DEPTH,
            prune=self._is_heavy,
        )

    def _current_scope(self, field: object) -> SearchScope:
        button = self._find_in(field, SEARCH_SCOPE, "AXPopUpButton")
        value = self._app.text(button, "AXValue") if button is not None else ""
        return parse_scope(value)

    def _choose_scope(self, field: object, scope: SearchScope) -> None:
        button = self._find_in(field, SEARCH_SCOPE, "AXPopUpButton")
        if button is None:
            raise ElementNotFoundError("the Outlook search scope menu was not found")
        menu = self._popups.open(button, "AXPress")
        self._popups.choose(menu, (scope.value,))
        self._app.waiter.require(
            lambda: self._current_scope(field) is scope,
            lambda: UiTimeoutError(f"Outlook did not switch the search scope to {scope.value}"),
        )

    def _find_in(self, root: object, label: str, role: str = "AXButton") -> object | None:
        return find(self._app, root, by_role_and_label(self._app, role, label), FIELD_DEPTH)

    def _require_in(self, root: object, label: str) -> object:
        found = self._find_in(root, label)
        if found is None:
            raise ElementNotFoundError(f"the Outlook {label!r} button was not found")
        return found

    def _reading_web_area(self, start: object) -> object | None:
        container: object | None = start
        for _ in range(PANE_CLIMB):
            if container is None:
                return None
            shown = find_all(
                self._app, container, self._is_reading_pane, SEARCH_DEPTH, self._is_heavy
            )
            if shown:
                return next(filter(self._has_text, shown), shown[0])
            container = self._app.attribute(container, "AXParent")
        return None

    def _has_text(self, web: object) -> bool:
        return bool(as_sequence(self._app.attribute(web, "AXChildren")))

    def _is_reading_pane(self, element: object) -> bool:
        return self._role(element) == "AXWebArea" and self._description(element) == READING_PANE

    def _rows(self, container: object) -> list[object]:
        return list(as_sequence(self._app.attribute(container, "AXRows")))

    def _selected_handles(self, table: object) -> list[object] | None:
        selected = self._app.attribute(table, "AXSelectedRows")
        return None if selected is None else list(as_sequence(selected))

    def _message_row(self, row: object, selected: list[object] | None) -> Node:
        return Node(
            role="AXRow",
            description=self._first_cell_description(row),
            handle=row,
            selected=self._row_selected(row)
            if selected is None
            else any(self._app.same(row, other) for other in selected),
        )

    def _row_selected(self, row: object) -> bool:
        return as_bool(self._app.attribute(row, "AXSelected")) is True

    def _folder_row(self, row: object) -> Node:
        return Node(
            role="AXRow",
            description=self._first_cell_description(row),
            handle=row,
            level=as_int(self._app.attribute(row, "AXDisclosureLevel")),
            selected=self._row_selected(row),
        )

    def _first_cell_description(self, row: object) -> str:
        cells = list(as_sequence(self._app.attribute(row, "AXChildren")))
        return self._description(cells[0]) if cells else ""

    def _role(self, element: object) -> str:
        return self._app.text(element, "AXRole")

    def _description(self, element: object) -> str:
        return self._app.text(element, "AXDescription")

    def _is_heavy(self, element: object) -> bool:
        return self._role(element) in HEAVY_ROLES

    def _find(
        self, root: object, matches: Callable[[object], bool], depth: int = SEARCH_DEPTH
    ) -> object | None:
        return find(self._app, root, matches, depth, prune=self._is_heavy)

    @staticmethod
    def _handle(node: Node) -> object:
        if node.handle is None:
            raise ElementNotFoundError("cannot act on an element without a handle")
        return node.handle


def tab_state(app: AxApp, toggle: object) -> FocusedTab | None:
    value = as_int(app.attribute(toggle, "AXValue"))
    if value == 1:
        return FocusedTab.OTHER
    if value == 0:
        return FocusedTab.FOCUSED
    label = element_label(app, toggle)
    if label.startswith(OTHER_SELECTED):
        return FocusedTab.OTHER
    if label.startswith(FOCUSED_SELECTED):
        return FocusedTab.FOCUSED
    return None


def parse_scope(value: str) -> SearchScope:
    try:
        return SearchScope(value.strip())
    except ValueError:
        return SearchScope.MAILBOX
