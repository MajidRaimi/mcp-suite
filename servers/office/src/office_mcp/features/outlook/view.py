from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass

from office_mcp.features.outlook.gateway import OutlookGateway
from office_mcp.features.outlook.place import mail_title, selected_folder_path
from office_mcp.features.outlook.rows import SearchScope, SearchState, select_folder
from office_mcp.features.outlook.window import FocusedTab, OutlookMode, OutlookModule
from office_mcp.shared.errors import CleanupError, OfficeError, error_text
from office_mcp.shared.node import Node
from office_mcp.shared.text import normalize
from office_mcp.shared.waiting import Waiter

SHEET_CANCEL_TITLES = ("Cancel", "Don't Send", "Continue Editing")
FOLDER_SCOPES = frozenset({SearchScope.CURRENT_FOLDER, SearchScope.SUBFOLDERS})


@dataclass(frozen=True)
class ViewState:
    mode: OutlookMode
    folder: str
    tab: FocusedTab | None
    search: SearchState | None
    had_selection: bool
    typed: str = ""
    other_module: OutlookModule | None = None


def capture_view(gateway: OutlookGateway) -> ViewState:
    mode = gateway.mode()
    in_mail = mode is not OutlookMode.CALENDAR
    return ViewState(
        mode=mode,
        folder=shown_folder(gateway, mode),
        tab=shown_tab(gateway) if in_mail else None,
        search=gateway.search_state() if mode is OutlookMode.SEARCH else None,
        had_selection=in_mail and bool(gateway.selected_rows()),
        typed=gateway.typed_query() if mode is OutlookMode.MAIL else "",
    )


def shown_folder(gateway: OutlookGateway, mode: OutlookMode) -> str:
    if mode is OutlookMode.CALENDAR:
        return ""
    return selected_folder_path(gateway) or mail_title(gateway).folder


def shown_tab(gateway: OutlookGateway) -> FocusedTab | None:
    return gateway.focused_tab() or mail_title(gateway).tab


def leave_as_is() -> None:
    return None


def restore_view(
    gateway: OutlookGateway,
    state: ViewState,
    waiter: Waiter,
    bring_front: Callable[[], None] = leave_as_is,
) -> tuple[str, ...]:
    steps: tuple[Callable[[], str | None], ...] = (
        lambda: close_leftovers(gateway),
        lambda: restore_search(gateway, state, waiter),
        lambda: restore_module(gateway, state),
        lambda: restore_folder(gateway, state, waiter),
        lambda: restore_tab(gateway, state, bring_front),
        lambda: restore_selection(gateway, state),
        lambda: restore_typed(gateway, state),
        lambda: restore_other_module(gateway, state),
    )
    notes: list[str] = []
    failures: list[str] = []
    for step in steps:
        try:
            note = step()
        except OfficeError as error:
            failures.append(error_text(error))
            continue
        if note:
            notes.append(note)
    if failures:
        raise CleanupError("could not put the Outlook view back: " + "; ".join(failures))
    return tuple(notes)


def close_leftovers(gateway: OutlookGateway) -> str | None:
    dismissed = gateway.dismiss_known_popovers() + gateway.close_search_suggestions()
    cancelled = sum(cancel_sheet(gateway, sheet) for sheet in gateway.alert_sheets())
    if not dismissed and not cancelled:
        return None
    return f"closed {dismissed + cancelled} leftover popover or sheet"


def cancel_sheet(gateway: OutlookGateway, sheet: Node) -> int:
    for title in SHEET_CANCEL_TITLES:
        button = button_titled(sheet, title)
        if button is not None:
            gateway.press_button(button)
            return 1
    raise CleanupError(f"an Outlook sheet is still open: {sheet.label()[:120]!r}")


def button_titled(root: Node, title: str) -> Node | None:
    return root.find(lambda node: node.role == "AXButton" and node.label() == title)


def restore_search(gateway: OutlookGateway, state: ViewState, waiter: Waiter) -> str | None:
    current = gateway.search_state()
    if current == state.search:
        return None
    if state.search is None:
        gateway.cancel_search()
        return "left search"
    if state.folder and state.search.scope in FOLDER_SCOPES:
        if current is not None:
            gateway.cancel_search()
        select_folder(gateway, waiter, state.folder)
    gateway.run_search(state.search.query, state.search.scope)
    return "ran the previous search again"


def restore_module(gateway: OutlookGateway, state: ViewState) -> str | None:
    calendar_now = gateway.mode() is OutlookMode.CALENDAR
    calendar_before = state.mode is OutlookMode.CALENDAR
    if calendar_now == calendar_before:
        return None
    module = OutlookModule.CALENDAR if calendar_before else OutlookModule.MAIL
    gateway.show_module(module)
    return f"back to {module.value}"


def other_module(gateway: OutlookGateway) -> OutlookModule | None:
    return gateway.shown_module() if gateway.mode() is OutlookMode.OTHER else None


def restore_other_module(gateway: OutlookGateway, state: ViewState) -> str | None:
    module = state.other_module
    if module is None or module is OutlookModule.MAIL or gateway.shown_module() is module:
        return None
    gateway.show_module(module)
    return f"back to {module.value}"


def restore_folder(gateway: OutlookGateway, state: ViewState, waiter: Waiter) -> str | None:
    if state.mode is not OutlookMode.MAIL or not state.folder:
        return None
    if normalize(shown_folder(gateway, gateway.mode())) == normalize(state.folder):
        return None
    select_folder(gateway, waiter, state.folder)
    return f"reopened {state.folder}"


def restore_tab(
    gateway: OutlookGateway, state: ViewState, bring_front: Callable[[], None]
) -> str | None:
    if state.tab is None or state.mode is OutlookMode.CALENDAR:
        return None
    if shown_tab(gateway) in (None, state.tab):
        return None
    bring_front()
    gateway.switch_tab(state.tab)
    return f"back to the {state.tab.value} tab"


def restore_selection(gateway: OutlookGateway, state: ViewState) -> str | None:
    if state.had_selection or state.mode is OutlookMode.CALENDAR:
        return None
    selected = gateway.selected_rows()
    for node in selected:
        gateway.deselect(node)
    return "cleared the selection" if selected else None


def restore_typed(gateway: OutlookGateway, state: ViewState) -> str | None:
    if not state.typed or gateway.typed_query() == state.typed:
        return None
    gateway.type_query(state.typed)
    return "put the typed search text back"
