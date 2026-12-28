from __future__ import annotations

from collections.abc import Callable
from typing import Protocol

from office_mcp.features.outlook.gateway import OutlookGateway
from office_mcp.features.outlook.keyboard import make_main
from office_mcp.features.outlook.listing import parse_folders
from office_mcp.features.outlook.models import Folder
from office_mcp.shared.ax import AxApp, as_bool
from office_mcp.shared.errors import ActionNotVerifiedError, ElementNotFoundError
from office_mcp.shared.menus import PopupMenus
from office_mcp.shared.node import Node
from office_mcp.shared.tree import find, find_all

OUTLINE_DEPTH = 12
NAME_DEPTH = 6
EDIT_SECONDS = 3.0
HEAVY_ROLES = frozenset({"AXTable", "AXWebArea"})
NOT_MAIN = "another Outlook window keeps the menus, so no folder was changed; try again"
NO_NAME_FIELD = "Outlook did not open the name of the folder for editing"


class FolderPane(Protocol):
    def folders(self) -> list[Folder]: ...

    def menu(self) -> dict[str, bool]: ...

    def choose(self, title: str) -> None: ...

    def edited_name(self) -> str | None: ...

    def enter_name(self, name: str) -> None: ...


class AxFolderPane:
    def __init__(
        self,
        app: AxApp,
        gateway: OutlookGateway,
        popups: PopupMenus,
        window: Callable[[], object],
    ) -> None:
        self._app = app
        self._gateway = gateway
        self._popups = popups
        self._window = window

    def folders(self) -> list[Folder]:
        return parse_folders(self._gateway.folder_rows())

    def menu(self) -> dict[str, bool]:
        menu = self._open()
        try:
            return {
                node.title: node.enabled is not False
                for node in menu.walk()
                if node.role == "AXMenuItem" and node.title
            }
        finally:
            self._popups.close(menu)

    def choose(self, title: str) -> None:
        menu = self._open()
        try:
            self._popups.choose(menu, (title,))
        finally:
            self._popups.close(menu)

    def edited_name(self) -> str | None:
        field = self._name_field()
        return self._app.text(field, "AXValue") if field is not None else None

    def enter_name(self, name: str) -> None:
        field = self._app.waiter.require(
            self._name_field, lambda: ActionNotVerifiedError(NO_NAME_FIELD), EDIT_SECONDS
        )
        self._app.set_attribute(field, "AXValue", name)
        if self._app.text(field, "AXValue") != name:
            raise ActionNotVerifiedError("Outlook did not take the new folder name")
        self._app.perform(field, "AXConfirm", "the folder name")

    def _open(self) -> Node:
        make_main(self._app, self._window(), NOT_MAIN)
        return self._popups.open(self._outline(), "AXShowMenu")

    def _outline(self) -> object:
        found = find(
            self._app,
            self._window(),
            lambda element: self._app.text(element, "AXRole") == "AXOutline",
            OUTLINE_DEPTH,
            prune=lambda element: self._app.text(element, "AXRole") in HEAVY_ROLES,
        )
        if found is None:
            raise ElementNotFoundError("the Outlook folder list was not found")
        return found

    def _name_field(self) -> object | None:
        fields = find_all(
            self._app,
            self._outline(),
            lambda element: self._app.text(element, "AXRole") == "AXTextField",
            NAME_DEPTH,
        )
        return next(
            (field for field in fields if as_bool(self._app.attribute(field, "AXFocused")) is True),
            None,
        )
