from __future__ import annotations

from office_mcp.shared.menus import (
    ELEMENT_SEARCH_DEPTH,
    MENU_BAR_ROLE,
    ROW_ROLE,
    WINDOW_SEARCH_DEPTH,
    PopupMenus,
)
from office_mcp.shared.tree import find

MENU_FREE_ROLES = frozenset({MENU_BAR_ROLE, ROW_ROLE, "AXWebArea"})


class OutlookPopupMenus(PopupMenus):
    def _locate(self, element: object) -> object | None:
        return (
            self._in_element(element)
            or self._in_parents(element)
            or self._menu_window()
            or self._in_windows()
        )

    def _in_element(self, element: object) -> object | None:
        def is_inner_row(inner: object) -> bool:
            if self._app.text(inner, "AXRole") != ROW_ROLE:
                return False
            return not self._app.same(inner, element)

        return find(self._app, element, self._is_menu, ELEMENT_SEARCH_DEPTH, prune=is_inner_row)

    def _in_windows(self) -> object | None:
        searched = (
            find(self._app, root, self._is_menu, WINDOW_SEARCH_DEPTH, prune=self._holds_no_menu)
            for root in self._roots()
        )
        return next((menu for menu in searched if menu is not None), None)

    def _holds_no_menu(self, element: object) -> bool:
        return self._app.text(element, "AXRole") in MENU_FREE_ROLES
