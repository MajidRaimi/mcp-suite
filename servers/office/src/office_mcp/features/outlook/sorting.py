from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass
from typing import Protocol

from office_mcp.shared.ax import AxApp
from office_mcp.shared.errors import TargetError, TargetNotFoundError, UiTimeoutError
from office_mcp.shared.menus import MenuBar
from office_mcp.shared.text import normalize
from office_mcp.shared.tree import find
from office_mcp.shared.waiting import Waiter

SORT_BUTTON = "Filter and Sort"
SORT_ROLE = "AXPopUpButton"
SORT_DEPTH = 30
HEAVY_ROLES = frozenset({"AXTable", "AXOutline", "AXWebArea"})
PLAIN_ORDER = "sorted by date descending."
FILTERED = "filtered by"
FILTER_MENU = ("View", "Filter By")
CATEGORIES = "Categories"
OTHER_THAN_NAMES = frozenset({"no category", "any category"})
UNREAD_PATH = ("Unread",)
SHOW_SECONDS = 4.0
CLEAR_SECONDS = 2.5
FOREIGN_ORDER = "A filter or sort is on in Outlook, so this list may be incomplete"
FILTER_ON = (
    "a filter is already on in Outlook and it was left alone; remove it with View > Filter By, "
    "or list without filter and category"
)
FILTER_STUCK = (
    "The filter could not be removed. Your list may show fewer mails; use View > Filter By"
)


class FilterControl(Protocol):
    def label(self) -> str: ...

    def categories(self) -> tuple[str, ...]: ...

    def press(self, path: tuple[str, ...]) -> None: ...


class MenuFilterControl:
    def __init__(self, app: AxApp, window: Callable[[], object], menus: MenuBar) -> None:
        self._app = app
        self._window = window
        self._menus = menus

    def label(self) -> str:
        button = find(
            self._app,
            self._window(),
            self._is_sort_button,
            SORT_DEPTH,
            prune=lambda element: self._app.text(element, "AXRole") in HEAVY_ROLES,
        )
        return self._app.text(button, "AXHelp") if button is not None else ""

    def categories(self) -> tuple[str, ...]:
        entries = self._menus.entries_under((*FILTER_MENU, CATEGORIES)) or []
        names = (entry.path[-1] for entry in entries)
        return tuple(name for name in names if normalize(name) not in OTHER_THAN_NAMES)

    def press(self, path: tuple[str, ...]) -> None:
        self._menus.press((*FILTER_MENU, *path))

    def _is_sort_button(self, element: object) -> bool:
        return (
            self._app.text(element, "AXRole") == SORT_ROLE
            and self._app.text(element, "AXDescription") == SORT_BUTTON
        )


@dataclass(frozen=True)
class ListFilter:
    item: str = ""
    category: str = ""


class ListFilters:
    def __init__(self, control: FilterControl, waiter: Waiter) -> None:
        self._control = control
        self._waiter = waiter

    def foreign_order(self) -> tuple[str, ...]:
        label = normalize(self._control.label())
        return () if label in ("", PLAIN_ORDER) else (FOREIGN_ORDER,)

    def require_free(self) -> None:
        if self._is_on():
            raise TargetError(FILTER_ON)

    def path_of(self, wanted: ListFilter) -> tuple[str, ...]:
        if not wanted.category:
            return (wanted.item,)
        names = self._control.categories()
        chosen = [name for name in names if normalize(name) == normalize(wanted.category)]
        if len(chosen) != 1:
            known = ", ".join(names) or "none"
            raise TargetNotFoundError(f"no category named {wanted.category!r}. Categories: {known}")
        return (CATEGORIES, chosen[0])

    def turn_on(self, path: tuple[str, ...]) -> None:
        self._control.press(path)
        self._waiter.require(
            lambda: self._shows(path[0]),
            lambda: UiTimeoutError(f"Outlook did not show the filter {path[-1]!r}"),
            SHOW_SECONDS,
        )

    def turn_off(self, path: tuple[str, ...]) -> bool:
        if not self._is_on():
            return True
        if self._press_until(path, lambda: not self._is_on()):
            return True
        if not self._press_until(UNREAD_PATH, lambda: self._shows(UNREAD_PATH[0])):
            return False
        return self._press_until(UNREAD_PATH, lambda: not self._is_on())

    def _press_until(self, path: tuple[str, ...], reached: Callable[[], bool]) -> bool:
        self._control.press(path)
        return self._waiter.until(reached, CLEAR_SECONDS) is True

    def _is_on(self) -> bool:
        return FILTERED in normalize(self._control.label())

    def _shows(self, name: str) -> bool:
        return f"{FILTERED} {normalize(name)}" in normalize(self._control.label())
