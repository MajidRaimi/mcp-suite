from __future__ import annotations

from collections.abc import Sequence
from pathlib import Path

from office_mcp.features.outlook.compose.activation import activate
from office_mcp.features.outlook.compose.attachments import UploadFile, composed
from office_mcp.features.outlook.compose.gateway import ComposeSurface
from office_mcp.features.outlook.compose.surface import SurfaceFinder
from office_mcp.shared.ax import AX_ACTION_UNSUPPORTED, MENU_OPEN_CODES, AxApp, as_bool, as_sequence
from office_mcp.shared.errors import AttachmentError, CleanupError
from office_mcp.shared.menus import MenuBar, PopupMenus
from office_mcp.shared.tree import find, find_all
from office_mcp.shared.waiting import Waiter

BROWSE_MENU = ("Draft", "Attach File", "Browse this Mac")
PANEL_ID = "open-panel"
WHERE_ID = "where popup"
COLUMNS_ID = "ColumnView"
CHOOSE_ID = "OKButton"
CANCEL_ID = "CancelButton"
DOWNLOADS = "Downloads"
SELECTED = "AXSelectedChildren"
PANEL_DEPTH = 6
COLUMN_DEPTH = 6
ENTRY_DEPTH = 3
OPEN_SECONDS = 10.0
STEP_SECONDS = 5.0
SELECT_CODES = frozenset({AX_ACTION_UNSUPPORTED})


class AxAttachments:
    def __init__(self, app: AxApp, menus: MenuBar, popups: PopupMenus, waiter: Waiter) -> None:
        self._app = app
        self._menus = menus
        self._popups = popups
        self._waiter = waiter
        self._finder = SurfaceFinder(app)

    def attached(self, surface: ComposeSurface) -> tuple[str, ...]:
        return tuple(self._finder.attachment_names(surface.handle))

    def uploading(self, surface: ComposeSurface) -> bool:
        return self._finder.attachments_busy(surface.handle)

    def attach(self, surface: ComposeSurface, file: UploadFile) -> None:
        if self._panel(surface) is not None:
            raise AttachmentError(
                "Outlook already shows a file window that this server did not open; cancel it on "
                "the Mac first"
            )
        activate(self._app, self._finder, surface)
        self._menus.press(BROWSE_MENU)
        self._waiter.require(
            lambda: self._panel(surface),
            lambda: AttachmentError("Outlook did not open its file window"),
            OPEN_SECONDS,
        )
        try:
            self._choose(surface, file)
        finally:
            self._cancel(surface)

    def _choose(self, surface: ComposeSurface, file: UploadFile) -> None:
        self._show_downloads(surface)
        self._select(surface, file.path.parent)
        self._select(surface, file.path)
        self._require_only(surface, file.path)
        choose = self._require(surface, CHOOSE_ID, "Choose button")
        if as_bool(self._app.attribute(choose, "AXEnabled")) is False:
            raise AttachmentError("the Choose button of Outlook's file window is off")
        self._app.perform(choose, "AXPress", "Choose", tolerate=MENU_OPEN_CODES)
        self._waiter.require(
            lambda: self._panel(surface) is None,
            lambda: AttachmentError("Outlook's file window stayed open after Choose"),
            STEP_SECONDS,
        )

    def _show_downloads(self, surface: ComposeSurface) -> None:
        if self._value(surface, WHERE_ID) == DOWNLOADS and len(self._columns(surface)) == 1:
            return
        where = self._require(surface, WHERE_ID, "folder menu")
        menu = self._popups.open(where, "AXPress")
        try:
            self._popups.choose(menu, (DOWNLOADS,))
        finally:
            self._popups.close(menu)
        self._waiter.require(
            lambda: self._value(surface, WHERE_ID) == DOWNLOADS,
            lambda: AttachmentError("Outlook's file window did not switch to Downloads"),
            STEP_SECONDS,
        )

    def _select(self, surface: ComposeSurface, wanted: Path) -> None:
        column, entry = self._waiter.require(
            lambda: self._locate(surface, wanted),
            lambda: AttachmentError(
                f"Outlook's file window does not show {wanted.name!r}. It must be in column view"
            ),
            STEP_SECONDS,
        )
        self._app.set_attribute(column, SELECTED, [entry], tolerate=SELECT_CODES)
        self._waiter.require(
            lambda: self._chosen(column) == [shown_path(wanted)],
            lambda: AttachmentError(f"{wanted.name!r} could not be selected in the file window"),
            STEP_SECONDS,
        )

    def _require_only(self, surface: ComposeSurface, wanted: Path) -> None:
        chosen = [self._chosen(column) for column in self._columns(surface)]
        last = [paths for paths in chosen if paths][-1:]
        if last != [[shown_path(wanted)]]:
            raise AttachmentError(
                "Outlook's file window has another file selected, so nothing was attached"
            )

    def _locate(self, surface: ComposeSurface, wanted: Path) -> tuple[object, object] | None:
        for column in self._columns(surface):
            for entry in self._entries(column):
                if self._path_of(entry) == shown_path(wanted):
                    return column, entry
        return None

    def _columns(self, surface: ComposeSurface) -> list[object]:
        browser = self._part(surface, COLUMNS_ID)
        if browser is None:
            return []
        return find_all(
            self._app,
            browser,
            lambda element: self._app.text(element, "AXRole") == "AXList",
            COLUMN_DEPTH,
        )

    def _entries(self, column: object) -> Sequence[object]:
        return list(as_sequence(self._app.attribute(column, "AXChildren")))

    def _chosen(self, column: object) -> list[str]:
        selected = as_sequence(self._app.attribute(column, SELECTED))
        return [self._path_of(entry) for entry in selected]

    def _path_of(self, entry: object) -> str:
        holder = find(
            self._app,
            entry,
            lambda element: self._app.attribute(element, "AXURL") is not None,
            ENTRY_DEPTH,
        )
        return url_path(self._app.attribute(holder, "AXURL")) if holder is not None else ""

    def _cancel(self, surface: ComposeSurface) -> None:
        if self._panel(surface) is None:
            return
        button = self._require(surface, CANCEL_ID, "Cancel button")
        self._app.perform(button, "AXPress", "Cancel", tolerate=MENU_OPEN_CODES)
        if self._waiter.until(lambda: self._panel(surface) is None, STEP_SECONDS) is None:
            raise CleanupError("Outlook's file window stayed open; cancel it on the Mac")

    def _panel(self, surface: ComposeSurface) -> object | None:
        return next(
            (
                child
                for child in as_sequence(self._app.attribute(surface.window, "AXChildren"))
                if self._app.text(child, "AXIdentifier") == PANEL_ID
            ),
            None,
        )

    def _value(self, surface: ComposeSurface, identifier: str) -> str:
        part = self._part(surface, identifier)
        return self._app.text(part, "AXValue") if part is not None else ""

    def _require(self, surface: ComposeSurface, identifier: str, label: str) -> object:
        part = self._part(surface, identifier)
        if part is None:
            raise AttachmentError(f"Outlook's file window has no {label}")
        return part

    def _part(self, surface: ComposeSurface, identifier: str) -> object | None:
        panel = self._panel(surface)
        if panel is None:
            return None
        return find(
            self._app,
            panel,
            lambda element: self._app.text(element, "AXIdentifier") == identifier,
            PANEL_DEPTH,
        )


def shown_path(path: Path) -> str:
    return composed(str(path)).rstrip("/")


def url_path(url: object) -> str:
    to_file = getattr(url, "filePathURL", None)
    located = to_file() if callable(to_file) else None
    to_path = getattr(located, "path", None)
    shown = to_path() if callable(to_path) else None
    return composed(str(shown)).rstrip("/") if shown is not None else ""
