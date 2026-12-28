from __future__ import annotations

from collections.abc import Collection, Iterator
from pathlib import Path
from typing import Protocol

from office_mcp.features.outlook.mail.downloads import composed
from office_mcp.shared.ax import AxApp, as_bool, as_sequence
from office_mcp.shared.errors import AttachmentError, CleanupError
from office_mcp.shared.menus import PopupMenus
from office_mcp.shared.tree import find
from office_mcp.shared.waiting import Waiter

SHEET_ROLE = "AXSheet"
AX_CHILDREN = "AXChildren"
POPUP_ROLE = "AXPopUpButton"
PANEL_ID = "save-panel"
NAME_ID = "saveAsNameTextField"
WHERE_ID = "where popup"
SAVE_ID = "OKButton"
CANCEL_ID = "CancelButton"
DOWNLOADS_FOLDER = "Downloads"
PANEL_DEPTH = 6
COMPARED_LETTERS = 40
OPEN_SECONDS = 10.0
STEP_SECONDS = 3.0


class SavePanel(Protocol):
    def require_absent(self) -> None: ...

    def confirm(self, name: str, taken: Collection[str]) -> bool: ...

    def cancel(self) -> None: ...


class AxSavePanel:
    def __init__(self, app: AxApp, popups: PopupMenus, waiter: Waiter) -> None:
        self._app = app
        self._popups = popups
        self._waiter = waiter

    def require_absent(self) -> None:
        if self._panel() is not None:
            raise AttachmentError(
                "Outlook already shows a Save window that this server did not open; finish or "
                "cancel it on the Mac, then try again"
            )

    def confirm(self, name: str, taken: Collection[str]) -> bool:
        panel = self._waiter.until(self._panel, OPEN_SECONDS)
        if panel is None:
            return False
        self._choose_downloads(panel)
        self._choose_free_name(panel, name, taken)
        self._press_save(panel)
        return True

    def save_as(self, stem: str, suffix: str, taken: frozenset[str], kind: str | None) -> None:
        panel = self._waiter.until(self._panel, OPEN_SECONDS)
        if panel is None:
            raise AttachmentError("Outlook's Save window did not open")
        shown = self._value(panel, NAME_ID)
        if not same_start(shown, stem):
            raise AttachmentError(
                f"Outlook's Save window offers {shown[:60]!r}, which is another mail, so nothing "
                "was saved; try again"
            )
        if kind is not None:
            self._choose_format(panel, kind)
        self._choose_downloads(panel)
        self._enter_name(panel, free_name(stem, f"{stem}{suffix}", taken))
        self._press_save(panel)

    def _press_save(self, panel: object) -> None:
        save = self._require(panel, SAVE_ID, "Save button")
        if as_bool(self._app.attribute(save, "AXEnabled")) is False:
            raise AttachmentError("the Save button of Outlook's Save window is off")
        self._app.perform(save, "AXPress", "Save")

    def _choose_format(self, panel: object, kind: str) -> None:
        button = find(self._app, panel, self._is_format_menu, PANEL_DEPTH)
        if button is None:
            raise AttachmentError("Outlook's Save window has no format menu")
        if self._app.text(button, "AXValue") == kind:
            return
        menu = self._popups.open(button, "AXPress")
        try:
            self._popups.choose(menu, (kind,))
        finally:
            self._popups.close(menu)
        if not self._waiter.until(lambda: self._app.text(button, "AXValue") == kind, STEP_SECONDS):
            raise AttachmentError(f"Outlook's Save window did not switch to {kind!r}")

    def _is_format_menu(self, element: object) -> bool:
        return (
            self._app.text(element, "AXRole") == POPUP_ROLE
            and self._app.text(element, "AXIdentifier") != WHERE_ID
        )

    def cancel(self) -> None:
        panel = self._panel()
        if panel is None:
            return
        self._app.perform(self._require(panel, CANCEL_ID, "Cancel button"), "AXPress", "Cancel")
        if not self._waiter.until(lambda: self._panel() is None, STEP_SECONDS):
            raise CleanupError("Outlook's Save window stayed open; cancel it on the Mac")

    def _choose_downloads(self, panel: object) -> None:
        where = self._require(panel, WHERE_ID, "folder menu")
        menu = self._popups.open(where, "AXPress")
        try:
            self._popups.choose(menu, (DOWNLOADS_FOLDER,))
        finally:
            self._popups.close(menu)
        if not self._waiter.until(
            lambda: self._value(panel, WHERE_ID) == DOWNLOADS_FOLDER, STEP_SECONDS
        ):
            raise AttachmentError("Outlook's Save window did not switch to the Downloads folder")

    def _choose_free_name(self, panel: object, name: str, taken: Collection[str]) -> None:
        shown = self._value(panel, NAME_ID)
        self._enter_name(panel, free_name(shown, name, taken))

    def _enter_name(self, panel: object, free: str) -> None:
        if self._value(panel, NAME_ID) == free:
            return
        field = self._require(panel, NAME_ID, "name field")
        self._app.set_attribute(field, "AXValue", free)
        if not self._waiter.until(lambda: self._value(panel, NAME_ID) == free, STEP_SECONDS):
            raise AttachmentError(
                "a file with this name is already in Downloads and Outlook's Save window did not "
                "take another name, so nothing was saved"
            )

    def _panel(self) -> object | None:
        return next(
            (
                sheet
                for window in self._app.windows()
                for sheet in self._sheets(window)
                if self._app.text(sheet, "AXIdentifier") == PANEL_ID
            ),
            None,
        )

    def _sheets(self, parent: object) -> Iterator[object]:
        for child in as_sequence(self._app.attribute(parent, AX_CHILDREN)):
            if self._app.text(child, "AXRole") == SHEET_ROLE:
                yield child
                yield from self._sheets(child)

    def _value(self, panel: object, identifier: str) -> str:
        element = self._part(panel, identifier)
        return self._app.text(element, "AXValue") if element is not None else ""

    def _require(self, panel: object, identifier: str, label: str) -> object:
        element = self._part(panel, identifier)
        if element is None:
            raise AttachmentError(f"Outlook's Save window has no {label}")
        return element

    def _part(self, panel: object, identifier: str) -> object | None:
        return find(
            self._app,
            panel,
            lambda element: self._app.text(element, "AXIdentifier") == identifier,
            PANEL_DEPTH,
        )


def same_start(shown: str, stem: str) -> bool:
    first, second = letters(shown), letters(stem)
    length = min(len(first), len(second), COMPARED_LETTERS)
    return length == 0 or first[:length] == second[:length]


def letters(text: str) -> str:
    return "".join(character for character in text.casefold() if character.isalnum())


def free_name(shown: str, name: str, taken: Collection[str]) -> str:
    suffix = Path(name).suffix
    hidden = not shown.casefold().endswith(suffix.casefold())
    stem = shown if hidden else shown[: len(shown) - len(suffix)]
    used = {composed(entry).casefold() for entry in taken}
    label, number = stem, 0
    while composed(f"{label}{suffix}").casefold() in used:
        number += 1
        label = f"{stem} ({number})"
    return label if hidden else f"{label}{suffix}"
