from __future__ import annotations

from typing import Protocol

from office_mcp.features.outlook.mail.save_panel import AX_CHILDREN, SHEET_ROLE
from office_mcp.shared.ax import AxApp, as_sequence
from office_mcp.shared.errors import AttachmentError, CleanupError
from office_mcp.shared.menus import MenuBar, PopupMenus
from office_mcp.shared.tree import find
from office_mcp.shared.waiting import Waiter

PRINT = ("File", "Print...")
PDF_MENU = "PDF"
SAVE_AS_PDF = "Save as PDF\u2026"
CANCEL = "Cancel"
SHEET_DEPTH = 14
OPEN_SECONDS = 5.0
SETTLE_SECONDS = 0.8
CLOSE_SECONDS = 4.0


class PrintSheet(Protocol):
    def require_absent(self) -> None: ...

    def save_as_pdf(self) -> None: ...

    def cancel(self) -> None: ...


class AxPrintSheet:
    def __init__(self, app: AxApp, menus: MenuBar, popups: PopupMenus, waiter: Waiter) -> None:
        self._app = app
        self._menus = menus
        self._popups = popups
        self._waiter = waiter

    def require_absent(self) -> None:
        if self._sheet() is not None:
            raise AttachmentError(
                "Outlook already shows a window that this server did not open; finish or cancel "
                "it on the Mac, then try again"
            )

    def save_as_pdf(self) -> None:
        self._menus.press(PRINT)
        if self._waiter.until(self._pdf_menu, OPEN_SECONDS) is None:
            raise AttachmentError("Outlook's Print window with its PDF menu did not open")
        self._waiter.sleep(SETTLE_SECONDS)
        button = self._pdf_menu()
        if button is None:
            raise AttachmentError("the PDF menu of Outlook's Print window went away")
        menu = self._popups.open(button, "AXShowMenu")
        try:
            self._popups.choose(menu, (SAVE_AS_PDF,))
        finally:
            self._popups.close(menu)

    def cancel(self) -> None:
        if self._waiter.until(lambda: self._sheet() is None, SETTLE_SECONDS):
            return
        sheet = self._sheet()
        button = self._part(sheet, "AXButton", "AXTitle", CANCEL) if sheet is not None else None
        if button is not None:
            self._app.perform(button, "AXPress", CANCEL)
        if not self._waiter.until(lambda: self._sheet() is None, CLOSE_SECONDS):
            raise CleanupError("Outlook's Print window stayed open; cancel it on the Mac")

    def _pdf_menu(self) -> object | None:
        sheet = self._sheet()
        if sheet is None:
            return None
        return self._part(sheet, "AXMenuButton", "AXDescription", PDF_MENU)

    def _part(self, sheet: object, role: str, attribute: str, text: str) -> object | None:
        return find(
            self._app,
            sheet,
            lambda element: (
                self._app.text(element, "AXRole") == role
                and self._app.text(element, attribute) == text
            ),
            SHEET_DEPTH,
        )

    def _sheet(self) -> object | None:
        return next(
            (
                child
                for window in self._app.windows()
                for child in as_sequence(self._app.attribute(window, AX_CHILDREN))
                if self._app.text(child, "AXRole") == SHEET_ROLE
            ),
            None,
        )
