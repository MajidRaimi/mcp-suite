from __future__ import annotations

from collections.abc import Callable

from office_mcp.features.outlook.compose.activation import activate
from office_mcp.features.outlook.compose.gateway import (
    AlertSheet,
    ComposeGateway,
    ComposeSurface,
)
from office_mcp.features.outlook.compose.options import Importance, Protection, Receipt
from office_mcp.features.outlook.compose.surface import SurfaceFinder
from office_mcp.shared.ax import AxApp
from office_mcp.shared.errors import ComposeError, ElementNotFoundError
from office_mcp.shared.menus import MenuBar
from office_mcp.shared.waiting import Waiter

IMPORTANCE_MENU = ("Draft", "Importance")
RECEIPTS_MENU = ("Draft", "Request Receipts")
ENCRYPT_MENU = ("Draft", "Encrypt")
SIGNATURES_MENU = ("Draft", "Signatures")
SIGNATURE_COMMANDS = frozenset({"Signatures", "Manage Signatures"})
IMPORTANCE_ITEMS = {Importance.HIGH: "High", Importance.LOW: "Low"}
RECEIPT_ITEMS = {
    Receipt.DELIVERY: "Request a Delivery Receipt",
    Receipt.READ: "Request a Read Receipt",
}
PROTECTION_ITEMS = {
    Protection.ENCRYPT_ONLY: "Encrypt-Only",
    Protection.DO_NOT_FORWARD: "Do Not Forward",
}
ACKNOWLEDGE = ("OK",)
OPTION_SECONDS = 4.0


class AxMailOptions:
    def __init__(
        self,
        app: AxApp,
        menus: MenuBar,
        compose: ComposeGateway,
        waiter: Waiter,
    ) -> None:
        self._app = app
        self._menus = menus
        self._compose = compose
        self._waiter = waiter
        self._finder = SurfaceFinder(app)

    def importance(self, surface: ComposeSurface) -> Importance | None:
        shown = self._finder.importance_texts(surface.handle)
        return next(
            (importance for importance, title in IMPORTANCE_ITEMS.items() if title in shown), None
        )

    def set_importance(self, surface: ComposeSurface, wanted: Importance) -> None:
        self._choose(
            surface,
            (*IMPORTANCE_MENU, IMPORTANCE_ITEMS[wanted]),
            lambda: self.importance(surface) is wanted,
        )

    def receipts(self, surface: ComposeSurface) -> frozenset[Receipt]:
        self._activate(surface)
        return self._checked_receipts()

    def _checked_receipts(self) -> frozenset[Receipt]:
        checked = self._checked(RECEIPTS_MENU)
        return frozenset(receipt for receipt, title in RECEIPT_ITEMS.items() if title in checked)

    def request_receipt(self, surface: ComposeSurface, wanted: Receipt) -> None:
        if wanted in self.receipts(surface):
            return
        self._choose(
            surface,
            (*RECEIPTS_MENU, RECEIPT_ITEMS[wanted]),
            lambda: wanted in self._checked_receipts(),
        )

    def protection(self, surface: ComposeSurface) -> Protection | None:
        self._activate(surface)
        return self._checked_protection()

    def _checked_protection(self) -> Protection | None:
        checked = self._checked(ENCRYPT_MENU)
        return next((kind for kind, title in PROTECTION_ITEMS.items() if title in checked), None)

    def protect(self, surface: ComposeSurface, wanted: Protection) -> None:
        if self.protection(surface) is wanted:
            return
        self._choose(
            surface,
            (*ENCRYPT_MENU, PROTECTION_ITEMS[wanted]),
            lambda: self._checked_protection() is wanted,
        )

    def signatures(self, surface: ComposeSurface) -> tuple[str, ...]:
        self._activate(surface)
        entries = self._menus.entries_under(SIGNATURES_MENU) or []
        return tuple(
            entry.path[-1]
            for entry in entries
            if entry.enabled and entry.path[-1] not in SIGNATURE_COMMANDS
        )

    def choose_signature(self, surface: ComposeSurface, name: str) -> None:
        offered = self.signatures(surface)
        if name not in offered:
            raise ComposeError(
                f"Outlook has no signature named {name[:80]!r}, so nothing was sent. "
                f"Signatures: {', '.join(offered) or 'none'}"
            )
        self._activate(surface)
        self._menus.press((*SIGNATURES_MENU, name))

    def _activate(self, surface: ComposeSurface) -> None:
        activate(self._app, self._finder, surface)

    def _choose(
        self, surface: ComposeSurface, path: tuple[str, ...], shown: Callable[[], bool]
    ) -> None:
        before = self._compose.alerts(surface.window)
        self._activate(surface)
        self._menus.press(path)
        self._waiter.until(
            lambda: shown() or self._compose.new_alert(surface.window, before) is not None,
            OPTION_SECONDS,
        )
        alert = self._compose.new_alert(surface.window, before)
        if alert is not None:
            self._acknowledge(alert)
            raise ComposeError(
                f"Outlook did not accept {' > '.join(path)}, so nothing was sent; it said: "
                f"{alert.text[:200]!r}"
            )
        if not shown():
            raise ElementNotFoundError(
                f"Outlook does not show that {' > '.join(path)} is on, so nothing was sent"
            )

    def _acknowledge(self, alert: AlertSheet) -> None:
        if alert.buttons == ACKNOWLEDGE:
            self._compose.press_alert(alert, ACKNOWLEDGE[0])

    def _checked(self, menu: tuple[str, ...]) -> frozenset[str]:
        entries = self._menus.entries_under(menu)
        if entries is None:
            raise ElementNotFoundError(f"Outlook shows no {' > '.join(menu)} menu")
        return frozenset(entry.path[-1] for entry in entries if entry.checked)
