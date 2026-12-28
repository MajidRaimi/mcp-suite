from __future__ import annotations

from collections.abc import Callable, Sequence
from typing import Protocol

from office_mcp.features.outlook.gateway import OutlookGateway
from office_mcp.features.outlook.listing import parse_folders
from office_mcp.features.outlook.models import Folder
from office_mcp.features.outlook.rows import list_head
from office_mcp.features.outlook.service import OutlookService
from office_mcp.shared.errors import TargetError
from office_mcp.shared.text import normalize
from office_mcp.shared.waiting import Waiter

SYNC = ("Tools", "Sync")
OUTBOX = "outbox"
REFRESH_SECONDS = 15.0
OUTBOX_WAITING = "Sync would also send mail that waits in your Outbox, so it was not pressed"
OUTBOX_UNKNOWN = (
    "Outlook does not show the folders of the account, so it could not be checked whether mail "
    "waits in the Outbox that Sync would send; nothing was pressed. Open the account in the folder "
    "list and try again"
)
NO_OUTBOX_SHOWN = "Outlook listed no Outbox before that, which is how it shows an empty one"
MAIN_FOLDERS = frozenset({"inbox", "sent", "sent items"})
NEW_ON_SCREEN = "Outlook was asked to sync and its list changed after that"
NOTHING_NEW = (
    "Outlook was asked to sync and showed nothing new within 15 seconds; it does not say when it "
    "is done"
)


class MenuPresser(Protocol):
    def press(self, path: tuple[str, ...]) -> None: ...


def require_no_waiting_mail(folders: Sequence[Folder]) -> None:
    names = {normalize(folder.name) for folder in folders}
    if OUTBOX in names:
        raise TargetError(OUTBOX_WAITING)
    own = {normalize(folder.name) for folder in folders if not folder.favorite}
    if not own & MAIN_FOLDERS:
        raise TargetError(OUTBOX_UNKNOWN)


class Refresher:
    def __init__(
        self,
        core: OutlookService,
        gateway: OutlookGateway,
        open_folder: Callable[[str], None],
        menu: MenuPresser,
        waiter: Waiter,
    ) -> None:
        self._core = core
        self._gateway = gateway
        self._open_folder = open_folder
        self._menu = menu
        self._waiter = waiter

    def refresh(self, folder: str | None) -> None:
        with self._core.scope():
            require_no_waiting_mail(parse_folders(self._gateway.folder_rows()))
            if folder:
                self._open_folder(folder)
            before = list_head(self._gateway)
            self._menu.press(SYNC)
            changed = self._waiter.until(
                lambda: list_head(self._gateway) != before, REFRESH_SECONDS
            )
        self._core.notice((NEW_ON_SCREEN if changed else NOTHING_NEW, NO_OUTBOX_SHOWN))
