from __future__ import annotations

from dataclasses import dataclass, field

from fakes.drivers import OutlookRig, outlook_rig
from fakes.outlook_gateway import FakeOutlookGateway
from fakes.p2_outlook import FakeActions, OrganizeOutlook
from fakes.trees import folder_row
from office_mcp.features.outlook.actions.gateway import MoveSheet, MoveTarget
from office_mcp.features.outlook.actions.move import Mover
from office_mcp.features.outlook.folders.service import FolderService
from office_mcp.features.outlook.listing import parse_folders
from office_mcp.features.outlook.models import Folder
from office_mcp.shared.errors import ActionNotVerifiedError

ACCOUNT = "jane@example.com"
OFFERED = (
    "New Folder",
    "Rename Folder",
    "Move Folder...",
    "Add to Favorites",
    "Remove from Favorites",
    "Delete Folder",
    "Empty Folder",
)


@dataclass
class FolderSheets(FakeActions):
    pane: FakeFolderPane | None = None

    def opened_sheet(self) -> MoveSheet:
        self.sheet = True
        return MoveSheet("sheet")

    def open_copy_sheet(self) -> MoveSheet:
        raise ActionNotVerifiedError("no copy sheet here")

    def confirm_copy(self, sheet: MoveSheet) -> None:
        raise ActionNotVerifiedError("no copy sheet here")

    def confirm_move(self, sheet: MoveSheet) -> None:
        self.sheet = False
        if self.pane is not None:
            self.pane.move_to(self.targets[0].folder)


@dataclass
class FakeFolderPane:
    gateway: FakeOutlookGateway
    works: bool = True
    editing: str | None = None
    adding: bool = False
    editable: bool = True
    offered: tuple[str, ...] = OFFERED
    starred: set[str] = field(default_factory=set)
    chosen: list[str] = field(default_factory=list)

    def folders(self) -> list[Folder]:
        return parse_folders(self.gateway.folder_rows())

    def menu(self) -> dict[str, bool]:
        starred = self.gateway.folder in self.starred
        hidden = "Add to Favorites" if starred else "Remove from Favorites"
        return {title: True for title in self.offered if title != hidden}

    def choose(self, title: str) -> None:
        self.chosen.append(title)
        name = self.gateway.folder
        if not self.works:
            return
        if title == "Add to Favorites":
            self.starred.add(name)
        elif title == "Remove from Favorites":
            self.starred.discard(name)
        elif title == "Rename Folder":
            self.editing = name
        elif title == "New Folder":
            self.adding, self.editing = True, "Untitled Folder"
            self._add("Untitled Folder", name)

    def edited_name(self) -> str | None:
        return self.editing

    def enter_name(self, name: str) -> None:
        if not self.editable or self.editing is None:
            raise ActionNotVerifiedError("Outlook did not take the new folder name")
        index = self._index(self.editing)
        level = self.gateway.folders[index].level or 0
        self.gateway.folders[index] = folder_row(name, level=level)
        self.editing = None

    def move_to(self, parent: str) -> None:
        moved = self.gateway.folders.pop(self._index(self.gateway.folder))
        self._add(moved.description, parent)

    def _add(self, name: str, parent: str) -> None:
        index = self._index(parent)
        level = (self.gateway.folders[index].level or 0) + 1
        self.gateway.folders.insert(index + 1, folder_row(name, level=level))

    def _index(self, name: str) -> int:
        rows = self.gateway.folders
        return next(n for n in reversed(range(len(rows))) if rows[n].description == name)


@dataclass
class FolderRig:
    service: FolderService
    pane: FakeFolderPane
    sheets: FolderSheets
    outlook: OutlookRig


def folder_rig() -> FolderRig:
    gateway = FakeOutlookGateway()
    gateway.folders = [
        folder_row("Favorites", level=0),
        folder_row(ACCOUNT, level=0),
        folder_row("Inbox", level=1),
        folder_row("Projects", level=1),
        folder_row("Harbor", level=2),
        folder_row("Travel", level=1),
        folder_row("Archive", level=1),
        folder_row("Deleted Items", level=1),
        folder_row("Old", level=2),
    ]
    rig = outlook_rig(gateway)
    pane = FakeFolderPane(gateway)
    sheets = FolderSheets(OrganizeOutlook(mails={}), pane=pane)
    sheets.targets = (MoveTarget("Projects", ACCOUNT, f"Projects, {ACCOUNT}"),)
    driver = rig.driver
    mover = Mover(sheets, driver.waiter, lambda: ACCOUNT, sheets)
    service = FolderService(pane, mover, driver.rows, driver.scope, driver.waiter)
    return FolderRig(service, pane, sheets, rig)
