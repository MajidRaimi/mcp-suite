from __future__ import annotations

from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass, replace

from office_mcp.features.outlook.actions.move import (
    FOLDER_UNSURE,
    FolderDestination,
    Mover,
    pick_folder,
)
from office_mcp.features.outlook.folders.gateway import FolderPane
from office_mcp.features.outlook.models import Folder
from office_mcp.features.outlook.rows import RowFinder
from office_mcp.shared.errors import ForbiddenActionError, OfficeError, TargetError
from office_mcp.shared.results import ChangeResult, ChangeStatus
from office_mcp.shared.scope import ScopeFactory, ScopeOptions, UiScope
from office_mcp.shared.text import normalize
from office_mcp.shared.waiting import Waiter

SEPARATOR = "/"
NEW_FOLDER = "New Folder"
RENAME = "Rename Folder"
MOVE = "Move Folder..."
ADD_FAVORITE = "Add to Favorites"
REMOVE_FAVORITE = "Remove from Favorites"
CHANGE_WAIT = 6.0
NAME_LIMIT = 120
FOREGROUND = ScopeOptions(foreground=True)
PROTECTED = frozenset(
    {
        "inbox",
        "drafts",
        "sent",
        "sent items",
        "outbox",
        "archive",
        "deleted items",
        "junk email",
        "snoozed",
        "conversation history",
        "rss feeds",
        "groups",
        "saved searches",
        "favorites",
    }
)
TRASH = frozenset({"deleted items", "junk email", "recoverable items"})
ONE_CHANGE = (
    "ask for one change: create with parent, or new_name, or favorite, or parent alone to move "
    "the folder"
)
NEEDS_PARENT = "Outlook offers new folders only inside another folder, so pass parent"
KEYS_VOID = "keys from this folder no longer work; list it again"
NO_UNDO = "this server cannot remove the new folder; delete it in Outlook if it is not wanted"


@dataclass(frozen=True)
class FolderChange:
    folder: str
    create: bool = False
    parent: str | None = None
    new_name: str | None = None
    favorite: bool | None = None

    def require_one(self) -> None:
        asked = [
            self.create,
            self.parent is not None and not self.create,
            self.new_name is not None,
            self.favorite is not None,
        ]
        if sum(asked) != 1:
            raise TargetError(ONE_CHANGE)
        if self.create and self.parent is None:
            raise TargetError(NEEDS_PARENT)


@dataclass(frozen=True)
class FolderState:
    path: str
    favorite: bool | None

    def to_record(self) -> dict[str, object]:
        return {"path": self.path, "favorite": self.favorite}


class FolderService:
    def __init__(
        self,
        pane: FolderPane,
        mover: Mover,
        rows: RowFinder,
        scopes: ScopeFactory,
        waiter: Waiter,
    ) -> None:
        self._pane = pane
        self._mover = mover
        self._rows = rows
        self._scopes = scopes
        self._waiter = waiter

    def change(self, change: FolderChange) -> ChangeResult:
        change.require_one()
        with self._scopes(FOREGROUND) as scope:
            result = self._apply(scope, change)
        return replace(result, focus=scope.focus)

    def _apply(self, scope: UiScope, change: FolderChange) -> ChangeResult:
        folders = self._pane.folders()
        if change.create:
            return self._create(scope, change.folder, change.parent or "", folders)
        folder = pick_folder(change.folder, real_folders(folders))
        if change.favorite is not None:
            return self._favorite(scope, folder, change.favorite)
        require_own(folder.name)
        if change.new_name is not None:
            return self._rename(scope, folder, change.new_name, folders)
        return self._move(scope, folder, change.parent or "", folders)

    def _favorite(self, scope: UiScope, folder: Folder, wanted: bool) -> ChangeResult:
        before = self._opened(folder)
        if before.favorite is wanted:
            return changed("favorite", before, before, scope, ChangeStatus.UNCHANGED)
        self._press(ADD_FAVORITE if wanted else REMOVE_FAVORITE)
        done = self._waiter.until(lambda: favorite_in(self._pane.menu()) is wanted, CHANGE_WAIT)
        after = replace(before, favorite=wanted) if done else None
        return changed("favorite", before, after, scope)

    def _create(
        self, scope: UiScope, name: str, parent_name: str, folders: Sequence[Folder]
    ) -> ChangeResult:
        parent = self._parent(parent_name, folders)
        wanted = child_path(parent, name)
        require_free(name, wanted, folders)
        self._opened(parent)
        known = paths(self._pane.folders())
        self._press(NEW_FOLDER)
        try:
            self._pane.enter_name(name)
        except OfficeError as error:
            left = sorted(paths(self._pane.folders()) - known)
            error.add_note(f"folder left behind: {', '.join(left) or 'none seen'}")
            raise
        done = self._wait(lambda now: normalize(wanted) in paths(now))
        after = FolderState(wanted, False) if done else None
        return changed("create", None, after, scope, target=wanted, notes=(NO_UNDO,))

    def _rename(
        self, scope: UiScope, folder: Folder, name: str, folders: Sequence[Folder]
    ) -> ChangeResult:
        wanted = SEPARATOR.join([*folder.path.split(SEPARATOR)[:-1], name])
        require_free(name, wanted, folders)
        before = self._opened(folder)
        self._press(RENAME)
        shown = self._waiter.until(self._pane.edited_name, CHANGE_WAIT)
        if shown is None or normalize(shown) != normalize(folder.name):
            raise TargetError(f"Outlook did not open {folder.name!r} for renaming")
        self._pane.enter_name(name)
        return self._replaced("rename", scope, folder, wanted, before)

    def _move(
        self, scope: UiScope, folder: Folder, parent_name: str, folders: Sequence[Folder]
    ) -> ChangeResult:
        parent = self._parent(parent_name, folders)
        if is_inside(parent.path, folder.path):
            raise TargetError("a folder cannot be moved into itself")
        wanted = child_path(parent, folder.name)
        require_free(folder.name, wanted, folders)
        before = self._opened(folder)
        self._press(MOVE)
        alone = [normalize(item.name) for item in real_folders(folders)].count(
            normalize(parent.name)
        ) == 1
        self._mover.finish_folder_move(scope, FolderDestination(parent.name, parent.path, alone))
        return self._replaced("move", scope, folder, wanted, before)

    def _replaced(
        self,
        action: str,
        scope: UiScope,
        folder: Folder,
        wanted: str,
        before: FolderState,
    ) -> ChangeResult:
        done = self._wait(
            lambda now: normalize(wanted) in paths(now) and normalize(folder.path) not in paths(now)
        )
        self._rows.forget_folder(folder.name, folder.path)
        after = replace(before, path=wanted) if done else None
        return changed(action, before, after, scope, notes=(KEYS_VOID,))

    def _parent(self, name: str, folders: Sequence[Folder]) -> Folder:
        parent = pick_folder(name, real_folders(folders))
        if any(normalize(part) in TRASH for part in parent.path.split(SEPARATOR)):
            raise ForbiddenActionError(
                f"{parent.path!r} is a place for deleted or junk mail, so no folder is put there"
            )
        return parent

    def _opened(self, folder: Folder) -> FolderState:
        self._rows.open_folder(folder.path)
        return FolderState(folder.path, favorite_in(self._pane.menu()))

    def _press(self, title: str) -> None:
        if not self._pane.menu().get(title, False):
            raise TargetError(f"Outlook does not offer {title!r} for this folder now")
        self._pane.choose(title)

    def _wait(self, ready: Callable[[list[Folder]], bool]) -> bool:
        return bool(self._waiter.until(lambda: ready(self._pane.folders()), CHANGE_WAIT))


def changed(
    action: str,
    before: FolderState | None,
    after: FolderState | None,
    scope: UiScope,
    status: ChangeStatus | None = None,
    target: str = "",
    notes: tuple[str, ...] = (),
) -> ChangeResult:
    found = status or (ChangeStatus.CHANGED if after is not None else ChangeStatus.UNCONFIRMED)
    unsure = (FOLDER_UNSURE,) if found is ChangeStatus.UNCONFIRMED else ()
    return ChangeResult(
        action=action,
        target=target or (before.path if before is not None else ""),
        before=before.to_record() if before is not None else None,
        after=after.to_record() if after is not None else None,
        status=found,
        notes=(*notes, *unsure),
        focus=scope.focus,
    )


def real_folders(folders: Sequence[Folder]) -> list[Folder]:
    return [folder for folder in folders if not folder.favorite]


def paths(folders: Sequence[Folder]) -> set[str]:
    return {normalize(folder.path) for folder in real_folders(folders)}


def favorite_in(menu: Mapping[str, bool]) -> bool | None:
    if REMOVE_FAVORITE in menu:
        return True
    return False if ADD_FAVORITE in menu else None


def child_path(parent: Folder, name: str) -> str:
    return f"{parent.path}{SEPARATOR}{name}"


def is_inside(path: str, folder: str) -> bool:
    inner, outer = normalize(path), normalize(folder)
    return inner == outer or inner.startswith(f"{outer}{SEPARATOR}")


def require_own(name: str) -> None:
    if normalize(name) in PROTECTED:
        raise ForbiddenActionError(f"{name!r} is a folder of Outlook itself and stays as it is")


def require_free(name: str, wanted: str, folders: Sequence[Folder]) -> None:
    require_own(name)
    if name != name.strip() or not name or SEPARATOR in name or len(name) > NAME_LIMIT:
        raise TargetError("the folder name is empty, too long, or holds a slash or outer spaces")
    if normalize(wanted) in paths(folders):
        raise TargetError(f"there is already a folder {wanted!r}")
