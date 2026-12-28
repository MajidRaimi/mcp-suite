from __future__ import annotations

from collections.abc import Callable, Sequence
from dataclasses import dataclass, field, replace
from datetime import date

from office_mcp.features.outlook.actions.flags import Flagger, FlagState
from office_mcp.features.outlook.actions.gateway import ActionsGateway, CopyGateway
from office_mcp.features.outlook.actions.items import detailed
from office_mcp.features.outlook.actions.labels import TURNED_READ, Labeler, MarkChange
from office_mcp.features.outlook.actions.move import (
    COPY_UNSURE,
    Destination,
    FolderDestination,
    Mover,
    TabDestination,
    resolve_destination,
    same_folder,
)
from office_mcp.features.outlook.actions.neighbors import UnreadKeeper
from office_mcp.features.outlook.actions.snooze import Snoozer, SnoozeUntil
from office_mcp.features.outlook.actions.watch import RowWatch, Target, is_unread
from office_mcp.features.outlook.folders.service import FolderService
from office_mcp.features.outlook.gateway import OutlookGateway
from office_mcp.features.outlook.listing import parse_folders, shared_key
from office_mcp.features.outlook.models import Folder, Row
from office_mcp.features.outlook.notices import Notices
from office_mcp.features.outlook.place import mail_title, selected_folder_path
from office_mcp.features.outlook.rows import (
    KEYS_ONLY,
    FolderLocator,
    Locator,
    RowFinder,
    SearchLocator,
    is_key,
)
from office_mcp.features.outlook.view import button_titled
from office_mcp.features.outlook.window import OutlookMode
from office_mcp.shared.errors import (
    AccessibilityError,
    ActionNotVerifiedError,
    ActivationError,
    AppNotRunningError,
    BusyError,
    ForbiddenActionError,
    MenuStuckError,
    OfficeError,
    OutlookUnavailableError,
    SessionUnavailableError,
    TargetError,
    ToolDisabledError,
    error_text,
)
from office_mcp.shared.events import Key, Modifier, Shortcut
from office_mcp.shared.node import Node
from office_mcp.shared.results import ActionResult, ItemResult
from office_mcp.shared.runner import Deadline
from office_mcp.shared.scope import ScopeFactory, ScopeOptions, UiScope
from office_mcp.shared.text import normalize
from office_mcp.shared.waiting import Waiter

MAX_REFS = 25
ARCHIVE = "Archive"
ARCHIVE_FOLDER = "Archive"
DELETED_ITEMS = "Deleted Items"
ARCHIVE_MENU = ("Message", "Archive")
ARCHIVE_SHORTCUT = Shortcut(Key.E, Modifier.CONTROL)
DELETE_MENU = ("Edit", "Delete")
DELETE_SHORTCUT = Shortcut(Key.DELETE, Modifier.COMMAND)
ROW_ARCHIVED = "archived with the row action"
ROW_ARCHIVE_UNVERIFIED = (
    "the Archive row action was pressed but the row is still listed, so it was not pressed "
    "again; not verified, check Archive"
)
ALERT_WAIT = 5.0
ARRIVAL_WAIT = 4.0
KEPT_UNREAD = "it was found there and is unread, as before"
ARRIVED_READ = (
    "it left the list, but it was unread before and could not be confirmed as unread in the new "
    "folder"
)
CANCEL = "Cancel"
NO_FOLDER_CHANGES = "changing folders is not available here"
COPY_REFUSED = "a copy can go to a mail folder, but not to Focused, Other or Deleted Items"
COPY_SCAN_ROWS = 200
NOT_LISTED = "it is not in the list any more, so read or unread was not changed"
PERMANENT = "permanent"
PROTECTED_FOLDERS = frozenset({"deleted items", "recoverable items"})
PATH_SEPARATOR = "/"
FOREGROUND = ScopeOptions(foreground=True)
ABORTING: tuple[type[OfficeError], ...] = (
    AccessibilityError,
    AppNotRunningError,
    OutlookUnavailableError,
    ActivationError,
    SessionUnavailableError,
    BusyError,
    ForbiddenActionError,
    MenuStuckError,
)

ItemAction = Callable[[UiScope, Target], ItemResult]


@dataclass
class BatchLog:
    items: list[ItemResult] = field(default_factory=list)
    skipped: list[str] = field(default_factory=list)


def validated_keys(refs: Sequence[str]) -> tuple[str, ...]:
    keys = tuple(dict.fromkeys(ref.strip() for ref in refs))
    if not keys:
        raise TargetError("pass at least one key from outlook_conversations or outlook_search")
    if len(keys) > MAX_REFS:
        raise TargetError(f"pass at most {MAX_REFS} keys per call")
    if not all(is_key(key) for key in keys):
        raise TargetError(KEYS_ONLY)
    return keys


def is_protected_folder(folder: str, folders: Sequence[Folder]) -> bool:
    wanted = normalize(folder)
    paths = [folder, *(item.path for item in folders if wanted in folder_keys(item))]
    return any(
        normalize(part) in PROTECTED_FOLDERS
        for path in paths
        for part in path.split(PATH_SEPARATOR)
    )


def protected_error(folder: str) -> ForbiddenActionError:
    return ForbiddenActionError(
        f"{folder!r} is Deleted Items or Recoverable Items, where Delete is permanent; "
        "nothing was deleted"
    )


def folder_keys(folder: Folder) -> tuple[str, str]:
    return (normalize(folder.name), normalize(folder.path))


def sheet_text(sheet: Node) -> str:
    pieces = (part for node in sheet.walk() for part in (node.title, node.value, node.description))
    return " ".join(" ".join(piece.split()) for piece in pieces if piece.strip())


def done_note(items: Sequence[ItemResult]) -> str:
    done = [item.ref for item in items if item.ok]
    listed = ", ".join(done) if done else "none"
    return f"done before the stop: {listed}"


class ActionsService:
    def __init__(
        self,
        outlook: OutlookGateway,
        gateway: ActionsGateway,
        rows: RowFinder,
        scopes: ScopeFactory,
        waiter: Waiter,
        today: Callable[[], date],
        notices: Notices | None = None,
        copies: CopyGateway | None = None,
        folders: FolderService | None = None,
    ) -> None:
        self._folder_service = folders
        self._notices = notices if notices is not None else Notices()
        self._outlook = outlook
        self._gateway = gateway
        self._rows = rows
        self._scopes = scopes
        self._waiter = waiter
        self._watch = RowWatch(outlook, waiter, today)
        self._keeper = UnreadKeeper(outlook, gateway, self._watch)
        self._flagger = Flagger(outlook, gateway, self._watch, self._keeper)
        self._labeler = Labeler(outlook, gateway, self._watch, self._keeper)
        self._mover = Mover(gateway, waiter, outlook.account, copies)
        self._snoozer = Snoozer(gateway, rows, waiter, self._relocate)

    def archive(self, refs: Sequence[str], folder: str | None, deadline: Deadline) -> ActionResult:
        return self._batch("archive", refs, folder, deadline, lambda _scope: self._archive)

    def delete(self, refs: Sequence[str], folder: str | None, deadline: Deadline) -> ActionResult:
        result = self._batch("delete", refs, folder, deadline, lambda _scope: self._deleter(folder))
        return replace(result, extra={"moved_to": DELETED_ITEMS})

    def move(
        self, refs: Sequence[str], destination: str, folder: str | None, deadline: Deadline
    ) -> ActionResult:
        chosen: list[Destination] = []

        def prepare(_scope: UiScope) -> ItemAction:
            target = resolve_destination(destination, self._folders())
            chosen.append(target)
            return lambda scope, item: self._move(scope, item, target)

        result = self._batch("move", refs, folder, deadline, prepare)
        label = chosen[0].label if chosen else destination
        return replace(result, extra={"destination": label})

    def mark(
        self, refs: Sequence[str], read: bool, folder: str | None, deadline: Deadline
    ) -> ActionResult:
        action = "mark_read" if read else "mark_unread"
        return self._batch(
            action, refs, folder, deadline, lambda _scope: lambda _s, item: self._mark(item, read)
        )

    def change(
        self, refs: Sequence[str], change: MarkChange, folder: str | None, deadline: Deadline
    ) -> ActionResult:
        change.require_valid()
        if not change.labels and change.read is not None:
            return self.mark(refs, change.read, folder, deadline)
        return self._batch(
            "mark",
            refs,
            folder,
            deadline,
            lambda _scope: lambda _s, item: self._change(item, change),
        )

    def copy(
        self, refs: Sequence[str], destination: str, folder: str | None, deadline: Deadline
    ) -> ActionResult:
        chosen: list[FolderDestination] = []

        def prepare(_scope: UiScope) -> ItemAction:
            folders = self._folders()
            target = resolve_destination(destination, folders)
            if isinstance(target, TabDestination) or is_protected_folder(target.path, folders):
                raise TargetError(COPY_REFUSED)
            chosen.append(target)
            return lambda scope, item: self._copy(scope, item, target)

        result = self._batch("copy", refs, folder, deadline, prepare)
        return replace(result, extra={"destination": chosen[0].label})

    def snooze(
        self, refs: Sequence[str], until: SnoozeUntil, folder: str | None, deadline: Deadline
    ) -> ActionResult:
        return self._batch(
            "snooze",
            refs,
            folder,
            deadline,
            lambda _scope: lambda _s, item: self._snoozer.apply(item, until),
        )

    def flag(
        self, refs: Sequence[str], state: FlagState, folder: str | None, deadline: Deadline
    ) -> ActionResult:
        return self._batch(
            "flag",
            refs,
            folder,
            deadline,
            lambda _scope: lambda _s, item: self._flagger.apply(item, state),
        )

    def _batch(
        self,
        action: str,
        refs: Sequence[str],
        folder: str | None,
        deadline: Deadline,
        prepare: Callable[[UiScope], ItemAction],
    ) -> ActionResult:
        keys = validated_keys(refs)
        log = BatchLog()
        self._notices.take()
        with self._scopes(FOREGROUND) as scope:
            handle = prepare(scope)
            targets = [(key, self._rows.places_for(key, folder)) for key in keys]
            for position, (key, places) in enumerate(targets):
                if deadline.expired():
                    log.skipped.extend(keys[position:])
                    break
                log.items.append(self._run_item(scope, key, places, handle, log))
        return ActionResult(
            action=action,
            items=tuple(log.items),
            skipped=tuple(log.skipped),
            focus=scope.focus,
            notes=self._notices.take(),
        )

    def _run_item(
        self,
        scope: UiScope,
        key: str,
        places: Sequence[Locator],
        handle: ItemAction,
        log: BatchLog,
    ) -> ItemResult:
        try:
            scope.ensure_front()
            locator, row = self._rows.locate(key, places)
            self._watch.follow(row)
            result = replace(handle(scope, Target(row.summary.key, locator, row)), ref=key)
        except ABORTING as error:
            error.add_note(done_note(log.items))
            raise
        except OfficeError as error:
            return failed(key, error)
        return result

    def _archive(self, scope: UiScope, target: Target) -> ItemResult:
        if ARCHIVE not in self._outlook.row_actions(target.row.node):
            result = self._relocate(target, ARCHIVE_FOLDER, self._menu_archive)
            return self._unread_on_arrival(target, result, ARCHIVE_FOLDER)
        place = self._watch.place_of(target.row)
        self._outlook.perform_row_action(target.row.node, ARCHIVE)
        if self._watch.wait_left(place):
            return moved(
                target, ARCHIVE_FOLDER, left_note("archived with the row action", ARCHIVE_FOLDER)
            )
        if self._watch.find(target.key) is None:
            return moved(target, ARCHIVE_FOLDER, unsure_note(ARCHIVE_FOLDER), ok=False)
        return moved(target, ARCHIVE_FOLDER, ROW_ARCHIVE_UNVERIFIED, ok=False)

    def _menu_archive(self) -> str:
        self._gateway.press_menu(ARCHIVE_MENU, ARCHIVE_SHORTCUT)
        return "archived with Message > Archive"

    def _deleter(self, hint: str | None) -> ItemAction:
        folders = self._folders()
        if hint and is_protected_folder(hint, folders):
            raise protected_error(hint)
        return lambda _s, target: self._delete(target, folders)

    def _delete(self, target: Target, folders: Sequence[Folder]) -> ItemResult:
        self._refuse_protected(target, folders)
        return self._relocate(target, DELETED_ITEMS, lambda: self._press_delete(target))

    def _refuse_protected(self, target: Target, folders: Sequence[Folder]) -> None:
        folder = target.folder
        if not folder and isinstance(target.locator, SearchLocator):
            raise ForbiddenActionError(
                "the search result does not say which folder it is in, so it was not deleted"
            )
        shown: tuple[str, ...] = ()
        if self._outlook.mode() is OutlookMode.MAIL:
            shown = (mail_title(self._outlook).folder, selected_folder_path(self._outlook))
        protected = [
            name for name in (folder, *shown) if name and is_protected_folder(name, folders)
        ]
        if protected:
            raise protected_error(protected[0])

    def _press_delete(self, target: Target) -> str:
        self._gateway.press_menu(DELETE_MENU, DELETE_SHORTCUT)
        self._waiter.until(
            lambda: bool(self._outlook.alert_sheets()) or self._watch.find(target.key) is None,
            ALERT_WAIT,
        )
        sheets = self._outlook.alert_sheets()
        if sheets:
            self._refuse_alert(sheets[0])
        count = target.row.summary.message_count
        noun = "message" if count == 1 else "messages"
        return f"{count} {noun} moved to {DELETED_ITEMS}"

    def _refuse_alert(self, sheet: Node) -> None:
        text = sheet_text(sheet)
        button = button_titled(sheet, CANCEL)
        if button is not None:
            self._outlook.press_button(button)
        state = "cancelled" if button is not None else "left open"
        if PERMANENT in text.casefold():
            raise ForbiddenActionError(
                f"Outlook asked to delete permanently and the alert was {state}; nothing was "
                f"deleted. Alert: {text[:200]!r}"
            )
        raise ActionNotVerifiedError(
            f"Outlook showed an alert after Delete and it was {state}: {text[:200]!r}"
        )

    def _move(self, scope: UiScope, target: Target, destination: Destination) -> ItemResult:
        if isinstance(destination, TabDestination):
            if target.row.summary.view == destination.tab.value:
                raise TargetError(f"it is already in the {destination.tab.value} tab")
            if self._outlook.focused_tab() is None:
                raise TargetError("this folder has no Focused and Other tabs")
            tab = destination.tab
            return self._relocate(target, destination.label, lambda: self._mover.to_tab(tab))
        return self._move_to_folder(scope, target, destination)

    def _move_to_folder(
        self, scope: UiScope, target: Target, destination: FolderDestination
    ) -> ItemResult:
        if same_folder(target.folder, destination):
            raise TargetError(f"it is already in {destination.label!r}")
        result = self._relocate(
            target, destination.label, lambda: self._mover.to_folder(scope, destination)
        )
        return self._unread_on_arrival(target, result, destination.label)

    def _unread_on_arrival(self, target: Target, result: ItemResult, folder: str) -> ItemResult:
        if not result.ok or not target.row.summary.unread:
            return result
        try:
            kept = self._keep_unread_in(folder, shared_key(target.row.summary))
        except OfficeError:
            kept = False
        note = KEPT_UNREAD if kept else ARRIVED_READ
        return replace(result, detail=result.detail.replace(unopened(folder), note))

    def _keep_unread_in(self, folder: str, key: str) -> bool:
        row = self._waiter.until(lambda: self._arrived(folder, key), ARRIVAL_WAIT)
        if row is None:
            return False
        self._watch.follow(row)
        if row.summary.unread:
            return True
        kept = self._keeper.mark_unread(row)
        self._outlook.deselect(row.node)
        return kept

    def _arrived(self, folder: str, key: str) -> Row | None:
        place = FolderLocator(folder)
        rows = self._rows.glance(place, lambda rows: has_key(rows, key))
        found = next((row for row in rows if row.summary.key == key), None)
        if found is not None:
            self._rows.register(found, place)
        return found

    def _relocate(self, target: Target, location: str, act: Callable[[], str]) -> ItemResult:
        watched = self._keeper.neighbors(target.key)
        notes: list[str] = []
        if not target.row.summary.unread:
            self._keeper.select(target.row)
        elif not self._keeper.mark_unread(target.row):
            notes.append("it could not be kept unread")
        self._keeper.require_selected(target.row)
        place = self._watch.place_of(target.row)
        done = act()
        left = self._watch.wait_left(place)
        listed = not left and self._watch.find(target.key) is not None
        notes.extend(self._keeper.restore_neighbors(watched))
        if left:
            return moved(target, location, "; ".join([left_note(done, location), *notes]))
        still = f"still listed in {target.folder or 'the list'}"
        detail = still if listed else unsure_note(location)
        return moved(target, location, "; ".join([detail, *notes]), ok=False)

    def _change(self, target: Target, change: MarkChange) -> ItemResult:
        item = self._labeler.apply(target, change)
        if change.read is None:
            return item
        try:
            shown = self._watch.find(target.key)
            if shown is None:
                return replace(item, verified=False, detail=f"{item.detail}; {NOT_LISTED}")
            read = self._mark(replace(target, row=shown), change.read)
        except ABORTING as error:
            error.add_note(f"{target.label[:120]!r}: {item.detail}")
            raise
        except OfficeError as error:
            detail = f"{item.detail}; read or unread failed: {error_text(error)}"
            return replace(item, ok=False, verified=False, detail=detail)
        return replace(
            item,
            ok=item.ok and read.ok,
            verified=item.verified and read.verified,
            detail=f"{item.detail}; {read.detail}",
        )

    def _copy(self, scope: UiScope, target: Target, destination: FolderDestination) -> ItemResult:
        if same_folder(target.folder, destination):
            raise TargetError(f"it is already in {destination.label!r}")
        key = shared_key(target.row.summary)
        unread = target.row.summary.unread
        before = self._count_in(destination.label, key)
        row = self._rows.refresh(target.key, target.locator)
        self._keeper.select(row)
        self._mover.copy_to_folder(scope, destination)
        try:
            return self._checked_copy(replace(target, row=row), destination, key, before, unread)
        except ABORTING as error:
            error.add_note(COPY_UNSURE)
            raise
        except OfficeError as error:
            detail = f"{COPY_UNSURE} {error_text(error)}"
            return detailed(moved(target, destination.label, detail, ok=False), copy_ref=None)

    def _checked_copy(
        self,
        target: Target,
        destination: FolderDestination,
        key: str,
        before: int,
        unread: bool,
    ) -> ItemResult:
        row = target.row
        stays = self._watch.find(target.key) is not None
        kept = not unread or self._keeper.mark_unread(row)
        self._outlook.deselect(row.node)
        arrived = self._waiter.until(
            lambda: self._count_in(destination.label, key) > before, ARRIVAL_WAIT
        )
        notes = [
            copied_note(destination.label) if arrived and stays else COPY_UNSURE,
            *(() if kept else (TURNED_READ,)),
        ]
        item = moved(target, destination.label, "; ".join(notes))
        verified = arrived is True and stays
        return detailed(replace(item, verified=verified), copy_ref=key if verified else None)

    def _count_in(self, folder: str, key: str) -> int:
        rows = self._rows.glance(FolderLocator(folder), lambda rows: len(rows) >= COPY_SCAN_ROWS)
        return sum(1 for row in rows if shared_key(row.summary) == key)

    def _mark(self, target: Target, read: bool) -> ItemResult:
        summary = target.row.summary
        wanted = "read" if read else "unread"
        if summary.unread != read:
            return stayed(target, True, f"already {wanted}")
        verified = (
            self._keeper.mark_read(target.row) if read else self._keeper.mark_unread(target.row)
        )
        self._outlook.deselect(target.row.node)
        if verified:
            return stayed(target, True, f"marked {wanted}")
        current = self._watch.find(target.key)
        state = (
            "unknown" if current is None else ("unread" if is_unread(current.summary) else "read")
        )
        return stayed(target, False, f"Outlook still shows it as {state}", ok=False)

    def folders(self) -> FolderService:
        if self._folder_service is None:
            raise ToolDisabledError(NO_FOLDER_CHANGES)
        return self._folder_service

    def _folders(self) -> list[Folder]:
        return parse_folders(self._outlook.folder_rows())


def has_key(rows: Sequence[Row], key: str) -> bool:
    return any(row.summary.key == key for row in rows)


def left_note(done: str, location: str) -> str:
    return f"{done}; {unopened(location)}"


def copied_note(location: str) -> str:
    return f"copied; to act on the copy pass its key together with folder {location!r}"


def unopened(location: str) -> str:
    return f"it left the list, {location!r} was not opened to check it"


def unsure_note(location: str) -> str:
    return (
        "the action was pressed but the message list could not be read well enough to prove that "
        f"it worked; check {location!r} before trying again"
    )


def failed(key: str, error: OfficeError) -> ItemResult:
    return ItemResult(
        ref=key, ok=False, label="", location="", verified=False, detail=error_text(error)
    )


def moved(target: Target, location: str, detail: str, ok: bool = True) -> ItemResult:
    return ItemResult(
        ref=target.key,
        ok=ok,
        label=target.label,
        location=location,
        verified=ok,
        detail=detail,
    )


def stayed(target: Target, verified: bool, detail: str, ok: bool = True) -> ItemResult:
    return ItemResult(
        ref=target.key,
        ok=ok,
        label=target.label,
        location=target.folder,
        verified=verified,
        detail=detail,
    )
