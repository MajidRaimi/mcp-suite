from __future__ import annotations

from dataclasses import dataclass, replace
from pathlib import Path
from typing import Any

from office_mcp.features.outlook.gateway import OutlookGateway
from office_mcp.features.outlook.mail.downloads import DownloadsWatcher, move_into, size_matches
from office_mcp.features.outlook.mail.save_panel import SavePanel
from office_mcp.features.outlook.matching import pane_identity
from office_mcp.features.outlook.reading import AttachmentEntry, attachment_entries, parse_email
from office_mcp.features.outlook.service import OpenedEmail, OutlookService, PanePage
from office_mcp.shared.errors import AttachmentError, OfficeError, error_text
from office_mcp.shared.menus import PopupMenus
from office_mcp.shared.node import Node
from office_mcp.shared.runner import Deadline
from office_mcp.shared.waiting import Waiter

DOWNLOAD_ITEM = ("Download",)
DOWNLOAD_TIMEOUT = 30.0
ATTACHMENT_WAIT = 4.0
PANE_BODY_LIMIT = 2000
OUT_OF_TIME = "not tried, the time was up"


@dataclass(frozen=True)
class SavedAttachment:
    path: Path
    name: str
    size_bytes: int
    notes: tuple[str, ...] = ()

    def to_record(self) -> dict[str, Any]:
        return {
            "path": str(self.path),
            "name": self.name,
            "size_bytes": self.size_bytes,
            "notes": list(self.notes),
        }


@dataclass(frozen=True)
class SavedFiles:
    files: tuple[SavedAttachment, ...]
    not_saved: tuple[str, ...]
    notes: tuple[str, ...]

    def to_record(self) -> dict[str, Any]:
        return {
            "count": len(self.files),
            "files": [
                {"path": str(file.path), "name": file.name, "size_bytes": file.size_bytes}
                for file in self.files
            ],
            "not_saved": list(self.not_saved),
            "notes": list(self.notes),
        }


def shown_entries(pane: Node | None) -> list[AttachmentEntry] | None:
    return (attachment_entries(pane) or None) if pane is not None else None


def named_entries(pane: Node | None, name: str) -> list[AttachmentEntry] | None:
    if pane is None:
        return None
    found = [entry for entry in attachment_entries(pane) if entry.attachment.name == name]
    return found or None


def missing_error(pane: Node, name: str) -> AttachmentError:
    names = ", ".join(entry.attachment.name for entry in attachment_entries(pane)) or "none"
    return AttachmentError(f"no attachment named {name!r}; attachments: {names}")


class AttachmentService:
    def __init__(
        self,
        core: OutlookService,
        gateway: OutlookGateway,
        popups: PopupMenus,
        panel: SavePanel,
        watcher: DownloadsWatcher,
        directory: Path,
        waiter: Waiter,
        timeout: float = DOWNLOAD_TIMEOUT,
    ) -> None:
        self._core = core
        self._gateway = gateway
        self._popups = popups
        self._panel = panel
        self._watcher = watcher
        self._directory = directory
        self._waiter = waiter
        self._timeout = timeout

    def save(self, ref: str, name: str, folder: str | None, keep_unread: bool) -> SavedAttachment:
        self._core.warnings()
        with self._core.scope(foreground=True) as ui:
            page = PanePage(PANE_BODY_LIMIT, max_messages=1)
            conversation = self._core.open(ui, ref, folder, keep_unread, page, keys_only=True)
            saved = self._keep(self._entry(conversation.opened, name))
            notes = conversation.close()
        return replace(saved, notes=(*notes, *self._core.warnings()))

    def save_all(
        self, ref: str, folder: str | None, keep_unread: bool, deadline: Deadline
    ) -> SavedFiles:
        self._core.warnings()
        with self._core.scope(foreground=True) as ui:
            page = PanePage(PANE_BODY_LIMIT, max_messages=1)
            conversation = self._core.open(ui, ref, folder, keep_unread, page, keys_only=True)
            opened = conversation.opened
            count = len(self._all_entries(opened))
            files: list[SavedAttachment] = []
            missed: list[str] = []
            for position in range(count):
                entry = self._all_entries(opened)[position]
                if deadline.expired():
                    missed.append(f"{entry.attachment.name}: {OUT_OF_TIME}")
                    continue
                try:
                    files.append(self._keep(entry))
                except AttachmentError as error:
                    missed.append(f"{entry.attachment.name}: {error_text(error)}")
            notes = conversation.close()
        return SavedFiles(tuple(files), tuple(missed), (*notes, *self._core.warnings()))

    def _keep(self, entry: AttachmentEntry) -> SavedAttachment:
        saved = move_into(self._download(entry), self._directory, entry.attachment.name)
        return SavedAttachment(saved, entry.attachment.name, saved.stat().st_size)

    def _all_entries(self, opened: OpenedEmail) -> list[AttachmentEntry]:
        found = self._waiter.until(lambda: shown_entries(self._pane_of(opened)), ATTACHMENT_WAIT)
        if found is None:
            raise AttachmentError("Outlook shows no attachments for this mail")
        return found

    def _entry(self, opened: OpenedEmail, name: str) -> AttachmentEntry:
        found = self._waiter.until(
            lambda: named_entries(self._pane_of(opened), name), ATTACHMENT_WAIT
        )
        if found is None and self._pane_of(opened) is None:
            raise AttachmentError(
                f"Outlook shows another message than {opened.email.subject[:60]!r} now, so "
                "nothing was saved; try again"
            )
        if found is None:
            raise missing_error(opened.pane, name)
        if len(found) > 1:
            raise AttachmentError(f"several attachments are named {name!r}; none was saved")
        return found[0]

    def _pane_of(self, opened: OpenedEmail) -> Node | None:
        pane = self._gateway.reading_pane(with_body=False)
        shown = pane_identity(parse_email(pane)) if pane is not None else None
        wanted = pane_identity(opened.email)
        same = shown is not None and wanted is not None and shown.same_header(wanted)
        return pane if same else None

    def _download(self, entry: AttachmentEntry) -> Path:
        button = entry.menu_button
        if button is None or button.handle is None:
            raise AttachmentError(f"the attachment {entry.attachment.name!r} has no menu")
        self._panel.require_absent()
        before = self._watcher.snapshot()
        try:
            self._choose_download(button.handle)
            self._panel.confirm(entry.attachment.name, before)
            downloaded = self._watcher.wait_for(entry.attachment.name, before, self._timeout)
        except BaseException as error:
            self._cancel_panel(error)
            raise
        actual = downloaded.stat().st_size
        if not size_matches(entry.attachment.size, actual):
            raise AttachmentError(
                f"the downloaded file {downloaded.name!r} has {actual} bytes, but Outlook "
                f"shows {entry.attachment.size}; it was left in {downloaded.parent}"
            )
        return downloaded

    def _choose_download(self, button: object) -> None:
        menu = self._popups.open(button, "AXShowMenu")
        try:
            self._popups.choose(menu, DOWNLOAD_ITEM)
        finally:
            self._popups.close(menu)

    def _cancel_panel(self, error: BaseException) -> None:
        try:
            self._panel.cancel()
        except OfficeError as failure:
            error.add_note(error_text(failure))
