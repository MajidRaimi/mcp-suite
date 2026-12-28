from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass, field
from email import message_from_bytes
from email.message import EmailMessage
from email.policy import default
from pathlib import Path
from typing import Any, Literal, Protocol

from office_mcp.features.outlook.mail.attachments import DOWNLOAD_TIMEOUT, PANE_BODY_LIMIT
from office_mcp.features.outlook.mail.downloads import (
    SEPARATORS,
    DownloadsWatcher,
    move_into,
    safe_name,
)
from office_mcp.features.outlook.mail.print_sheet import PrintSheet
from office_mcp.features.outlook.models import Email
from office_mcp.features.outlook.service import OutlookService, PanePage, require_message
from office_mcp.shared.errors import AttachmentError, OfficeError, UiTimeoutError, error_text
from office_mcp.shared.menus import MenuBar
from office_mcp.shared.text import normalize

MessageFormat = Literal["eml", "pdf"]
SAVE_AS = ("File", "Save As...")
EMAIL_FORMAT = "Email Message"
PDF_START = b"%PDF"
NAME_CHARS = 100
UNTITLED = "message"
NO_FILE = "No complete file arrived in the download folder."
HEADERS: Mapping[str, str] = {
    "from": "From",
    "reply_to": "Reply-To",
    "return_path": "Return-Path",
    "message_id": "Message-ID",
    "authentication_results": "Authentication-Results",
    "list_unsubscribe": "List-Unsubscribe",
}


class NamedSavePanel(Protocol):
    def require_absent(self) -> None: ...

    def save_as(self, stem: str, suffix: str, taken: frozenset[str], kind: str | None) -> None: ...

    def cancel(self) -> None: ...


@dataclass(frozen=True)
class SavedMessage:
    path: Path
    headers: Mapping[str, str | None] | None = None
    notes: tuple[str, ...] = field(default=())

    def to_record(self) -> dict[str, Any]:
        return {
            "path": str(self.path),
            "name": self.path.name,
            "size_bytes": self.path.stat().st_size,
            "headers": None if self.headers is None else dict(self.headers),
            "notes": list(self.notes),
        }


class MessageSaver:
    def __init__(
        self,
        core: OutlookService,
        menus: MenuBar,
        panel: NamedSavePanel,
        printer: PrintSheet,
        watcher: DownloadsWatcher,
        directory: Path,
        timeout: float = DOWNLOAD_TIMEOUT,
    ) -> None:
        self._core = core
        self._menus = menus
        self._panel = panel
        self._printer = printer
        self._watcher = watcher
        self._directory = directory
        self._timeout = timeout

    def save(
        self, ref: str, kind: MessageFormat, folder: str | None, keep_unread: bool
    ) -> SavedMessage:
        self._core.warnings()
        with self._core.scope(foreground=True) as ui:
            page = PanePage(PANE_BODY_LIMIT, max_messages=1)
            conversation = self._core.open(ui, ref, folder, keep_unread, page, keys_only=True)
            email = conversation.opened.email
            require_message(email)
            written = self._write(email, kind)
            headers = self._checked(written, email, kind)
            saved = move_into(written, self._directory, written.name)
            notes = conversation.close()
        return SavedMessage(saved, headers, (*notes, *self._core.warnings()))

    def _write(self, email: Email, kind: MessageFormat) -> Path:
        self._printer.require_absent()
        self._panel.require_absent()
        stem, suffix = file_stem(email.subject), f".{kind}"
        before = self._watcher.snapshot()
        try:
            if kind == "eml":
                self._menus.press(SAVE_AS)
            else:
                self._printer.save_as_pdf()
            self._panel.save_as(stem, suffix, before, EMAIL_FORMAT if kind == "eml" else None)
            written = self._watcher.wait_for(f"{stem}{suffix}", before, self._timeout)
        except UiTimeoutError as error:
            self._close_windows(error)
            raise AttachmentError(NO_FILE) from error
        except BaseException as error:
            self._close_windows(error)
            raise
        self._printer.cancel()
        return written

    def _close_windows(self, error: BaseException) -> None:
        for window in (self._panel, self._printer):
            try:
                window.cancel()
            except OfficeError as failure:
                error.add_note(error_text(failure))

    def _checked(
        self, written: Path, email: Email, kind: MessageFormat
    ) -> Mapping[str, str | None] | None:
        content = written.read_bytes()
        if kind == "pdf":
            if not content.startswith(PDF_START):
                raise AttachmentError(f"{NO_FILE} {written} is not a PDF and was left there")
            return None
        message = message_from_bytes(content, policy=default)
        if normalize(header_text(message, "Subject") or "") != normalize(email.subject):
            raise AttachmentError(
                f"{written} holds another mail than the one asked for and was left there"
            )
        return {name: header_text(message, header) for name, header in HEADERS.items()}


def file_stem(subject: str) -> str:
    words = " ".join(SEPARATORS.sub(" ", subject).split())[:NAME_CHARS].strip(" .")
    return safe_name(words) if words else UNTITLED


def header_text(message: EmailMessage, name: str) -> str | None:
    values = message.get_all(name) or []
    return "; ".join(" ".join(str(value).split()) for value in values) or None
