from __future__ import annotations

from dataclasses import dataclass
from enum import StrEnum
from typing import Any

from office_mcp.shared.focus import FocusOutcome


class DraftKind(StrEnum):
    NEW = "new"
    REPLY = "reply"
    REPLY_ALL = "reply_all"
    FORWARD = "forward"
    EDIT = "edit"


@dataclass(frozen=True)
class DraftPage:
    to: tuple[str, ...]
    cc: tuple[str, ...]
    bcc: tuple[str, ...]
    subject: str
    body: str
    attachments: tuple[str, ...]
    scheduled_for: str
    key: str

    def everyone(self) -> tuple[str, ...]:
        return (*self.to, *self.cc, *self.bcc)

    def to_record(self) -> dict[str, Any]:
        return {
            "to": list(self.to),
            "cc": list(self.cc),
            "bcc": list(self.bcc),
            "subject": self.subject,
            "attachments": list(self.attachments),
        }


@dataclass(frozen=True)
class DraftRequest:
    kind: DraftKind
    ref: str = ""
    to: tuple[str, ...] | None = None
    cc: tuple[str, ...] | None = None
    bcc: tuple[str, ...] | None = None
    subject: str | None = None
    body: str | None = None
    attachments: tuple[str, ...] = ()
    sensitivity: tuple[str, ...] = ()
    folder: str | None = None


@dataclass(frozen=True)
class DraftSend:
    ref: str
    to: tuple[str, ...]
    subject: str
    cc: tuple[str, ...] = ()
    bcc: tuple[str, ...] = ()
    attachments: tuple[str, ...] = ()
    send_at: str = ""
    allow_duplicate: bool = False
    dry_run: bool = False


@dataclass(frozen=True)
class SavedDraft:
    page: DraftPage
    replaces: str
    text: str
    focus: FocusOutcome
    notes: tuple[str, ...]

    def to_record(self) -> dict[str, Any]:
        return {
            "ok": True,
            "status": "saved",
            "key": self.page.key,
            "replaces": self.replaces or None,
            **self.page.to_record(),
            "text_saved": self.text,
            "focus_restored": self.focus.value,
            "notes": list(self.notes),
        }
