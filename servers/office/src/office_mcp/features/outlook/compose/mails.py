from __future__ import annotations

from dataclasses import dataclass

from office_mcp.features.outlook.compose.options import NO_OPTIONS, MailOptions


@dataclass(frozen=True)
class NewMail:
    to: tuple[str, ...]
    subject: str
    body: str
    cc: tuple[str, ...] = ()
    bcc: tuple[str, ...] = ()
    allow_language_mismatch: bool = False
    allow_duplicate: bool = False
    dry_run: bool = False
    sensitivity: tuple[str, ...] = ()
    options: MailOptions = NO_OPTIONS


@dataclass(frozen=True)
class ReplyMail:
    key: str
    body: str
    reply_all: bool = False
    cc: tuple[str, ...] = ()
    bcc: tuple[str, ...] = ()
    folder: str | None = None
    allow_language_mismatch: bool = False
    allow_duplicate: bool = False
    dry_run: bool = False
    sensitivity: tuple[str, ...] = ()
    options: MailOptions = NO_OPTIONS


@dataclass(frozen=True)
class ForwardMail:
    key: str
    to: tuple[str, ...]
    body: str = ""
    cc: tuple[str, ...] = ()
    bcc: tuple[str, ...] = ()
    folder: str | None = None
    allow_duplicate: bool = False
    dry_run: bool = False
    sensitivity: tuple[str, ...] = ()
    options: MailOptions = NO_OPTIONS
    as_attachment: bool = False
