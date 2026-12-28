from __future__ import annotations

import json
import os
from collections.abc import Sequence
from contextlib import suppress
from dataclasses import dataclass
from enum import StrEnum
from pathlib import Path

from office_mcp.features.outlook.compose.sensitivity import LabelPath, same_path, show_label
from office_mcp.shared.errors import ComposeError
from office_mcp.shared.recipients import is_email, normalize_email

DEFAULT_VARIABLE = "OFFICE_MCP_DEFAULT_SENSITIVITY"
CACHE_FILE_MODE = 0o600
CACHE_DIRECTORY_MODE = 0o700
MAX_SHOWN = 5


LABELS_UNREAD = (
    "the sensitivity labels could not be read from Outlook, so it is not known which label this "
    "mail needs and nothing was sent; try again in a moment. If this Outlook has no labels any "
    "more, delete sensitivity-labels.json next to the lock file and restart the server"
)


class LabelError(ComposeError):
    pass


class LabelNotOfferedError(LabelError):
    pass


class LabelSource(StrEnum):
    NONE = "none"
    EXPLICIT = "explicit"
    DEFAULT = "default"
    KEPT = "kept"


@dataclass(frozen=True)
class LabelChoice:
    path: LabelPath = ()
    source: LabelSource = LabelSource.NONE

    def to_record(self) -> dict[str, object]:
        if not self.path:
            return {}
        return {"sensitivity": list(self.path), "sensitivity_source": self.source.value}


@dataclass(frozen=True)
class LabelRequest:
    asked: LabelPath
    default: LabelPath
    recipients: tuple[str, ...]
    owner: str | None


def choose_label(request: LabelRequest, offered: Sequence[LabelPath]) -> LabelChoice:
    if request.asked:
        require_offered(request.asked, offered, "sensitivity")
        return LabelChoice(request.asked, LabelSource.EXPLICIT)
    if not offered:
        return LabelChoice()
    outside = outside_recipients(request.recipients, request.owner)
    if outside:
        raise LabelError(outside_refusal(outside, request.owner, offered))
    if not request.default:
        raise LabelError(
            "this Outlook uses sensitivity labels and no default is configured, so nothing was "
            f"sent. Pass sensitivity with one of: {list_labels(offered)}. The owner can set "
            f"{DEFAULT_VARIABLE} for mail inside the company"
        )
    require_offered(request.default, offered, DEFAULT_VARIABLE)
    return LabelChoice(request.default, LabelSource.DEFAULT)


def require_offered(path: LabelPath, offered: Sequence[LabelPath], origin: str) -> None:
    if any(same_path(path, known) for known in offered):
        return
    choices = list_labels(offered) if offered else "none"
    raise LabelNotOfferedError(
        f"{origin} names the label {show_label(path)!r}, which Outlook does not offer, so nothing "
        f"was sent. Labels Outlook offers: {choices}"
    )


def outside_recipients(recipients: Sequence[str], owner: str | None) -> tuple[str, ...]:
    home = domain_of(owner) if owner is not None else ""
    return tuple(address for address in recipients if not home or domain_of(address) != home)


def domain_of(address: str) -> str:
    return normalize_email(address).rpartition("@")[2] if is_email(address) else ""


def outside_refusal(outside: Sequence[str], owner: str | None, offered: Sequence[LabelPath]) -> str:
    shown = ", ".join(outside[:MAX_SHOWN])
    reason = (
        f"these recipients are outside the owner's company: {shown}"
        if owner is not None
        else "the owner's own address could not be read, so no recipient counts as internal"
    )
    return (
        f"{reason}. A default label is never used for them and nothing was sent. Ask the owner "
        f"which label fits, then pass sensitivity with one of: {list_labels(offered)}"
    )


def list_labels(offered: Sequence[LabelPath]) -> str:
    return ", ".join(json.dumps(list(path), ensure_ascii=False) for path in offered)


class LabelBook:
    def __init__(
        self, file: Path | None = None, offered: tuple[LabelPath, ...] | None = None
    ) -> None:
        self._file = file
        self._offered = offered

    def offered(self) -> tuple[LabelPath, ...] | None:
        if self._offered is None:
            self._offered = self._load()
        return self._offered

    def learn(self, offered: tuple[LabelPath, ...] | None) -> tuple[LabelPath, ...] | None:
        known = self.offered()
        if offered is None or offered == known:
            return offered
        if not offered and known:
            return None
        self._offered = offered
        if offered:
            self._save(offered)
        return offered

    def _load(self) -> tuple[LabelPath, ...] | None:
        if self._file is None:
            return None
        try:
            stored = json.loads(self._file.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return None
        return stored_paths(stored)

    def _save(self, offered: tuple[LabelPath, ...]) -> None:
        if self._file is None:
            return
        with suppress(OSError):
            self._file.parent.mkdir(mode=CACHE_DIRECTORY_MODE, parents=True, exist_ok=True)
            fresh = self._file.with_suffix(f".{os.getpid()}.tmp")
            fresh.write_text(json.dumps([list(path) for path in offered]), encoding="utf-8")
            fresh.chmod(CACHE_FILE_MODE)
            fresh.replace(self._file)


def stored_paths(stored: object) -> tuple[LabelPath, ...] | None:
    if not isinstance(stored, list) or not all(isinstance(path, list) for path in stored):
        return None
    paths = tuple(tuple(path) for path in stored)
    valid = all(path and all(isinstance(label, str) for label in path) for path in paths)
    return paths if paths and valid else None
