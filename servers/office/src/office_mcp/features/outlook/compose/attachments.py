from __future__ import annotations

import stat
import unicodedata
from collections import Counter
from collections.abc import Sequence
from dataclasses import dataclass
from pathlib import Path
from typing import Protocol

from office_mcp.features.outlook.compose.gateway import ComposeSurface
from office_mcp.shared.errors import AttachmentError
from office_mcp.shared.waiting import Waiter

MAX_FILES = 10
MAX_FILE_BYTES = 20 * 1024 * 1024
MAX_TOTAL_BYTES = 25 * 1024 * 1024
MAX_NAME = 255
UPLOAD_SECONDS = 30.0
UPLOAD_SETTLE = 4
CARRIED_SECONDS = 10.0
UPLOAD_OFF = (
    "attachments are off on this server. Set OFFICE_MCP_UPLOAD_DIR first, to a folder directly "
    "inside Downloads that holds only files that may be sent"
)
PATH_MARKS = ("/", "\\", ":")


@dataclass(frozen=True)
class UploadFile:
    name: str
    path: Path
    size: int

    def to_record(self) -> dict[str, object]:
        return {"name": self.name, "size": self.size}


class AttachmentGateway(Protocol):
    def attach(self, surface: ComposeSurface, file: UploadFile) -> None: ...

    def attached(self, surface: ComposeSurface) -> tuple[str, ...]: ...

    def uploading(self, surface: ComposeSurface) -> bool: ...


class UploadFolder:
    def __init__(self, directory: Path | None) -> None:
        self._directory = directory

    def resolve(self, names: Sequence[str]) -> tuple[UploadFile, ...]:
        if not names:
            return ()
        directory = self._checked_directory()
        if len(names) > MAX_FILES:
            raise AttachmentError(f"attachments takes at most {MAX_FILES} files")
        repeated = [name for name, count in Counter(map(composed, names)).items() if count > 1]
        if repeated:
            raise AttachmentError(f"the file {repeated[0]!r} is named twice")
        files = tuple(self._file(directory, name) for name in names)
        if sum(file.size for file in files) > MAX_TOTAL_BYTES:
            raise AttachmentError("the files are larger than 25 MB together, so nothing was sent")
        return files

    def _checked_directory(self) -> Path:
        directory = self._directory
        if directory is None:
            raise AttachmentError(UPLOAD_OFF)
        if directory.is_symlink() or not directory.is_dir():
            raise AttachmentError(
                f"the upload folder {directory.name!r} does not exist as a real folder"
            )
        return directory

    def _file(self, directory: Path, name: str) -> UploadFile:
        require_plain_name(name)
        found = next(
            (entry for entry in directory.iterdir() if composed(entry.name) == composed(name)),
            None,
        )
        if found is None:
            raise AttachmentError(f"{name!r} is not in the upload folder {directory.name!r}")
        facts = found.lstat()
        if not stat.S_ISREG(facts.st_mode) or found.resolve().parent != directory.resolve():
            raise AttachmentError(f"{name!r} is a link or a folder, and only plain files are sent")
        if facts.st_size > MAX_FILE_BYTES:
            raise AttachmentError(f"{name!r} is larger than 20 MB")
        return UploadFile(name=found.name, path=found, size=facts.st_size)


def require_plain_name(name: str) -> None:
    plain = name.strip() == name and 0 < len(name) <= MAX_NAME and name.isprintable()
    if not plain or name.startswith(".") or any(mark in name for mark in PATH_MARKS):
        raise AttachmentError(
            f"{name[:80]!r} is not a plain file name; name a visible file in the upload folder, "
            "without any path"
        )


def composed(name: str) -> str:
    return unicodedata.normalize("NFC", name)


def same_names(first: Sequence[str], second: Sequence[str]) -> bool:
    return Counter(map(composed, first)) == Counter(map(composed, second))


def attach_files(
    gateway: AttachmentGateway,
    surface: ComposeSurface,
    files: Sequence[UploadFile],
    waiter: Waiter,
) -> tuple[str, ...]:
    expected = gateway.attached(surface)
    for file in files:
        gateway.attach(surface, file)
        expected = (*expected, file.name)
        wait_for_uploads(gateway, surface, expected, waiter)
    return expected


def wait_for_uploads(
    gateway: AttachmentGateway,
    surface: ComposeSurface,
    expected: Sequence[str],
    waiter: Waiter,
) -> None:
    rounds = 0

    def settled() -> bool:
        nonlocal rounds
        complete = same_names(gateway.attached(surface), expected)
        rounds = rounds + 1 if complete and not gateway.uploading(surface) else 0
        return rounds >= UPLOAD_SETTLE

    if waiter.until(settled, UPLOAD_SECONDS) is None:
        raise AttachmentError(
            f"Outlook did not show {expected[-1]!r} as a finished attachment in time"
        )


def carried_files(
    gateway: AttachmentGateway, surface: ComposeSurface, least: int, waiter: Waiter
) -> tuple[str, ...]:
    seen = [gateway.attached(surface)]

    def steady() -> bool:
        seen.append(gateway.attached(surface))
        return (
            len(seen[-1]) >= least
            and len(seen) >= UPLOAD_SETTLE
            and len(set(seen[-UPLOAD_SETTLE:])) == 1
            and not gateway.uploading(surface)
        )

    waiter.sleep(waiter.poll)
    waiter.until(steady, CARRIED_SECONDS)
    return seen[-1]


def require_attachments(shown: Sequence[str], expected: Sequence[str]) -> None:
    if not same_names(shown, expected):
        raise AttachmentError(
            f"the mail shows the attachments {list(shown)} but {list(expected)} were expected, "
            "so nothing was sent"
        )
