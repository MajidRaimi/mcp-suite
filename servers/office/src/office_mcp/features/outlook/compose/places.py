from __future__ import annotations

from office_mcp.features.outlook.models import Row
from office_mcp.features.outlook.rows import FolderLocator, RowFinder
from office_mcp.shared.errors import TargetNotFoundError

SENT_FOLDERS = ("Sent Items", "Sent")
DRAFT_FOLDERS = ("Drafts",)
DRAFT_SCAN_ROWS = 50


def leave_drafts(rows: RowFinder) -> None:
    for name in SENT_FOLDERS:
        try:
            rows.rows(FolderLocator(name))
        except TargetNotFoundError:
            continue
        return


def required_drafts(rows: RowFinder) -> list[Row]:
    return rows.rows(FolderLocator(DRAFT_FOLDERS[0]), lambda found: len(found) >= DRAFT_SCAN_ROWS)


def all_drafts(rows: RowFinder) -> list[Row]:
    try:
        return required_drafts(rows)
    except TargetNotFoundError:
        return []
