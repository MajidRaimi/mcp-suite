from __future__ import annotations

from collections.abc import Callable, Mapping
from dataclasses import replace
from typing import Literal

from office_mcp.features.outlook.models import Summary
from office_mcp.features.outlook.service import ListRequest
from office_mcp.features.outlook.sorting import ListFilter
from office_mcp.shared.errors import TargetError

FilterName = Literal[
    "flagged", "completed", "has_files", "pinned", "meeting", "to_me", "mentions_me"
]
COMPLETED = "completed"
ONE_AT_A_TIME = "Outlook applies one filter at a time; pass category, or to_me or mentions_me"
ROW_FILTERS: Mapping[str, Callable[[Summary], bool]] = {
    "flagged": lambda summary: summary.flagged,
    "completed": lambda summary: COMPLETED in summary.flags,
    "has_files": lambda summary: summary.has_attachments,
    "pinned": lambda summary: summary.pinned,
    "meeting": lambda summary: bool(summary.meeting),
}
MENU_FILTERS: Mapping[str, str] = {"to_me": "To Me", "mentions_me": "Mentions Me"}


def with_filter(request: ListRequest, name: FilterName | None, category: str | None) -> ListRequest:
    item = MENU_FILTERS.get(name or "", "")
    wanted = (category or "").strip()
    if item and wanted:
        raise TargetError(ONE_AT_A_TIME)
    only = ListFilter(item, wanted) if item or wanted else None
    return replace(request, keep=ROW_FILTERS.get(name or ""), only=only)
