from __future__ import annotations

from typing import TYPE_CHECKING

from office_mcp.features.outlook.listing import folder_pairs
from office_mcp.features.outlook.window import MailTitle, parse_title

if TYPE_CHECKING:
    from office_mcp.features.outlook.gateway import OutlookGateway


def mail_title(gateway: OutlookGateway) -> MailTitle:
    return parse_title(gateway.window_title(), lambda: folder_names(gateway))


def folder_names(gateway: OutlookGateway) -> tuple[str, ...]:
    pairs = folder_pairs(gateway.folder_rows())
    selected = tuple(folder.name for node, folder in pairs if node.selected)
    return selected or tuple(folder.name for _, folder in pairs)


def selected_folder_path(gateway: OutlookGateway) -> str:
    return next(
        (folder.path for node, folder in folder_pairs(gateway.folder_rows()) if node.selected),
        "",
    )
