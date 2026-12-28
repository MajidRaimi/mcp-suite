from __future__ import annotations

import re
from collections.abc import Iterator
from dataclasses import dataclass

from office_mcp.features.teams.chats.parse import ROW_ROLE, TITLE_PREFIX, own_nodes
from office_mcp.shared.node import Node

GUID = r"[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}"
SECTION_ID = re.compile(rf"{GUID}(?:~{GUID}~\w+)?")
RECENT_ID = re.compile(rf"{GUID}~(?P<owner>{GUID})~RecentChats")
MORE_ID = "load-next-page-button"
MORE_LABEL = "See more"


@dataclass(frozen=True)
class SectionRow:
    id: str
    name: str
    node: Node


def rows_of(root: Node) -> Iterator[Node]:
    return (node for node in root.walk() if node.role == ROW_ROLE)


def section_rows(root: Node) -> list[SectionRow]:
    found: list[SectionRow] = []
    for row in rows_of(root):
        ids = [node.dom_id for node in own_nodes(row) if node.dom_id]
        marker = next((dom_id for dom_id in ids if SECTION_ID.fullmatch(dom_id)), None)
        if marker is not None and not any(dom_id.startswith(TITLE_PREFIX) for dom_id in ids):
            found.append(SectionRow(id=marker, name=row.label(), node=row))
    return found


def more_row(root: Node) -> Node | None:
    return next((row for row in rows_of(root) if is_more_row(row)), None)


def is_more_row(row: Node) -> bool:
    ids = [node.dom_id for node in own_nodes(row) if node.dom_id]
    return any(MORE_ID in dom_id for dom_id in ids) or (
        not ids and row.label().startswith(MORE_LABEL)
    )


def owner_id(root: Node) -> str | None:
    matches = (RECENT_ID.fullmatch(section.id) for section in section_rows(root))
    return next((match["owner"] for match in matches if match is not None), None)
