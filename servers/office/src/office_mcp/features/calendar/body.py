from __future__ import annotations

import re
from collections.abc import Iterator

from office_mcp.features.calendar.forms import FORM_FIELD_PREFIX, form_field
from office_mcp.shared.node import STATIC_TEXT, Node
from office_mcp.shared.text import normalize

EDITABLE_BODY = "event body"
AGENDA_PREFIX = "CollabSpaceCreator"
LOCATION_FIELD = "LOCATION"
SWITCH = "AXSwitch"
COLUMN = "AXColumn"
ROW = "AXRow"
CELL_SEPARATOR = " | "
INVISIBLE = str.maketrans({"\u00a0": " ", "\u200b": None, "\ufffc": None, "\ufeff": None})
BLANK_RUN = re.compile(r"\n{3,}")


def event_notes(page: Node) -> str:
    editable = page.find(
        lambda node: node.role == "AXTextArea" and normalize(node.label()) == EDITABLE_BODY
    )
    if editable is not None:
        return tidy(editable.value)
    return tidy("\n".join(line for block in body_blocks(page) for line in block_lines(block)))


def tidy(text: str) -> str:
    lines = (" ".join(line.split()) for line in text.translate(INVISIBLE).splitlines())
    return BLANK_RUN.sub("\n\n", "\n".join(lines)).strip()


def body_blocks(page: Node) -> list[Node]:
    location = form_field(page, LOCATION_FIELD)
    if location is None:
        return []
    column = page.find(lambda node: location in node.children)
    if column is None:
        return []
    after = column.children[column.children.index(location) + 1 :]
    return [node for node in after if is_body(node)]


def is_body(node: Node) -> bool:
    return (
        node.role == "AXGroup"
        and not node.dom_id.startswith((FORM_FIELD_PREFIX, AGENDA_PREFIX))
        and node.find(lambda child: child.subrole == SWITCH) is None
    )


def block_lines(node: Node) -> Iterator[str]:
    run: list[str] = []
    for child in node.children:
        if child.role == COLUMN:
            continue
        if child.role == STATIC_TEXT or child.role == "AXLink":
            run.append(child.value if child.role == STATIC_TEXT else link_text(child))
            continue
        if run:
            yield "".join(run)
            run = []
        if child.role == ROW:
            yield CELL_SEPARATOR.join(cell for cell in map(cell_text, child.children) if cell)
        else:
            yield from block_lines(child)
    if run:
        yield "".join(run)


def cell_text(cell: Node) -> str:
    return " ".join(" ".join(block_lines(cell)).translate(INVISIBLE).split())


def link_text(link: Node) -> str:
    return "".join(part.value for part in link.walk() if part.role == STATIC_TEXT) or link.label()
