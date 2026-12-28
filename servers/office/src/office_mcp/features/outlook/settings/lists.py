from __future__ import annotations

import re
from dataclasses import dataclass

from office_mcp.features.outlook.settings.values import is_on, static_texts
from office_mcp.shared.node import Node

EXAMPLE_PREFIX = "Example:"
NAME_CELL = "Category Name Cell"
COLOUR_CELL = "Category Color Cell"
BLOCKED = "Blocked Senders"
SAFE = "Safe Senders"
FOLDER_FIELDS = {"Name": "name", "Emails": "mails", "Size": "size"}
STORAGE_USED = re.compile(r"Storage used: (?P<used>[^,]+), Available: (?P<available>.+)")


@dataclass(frozen=True)
class Category:
    name: str
    colour: str

    def to_record(self) -> dict[str, object]:
        return {"name": self.name, "colour": self.colour}


def rows(node: Node) -> list[Node]:
    return [item for item in node.walk() if item.role == "AXRow"]


def categories(content: Node) -> tuple[Category, ...] | None:
    table = content.find(lambda n: n.role == "AXTable" and n.description == "Categories")
    if table is None:
        return None
    found: list[Category] = []
    for row in rows(table):
        name = row.find(lambda n: n.dom_id == NAME_CELL)
        colour = row.find(lambda n: n.dom_id == COLOUR_CELL)
        if name is not None:
            found.append(Category(name.value.strip(), colour.title if colour else ""))
    return tuple(found)


def outline(content: Node) -> Node | None:
    return content.find(lambda node: node.role == "AXOutline")


def outline_names(content: Node) -> tuple[str, ...] | None:
    shown = outline(content)
    if shown is None:
        return None
    return tuple(text for row in rows(shown) if (text := row.text()))


def segment(content: Node, name: str) -> Node | None:
    return content.find(lambda node: node.role == "AXRadioButton" and node.description == name)


def senders(content: Node, name: str) -> tuple[str, ...] | None:
    chosen = segment(content, name)
    shown = outline_names(content)
    if chosen is None or not is_on(chosen) or not shown:
        return None
    return tuple(text for text in shown if not text.startswith(EXAMPLE_PREFIX))


def storage(content: Node) -> dict[str, object] | None:
    for text in static_texts(content):
        match = STORAGE_USED.fullmatch(text)
        if match is not None:
            return {"used": match["used"], "available": match["available"]}
    return None


def storage_folders(content: Node) -> tuple[dict[str, object], ...]:
    shown = outline(content)
    found: list[dict[str, object]] = []
    for row in rows(shown) if shown is not None else ():
        fields: dict[str, object] = {}
        for text in static_texts(row):
            label, _, value = text.partition(": ")
            if label in FOLDER_FIELDS and value:
                fields[FOLDER_FIELDS[label]] = value
        if "name" in fields:
            found.append(fields)
    return tuple(found)
