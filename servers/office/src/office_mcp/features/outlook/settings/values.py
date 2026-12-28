from __future__ import annotations

import re
from collections.abc import Iterator

from office_mcp.features.outlook.settings.pages import Control, Kind
from office_mcp.shared.node import STATIC_TEXT, Node

SELECTED_MARK = ", selected"
SWITCH_ROLE = "AXCheckBox"
POPUP_ROLE = "AXPopUpButton"
NUMBER = re.compile(r"\d+")

Value = bool | int | str | list[str]


def is_on(node: Node) -> bool:
    return node.value.strip() == "1"


def controls_named(content: Node, role: str, label: str) -> list[Node]:
    return [
        node
        for node in content.walk()
        if node.role == role and label in (node.description, node.title)
    ]


def find_control(content: Node, control: Control) -> Node | None:
    if control.kind is Kind.NAMED_CHOICE:
        return content.find(
            lambda node: node.role == POPUP_ROLE and node.value.startswith(control.label)
        )
    role = SWITCH_ROLE if control.kind is Kind.SWITCH else POPUP_ROLE
    found = controls_named(content, role, control.label)
    return found[control.turn] if len(found) > control.turn else None


def read_control(content: Node, control: Control) -> Value | None:
    match control.kind:
        case Kind.PICKED:
            return read_picked(content, control)
        case Kind.STEPPER:
            return read_stepper(content, control.label)
        case _:
            node = find_control(content, control)
            if node is None:
                return None
            if control.kind is Kind.SWITCH:
                return is_on(node)
            shown = node.value.strip()
            if control.kind is Kind.NAMED_CHOICE:
                shown = shown.removeprefix(control.label).lstrip(" ,:")
            return shown or None


def read_picked(content: Node, control: Control) -> str | list[str] | None:
    shown = [node.description for node in content.walk() if node.role == "AXButton"]
    offered = [
        option
        for option in control.options
        if option in shown or f"{option}{SELECTED_MARK}" in shown
    ]
    if len(offered) != len(control.options):
        return None
    picked = [option for option in offered if f"{option}{SELECTED_MARK}" in shown]
    if control.many:
        return picked
    return picked[0] if len(picked) == 1 else None


def read_stepper(content: Node, label: str) -> int | None:
    texts = list(static_texts(content))
    if label not in texts:
        return None
    after = texts[texts.index(label) + 1 :][:1]
    return int(after[0]) if after and NUMBER.fullmatch(after[0]) else None


def static_texts(node: Node) -> Iterator[str]:
    return (item.value.strip() for item in node.walk() if item.role == STATIC_TEXT)
