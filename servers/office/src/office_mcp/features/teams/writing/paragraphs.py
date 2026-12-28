from __future__ import annotations

from office_mcp.shared.node import STATIC_TEXT, Node

PARAGRAPH = "AXGroup"


def with_blank_lines(box: Node, value: str) -> str:
    paragraphs = [child for child in box.children if child.role == PARAGRAPH]
    if len(paragraphs) != len(box.children) or not paragraphs:
        return value
    waiting = [line for line in value.split("\n") if squeezed(line)]
    lines: list[str] = []
    for paragraph in paragraphs:
        wanted = squeezed("".join(texts(paragraph)))
        if not wanted:
            lines.append("")
            continue
        taken = ""
        while waiting and len(taken) < len(wanted):
            taken += squeezed(waiting[0])
            lines.append(waiting.pop(0))
        if taken != wanted:
            return value
    return value if waiting else "\n".join(lines)


def texts(node: Node) -> list[str]:
    if node.role == STATIC_TEXT:
        return [node.value]
    return [text for child in node.children for text in texts(child)]


def squeezed(text: str) -> str:
    return "".join(text.split())
