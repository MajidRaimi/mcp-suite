from __future__ import annotations

import re
from dataclasses import dataclass

from office_mcp.features.outlook.settings.values import is_on, static_texts
from office_mcp.shared.node import Node

RULES_AREA = "Inbox Rules"
ADD_RULE = "Add rule"
EXPAND_RULE = "Expand rule"
SWITCH_TITLES = frozenset({"Disable rule", "Enable rule"})
MORE_ACTIONS = "More actions"
LIST_ITEM = re.compile(r"List item (?P<name>.+), (?P<position>\d+) of (?P<total>\d+)", re.DOTALL)
QUOTED = r"'[^']*'"
ACTION = (
    rf"(?:move the message to folder {QUOTED}|copy the message to folder {QUOTED}"
    rf"|mark the message as read|stop processing more rules on this message)"
)
SENTENCE = re.compile(
    rf"If the message (?P<conditions>.+?), {ACTION}(?:(?:, and |, | and ){ACTION})*\.?", re.DOTALL
)
DANGER = re.compile(r"forward|redirect|delete|junk|trash|discard", re.IGNORECASE)
REACHES_OR_DELETES = "it forwards, redirects, deletes or marks as junk"
NOT_UNDERSTOOD = "its sentence was not understood"


@dataclass(frozen=True)
class Rule:
    position: int
    name: str
    enabled: bool
    sentence: str
    block: Node

    @property
    def problem(self) -> str:
        return sentence_problem(self.sentence)

    def to_record(self) -> dict[str, object]:
        record: dict[str, object] = {
            "position": self.position,
            "name": self.name,
            "enabled": self.enabled,
            "sentence": self.sentence,
            "can_enable": not self.problem,
        }
        return {**record, "why_not": self.problem} if self.problem else record


def sentence_problem(sentence: str) -> str:
    if DANGER.search(sentence):
        return REACHES_OR_DELETES
    return "" if SENTENCE.fullmatch(sentence) else NOT_UNDERSTOOD


def rules_area(content: Node) -> Node | None:
    return content.find(lambda n: n.role == "AXWebArea" and n.description == RULES_AREA)


def web_button(area: Node, title: str) -> Node | None:
    return area.find(lambda node: node.role == "AXButton" and node.title == title)


def rule_switch(rule: Node) -> Node | None:
    return rule.find(
        lambda node: node.role == "AXCheckBox" and (node.title or node.description) in SWITCH_TITLES
    )


def read_rules(area: Node) -> tuple[Rule, ...] | None:
    found: list[Rule] = []
    totals: set[int] = set()
    for block in area.walk():
        heads = [(child, LIST_ITEM.fullmatch(child.title)) for child in block.children]
        for head, match in heads:
            switch = rule_switch(head)
            if match is None or switch is None:
                continue
            totals.add(int(match["total"]))
            found.append(
                Rule(
                    int(match["position"]),
                    " ".join(match["name"].split()),
                    is_on(switch),
                    sentence_of(block, head),
                    block,
                )
            )
    complete = [rule.position for rule in found] == list(range(1, len(found) + 1))
    return tuple(found) if found and complete and totals == {len(found)} else None


def sentence_of(block: Node, head: Node) -> str:
    texts = [
        text
        for child in block.children
        if child is not head and child.role == "AXGroup"
        for text in static_texts(child)
        if text
    ]
    return " ".join(" ".join(texts).split())
