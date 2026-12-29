from __future__ import annotations

import re
from collections.abc import Iterator
from dataclasses import replace
from datetime import date

from office_mcp.features.teams.search.models import Match, ResultType, SearchResult
from office_mcp.shared.clock import list_label_date
from office_mcp.shared.node import STATIC_TEXT, Node
from office_mcp.shared.text import normalize

INPUT_ID = "ms-searchux-input"
POPUP_PREFIX = "ms-searchux-popup-"
MESSAGE = re.compile(
    r"^Message from (?P<sender>.+?) at (?P<where>.+?): (?P<snippet>.*)$", re.DOTALL
)
MESSAGE_PREFIX = "Message from "
GROUP_CHAT_PREFIX = "Group chat "
PERSON_PREFIX = "Person "
SUGGESTION_PREFIX = "Suggestion "
ANSWER_FOOTER = "Press Enter"
FILE = re.compile(r"^[A-Za-z0-9 ]{1,30} result (?P<name>.+)$", re.DOTALL)
FIELD_SEPARATOR = ", "
TELLING_LENGTH = 4
ADDRESS_MARKS = re.compile(r"[._+\-]+")
NOTHING: frozenset[str] = frozenset()
FOUND_BY_OTHER_FIELDS = frozenset({ResultType.PERSON, ResultType.GROUP_CHAT})
HIGHLIGHT = re.compile(r"</?b>")
TYPED_PREFIXES = (MESSAGE_PREFIX, GROUP_CHAT_PREFIX, PERSON_PREFIX, SUGGESTION_PREFIX)


def search_input(root: Node) -> Node | None:
    return root.find(lambda node: node.dom_id == INPUT_ID)


def search_popup(root: Node) -> Node | None:
    return root.find(lambda node: node.dom_id.startswith(POPUP_PREFIX))


def answers_typed_text(root: Node) -> bool:
    popup = search_popup(root)
    return popup is not None and popup.find(is_answer_footer) is not None


def is_answer_footer(node: Node) -> bool:
    return node.role == STATIC_TEXT and own_text(node).startswith(ANSWER_FOOTER)


def shown_items(root: Node) -> list[Node]:
    popup = search_popup(root)
    return list(result_items(popup)) if popup is not None else []


def shown_labels(root: Node) -> frozenset[str]:
    return frozenset(own_text(item) for item in shown_items(root))


def fits(root: Node, query: str) -> bool:
    words = telling_words(query)
    matches = [match_of(item, words) for item in shown_items(root)]
    return bool(matches) and Match.NONE not in matches


def parse_results(
    root: Node, today: date, query: str, earlier: frozenset[str] = NOTHING
) -> list[SearchResult]:
    words = telling_words(query)
    found = (
        replace(build_result(item, today), match=match)
        for item in shown_items(root)
        if (match := match_of(item, words)) is not Match.NONE or own_text(item) not in earlier
    )
    return list(dict.fromkeys(result for result in found if belongs(result)))


def belongs(result: SearchResult) -> bool:
    if result.type is ResultType.SUGGESTION:
        return result.match is Match.ALL
    return result.match is not Match.NONE or result.type in FOUND_BY_OTHER_FIELDS


def telling_words(query: str) -> list[str]:
    words = [part for word in normalize(query).split() for part in searchable_parts(word)]
    return [word for word in words if len(word) >= TELLING_LENGTH] or words


def searchable_parts(word: str) -> list[str]:
    local, at, _domain = word.partition("@")
    return [part for part in ADDRESS_MARKS.split(local) if part] if local and at else [word]


def match_of(item: Node, words: list[str]) -> Match:
    text = normalize(f"{own_text(item)} {joined_text(item)}")
    found = sum(word in text for word in words)
    if found == len(words):
        return Match.ALL
    return Match.SOME if found else Match.NONE


def result_items(node: Node) -> Iterator[Node]:
    if is_result(node):
        yield node
        return
    for child in node.children:
        yield from result_items(child)


def is_result(node: Node) -> bool:
    if node.role != STATIC_TEXT:
        return False
    label = own_text(node)
    return label.startswith(TYPED_PREFIXES) or FILE.match(label) is not None


def own_text(node: Node) -> str:
    return " ".join(HIGHLIGHT.sub("", node.value or node.title or node.description).split())


def build_result(item: Node, today: date) -> SearchResult:
    label = own_text(item)
    if label.startswith(MESSAGE_PREFIX):
        return message_result(item, label, today)
    if label.startswith(GROUP_CHAT_PREFIX):
        name, _, members = label.removeprefix(GROUP_CHAT_PREFIX).partition(FIELD_SEPARATOR)
        return SearchResult(
            type=ResultType.GROUP_CHAT, text=name.strip(), chat=name.strip(), members=members
        )
    if label.startswith(PERSON_PREFIX):
        return SearchResult(type=ResultType.PERSON, text=label.removeprefix(PERSON_PREFIX))
    if label.startswith(SUGGESTION_PREFIX):
        return SearchResult(type=ResultType.SUGGESTION, text=label.removeprefix(SUGGESTION_PREFIX))
    found = FILE.match(label)
    return SearchResult(type=ResultType.FILE, text=found["name"].strip() if found else label)


def message_result(item: Node, label: str, today: date) -> SearchResult:
    parts = [part for part in (joined_text(child) for child in item.children) if part]
    dated = [part for part in parts if list_label_date(part, today) is not None]
    others = [part for part in parts if part not in dated]
    return SearchResult(
        type=ResultType.MESSAGE,
        text=others[0] if others else labelled_message(label),
        chat=others[1] if len(others) > 1 else "",
        time=dated[-1] if dated else "",
    )


def labelled_message(label: str) -> str:
    match = MESSAGE.match(label)
    if match is None:
        return label.removeprefix(MESSAGE_PREFIX)
    return f"{match['sender']}: {match['snippet'].strip()}"


def joined_text(node: Node) -> str:
    return " ".join("".join(leaf_values(node)).split())


def leaf_values(node: Node) -> Iterator[str]:
    if not node.children:
        yield node.value if node.role == STATIC_TEXT else ""
        return
    for child in node.children:
        yield from leaf_values(child)
