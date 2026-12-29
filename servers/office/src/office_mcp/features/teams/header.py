from __future__ import annotations

import re
from enum import StrEnum

from office_mcp.shared.node import Node
from office_mcp.shared.text import normalize

HEADER_PREFIX = "chat-header-"
PERSON_PREFIX = "chat-topic-person-"
PARTICIPANTS_LABEL = "Chat participants"
LIST_ROLE = "AXList"
OVERFLOW = re.compile(r"^\+\s*(?P<count>\d+)")
CHANNEL_MARKS = ("@thread.tacv2", "@thread.skype")
MEETING_PREFIX = "19:meeting_"
GROUP_MARK = "@thread.v2"
NOTES_PREFIX = "48:"


class ThreadKind(StrEnum):
    CHAT = "chat"
    GROUP = "group"
    MEETING = "meeting"
    CHANNEL = "channel"
    NOTES = "notes"


def chat_header(root: Node) -> Node | None:
    return root.find(lambda node: node.dom_id.startswith(HEADER_PREFIX))


def open_thread_id(root: Node) -> str | None:
    header = chat_header(root)
    if header is None:
        return None
    thread_id = header.dom_id.removeprefix(HEADER_PREFIX).strip()
    return thread_id or None


def header_name(root: Node) -> str:
    header = chat_header(root)
    if header is None:
        return ""
    named = header.find(lambda node: node is not header and bool(node.label()))
    if named is None or named.label() == PARTICIPANTS_LABEL:
        return ""
    return normalize(named.label())


def header_names(root: Node, name: str) -> bool:
    wanted = normalize(name)
    return bool(wanted) and header_name(root) == wanted


def header_names_another(root: Node, thread_id: str, name: str) -> bool:
    wanted, shown = normalize(name), header_name(root)
    if thread_kind(thread_id) is not ThreadKind.CHAT or not wanted or not shown:
        return False
    return wanted not in shown and shown not in wanted


def participant_count(root: Node) -> int | None:
    roster = root.find(
        lambda node: node.role == LIST_ROLE and PARTICIPANTS_LABEL in (node.title, node.description)
    )
    if roster is not None:
        return roster_count(roster)
    if thread_kind(open_thread_id(root) or "") is not ThreadKind.CHAT:
        return None
    people = {node.dom_id for node in root.walk() if node.dom_id.startswith(PERSON_PREFIX)}
    return len(people) or None


def roster_count(roster: Node) -> int:
    count = 0
    for child in roster.children:
        overflow = OVERFLOW.match(child.label())
        count += int(overflow["count"]) if overflow else 1
    return count


def thread_kind(thread_id: str) -> ThreadKind:
    lowered = thread_id.strip().casefold()
    if lowered.startswith(NOTES_PREFIX):
        return ThreadKind.NOTES
    if any(mark in lowered for mark in CHANNEL_MARKS):
        return ThreadKind.CHANNEL
    if lowered.startswith(MEETING_PREFIX):
        return ThreadKind.MEETING
    if GROUP_MARK in lowered:
        return ThreadKind.GROUP
    return ThreadKind.CHAT
