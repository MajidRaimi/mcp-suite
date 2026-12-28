from __future__ import annotations

import re
from collections.abc import Callable, Sequence
from typing import Protocol

from office_mcp.features.outlook.listing import clean
from office_mcp.features.outlook.models import MessageDetails, Reaction
from office_mcp.shared.ax import AxApp
from office_mcp.shared.menus import MenuBar, MenuEntry
from office_mcp.shared.node import Node
from office_mcp.shared.tree import find

MESSAGE_MENU = "Message"
CATEGORIZE = "Categorize"
RETENTION = "Retention"
ARCHIVE_HEADING = "Archive Policy"
LABEL_HEADING = "Retention Labels"
PIN = "Pin"
UNPIN = "Unpin"
REACT_BUTTON = "ReactionsControl"
NOTICE_AREA = "InfoBarContainer"
NOTICE_DEPTH = 30
NOTICE_ROLES = frozenset({"AXStaticText", "AXUnknown"})
HEAVY_ROLES = frozenset({"AXTable", "AXOutline", "AXWebArea"})
OUTSIDE = re.compile(r"\bfrom outside your organi[sz]ation\b", re.IGNORECASE)
REACTIONS = re.compile(r"^(?P<count>\d+) (?P<name>.+?) reactions?$", re.IGNORECASE)
SKIN_TONE = re.compile(r"\s+(?:No|Light|Medium-Light|Medium|Medium-Dark|Dark) Skin Tone$")


class FactSource(Protocol):
    def notices(self) -> tuple[str, ...]: ...

    def message_menu(self) -> Sequence[MenuEntry]: ...


class AxFactSource:
    def __init__(self, app: AxApp, window: Callable[[], object], menus: MenuBar) -> None:
        self._app = app
        self._window = window
        self._menus = menus

    def notices(self) -> tuple[str, ...]:
        area = find(
            self._app,
            self._window(),
            lambda element: self._app.text(element, "AXIdentifier") == NOTICE_AREA,
            NOTICE_DEPTH,
            prune=lambda element: self._app.text(element, "AXRole") in HEAVY_ROLES,
        )
        return notice_texts(self._app.snapshot(area)) if area is not None else ()

    def message_menu(self) -> Sequence[MenuEntry]:
        return self._menus.entries(MESSAGE_MENU)


def notice_texts(area: Node) -> tuple[str, ...]:
    texts = (clean(node.value) for node in area.walk() if node.role in NOTICE_ROLES)
    return tuple(dict.fromkeys(text.replace("\\\\", "\\") for text in texts if text))


def sender_is_outside(pane: Node) -> bool:
    return any(
        OUTSIDE.search(text) is not None
        for node in pane.walk()
        for text in (node.description, node.help)
        if text and node.role != "AXWebArea"
    )


def shown_reactions(pane: Node) -> tuple[Reaction, ...]:
    labels = (clean(node.label()) for node in pane.walk() if node.role == "AXButton")
    matches = (REACTIONS.match(label) for label in labels)
    return tuple(
        Reaction(reaction_name(match["name"]), int(match["count"])) for match in matches if match
    )


def reaction_name(label: str) -> str:
    return SKIN_TONE.sub("", clean(label)).casefold()


def react_button(pane: Node) -> Node | None:
    return pane.find(lambda node: node.role == "AXButton" and node.dom_id == REACT_BUTTON)


def details_from(entries: Sequence[MenuEntry], pane: Node, pinned: bool) -> MessageDetails:
    button = react_button(pane)
    return MessageDetails(
        categories=checked_categories(entries),
        archive_policy=checked_below(entries, ARCHIVE_HEADING),
        retention_label=checked_below(entries, LABEL_HEADING),
        pinned=True if pinned else pin_state([entry.path[-1] for entry in entries]),
        can_react=None if button is None else button.enabled is not False,
    )


def checked_categories(entries: Sequence[MenuEntry]) -> tuple[str, ...] | None:
    top = next((entry for entry in entries if entry.path == (MESSAGE_MENU, CATEGORIZE)), None)
    if top is None or not top.enabled:
        return None
    return tuple(
        entry.path[-1]
        for entry in entries
        if entry.path[:-1] == (MESSAGE_MENU, CATEGORIZE) and entry.checked
    )


def checked_below(entries: Sequence[MenuEntry], heading: str) -> str | None:
    headings = (ARCHIVE_HEADING, LABEL_HEADING)
    section = ""
    for entry in entries:
        if entry.path[:-1] != (MESSAGE_MENU, RETENTION):
            continue
        if entry.path[-1] in headings:
            section = entry.path[-1]
        elif section == heading and entry.checked:
            return entry.path[-1]
    return None


def pin_state(titles: Sequence[str]) -> bool | None:
    if UNPIN in titles:
        return True
    return False if PIN in titles else None
