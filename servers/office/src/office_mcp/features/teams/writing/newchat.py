from __future__ import annotations

import re
from dataclasses import dataclass

from office_mcp.features.teams.chats.sections import GUID, owner_id
from office_mcp.features.teams.header import open_thread_id
from office_mcp.shared.node import STATIC_TEXT, Node
from office_mcp.shared.recipients import normalize_email

PICKER_ID = "people-picker-input"
OPTION_PREFIX = "fluent-option"
CHIP_PREFIX = "recipient-line-entry-"
PERSON_CHIP = re.compile(rf"{CHIP_PREFIX}8:orgid:(?P<person>{GUID})")
RAIL_ACTIONS = "Rail actions"
NEW_MESSAGE = "New message"
TOOLBAR_ROLE = "AXToolbar"
BUTTON_ROLE = "AXButton"
EMPTY_GROUP = "AXEmptyGroup"
CARD_ID = "LivePersonaCardRootElement"
CARD_DIALOG = "AXApplicationDialog"
EMAIL_LABEL = "Email: "
ONE_TO_ONE = "19:{first}_{second}@unq.gbl.spaces"
NOTES_THREAD = "48:notes"


@dataclass(frozen=True)
class Recipient:
    address: str
    name: str
    person_id: str
    thread_id: str


def new_message_button(root: Node) -> Node | None:
    toolbar = root.find(lambda node: node.role == TOOLBAR_ROLE and node.label() == RAIL_ACTIONS)
    if toolbar is None:
        return None
    return toolbar.find(lambda node: node.role == BUTTON_ROLE and node.label() == NEW_MESSAGE)


def picker(root: Node) -> Node | None:
    return root.find(lambda node: node.dom_id == PICKER_ID)


def options(root: Node) -> list[Node]:
    return [node for node in root.walk() if node.dom_id.startswith(OPTION_PREFIX)]


def chips(root: Node) -> list[Node]:
    return [node for node in root.walk() if node.dom_id.startswith(CHIP_PREFIX)]


def chip_person(chip: Node) -> str | None:
    match = PERSON_CHIP.fullmatch(chip.dom_id)
    return match["person"] if match is not None else None


def chip_name(chip: Node) -> str:
    return " ".join((chip.value or chip.text()).split())


def card_openers(chip: Node) -> list[Node]:
    return [node for node in chip.walk() if node.subrole == EMPTY_GROUP]


def person_card(root: Node) -> Node | None:
    shell = root.find(lambda node: node.dom_id == CARD_ID)
    return shell.find(lambda node: node.subrole == CARD_DIALOG) if shell is not None else None


def card_addresses(root: Node) -> frozenset[str]:
    card = person_card(root)
    if card is None:
        return frozenset()
    labels = (node.label() for node in card.walk() if node.role in (BUTTON_ROLE, STATIC_TEXT))
    return frozenset(
        normalize_email(label.removeprefix(EMAIL_LABEL))
        for label in labels
        if label.startswith(EMAIL_LABEL)
    )


def one_to_one_thread(owner: str, person: str) -> str:
    if owner == person:
        return NOTES_THREAD
    first, second = sorted((owner, person))
    return ONE_TO_ONE.format(first=first, second=second)


def draft_thread_id(root: Node) -> str | None:
    if open_thread_id(root) is not None or picker(root) is None:
        return None
    picked = chips(root)
    person = chip_person(picked[0]) if len(picked) == 1 else None
    owner = owner_id(root)
    if person is None or owner is None or person == owner:
        return None
    return one_to_one_thread(owner, person)
