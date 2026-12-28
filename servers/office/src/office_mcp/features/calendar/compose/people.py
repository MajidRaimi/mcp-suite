from __future__ import annotations

import re
from collections import Counter
from collections.abc import Sequence

from office_mcp.features.calendar.compose.gateway import FormGateway
from office_mcp.features.calendar.compose.models import Attendee
from office_mcp.features.calendar.compose.page import (
    POPUP,
    Section,
    attendee_field,
    form_dialog,
    menu_item,
    pills,
    required,
    suggestion,
)
from office_mcp.features.calendar.compose.page import section as section_of
from office_mcp.shared.errors import (
    ActionNotVerifiedError,
    ElementNotFoundError,
    TargetNotFoundError,
    TextEntryError,
    UiTimeoutError,
)
from office_mcp.shared.events import Key, Shortcut
from office_mcp.shared.node import Node
from office_mcp.shared.recipients import is_email, normalize_email
from office_mcp.shared.text import normalize
from office_mcp.shared.waiting import Waiter

RETURN = Shortcut(Key.RETURN)
SUGGESTION_WAIT = 10.0
COMMIT_WAIT = 6.0
MENU_WAIT = 4.0
RESPONSE_OPTIONS = "response options"
ADD_OPTIONAL = "add optional attendees"
REMOVE = "remove"
FILLER = "\u200b\ufeff\u2060 \n\t"
FIELD_NAMES = {Section.REQUIRED: "attendees", Section.OPTIONAL: "optional attendees"}
COPIED_PERSON = re.compile(
    r"(?:\"(?P<quoted>[^\"]*)\"|(?P<bare>[^\"<>;]*?))\s*<(?P<address>[^<>\s]+@[^<>\s]+)>"
)


def parse_copied(text: str) -> tuple[Attendee, ...]:
    found: list[Attendee] = []
    for match in COPIED_PERSON.finditer(text):
        address = normalize_email(match["address"])
        if is_email(address):
            name = match["quoted"] if match["quoted"] is not None else match["bare"]
            found.append(Attendee(name.strip(" ,;"), address))
    return tuple(found)


def difference(shown: Sequence[str], wanted: Sequence[str]) -> str:
    left = Counter(normalize_email(address) for address in shown)
    right = Counter(normalize_email(address) for address in wanted)
    if left == right:
        return ""
    extra = ", ".join(sorted((left - right).elements())) or "none"
    missing = ", ".join(sorted((right - left).elements())) or "none"
    return f"unexpected {extra}, missing {missing}"


class PeopleEditor:
    def __init__(self, gateway: FormGateway, waiter: Waiter) -> None:
        self._gateway = gateway
        self._waiter = waiter

    def add(self, name: Section, addresses: Sequence[str]) -> None:
        if not addresses:
            return
        if name is Section.OPTIONAL:
            self._show_optional()
        for address in addresses:
            self._add_one(name, address)

    def remove(self, addresses: Sequence[str]) -> None:
        for address in addresses:
            self._remove_one(normalize_email(address))

    def read(self, name: Section) -> tuple[Attendee, ...]:
        form = self._form()
        shown = pills(form, name)
        if not shown:
            self._require_empty(form, name)
            return ()
        field = required(attendee_field(form, name), f"{FIELD_NAMES[name]} box")
        people = parse_copied(self._gateway.copy_all(field))
        names = [" ".join(pill.label().split()) for pill in shown]
        if len(people) != len(names):
            raise ActionNotVerifiedError(
                f"the event form shows {len(names)} {FIELD_NAMES[name]} but the address of "
                f"{len(people)} could be read; nothing was sent"
            )
        return tuple(
            Attendee(person.name or shown_name, person.address)
            for person, shown_name in zip(people, names, strict=True)
        )

    def _form(self) -> Node:
        return required(form_dialog(self._gateway.page()), "open form")

    def _require_empty(self, form: Node, name: Section) -> None:
        field = attendee_field(form, name)
        if field is None:
            if name is Section.REQUIRED:
                raise ElementNotFoundError("the Teams event form has no attendees box")
            return
        leftover = field.value.strip(FILLER)
        if leftover and normalize(leftover) != normalize(field.label()):
            raise ActionNotVerifiedError(
                f"the {FIELD_NAMES[name]} box holds text that is not a person: {leftover[:80]!r}"
            )

    def _show_optional(self) -> None:
        form = self._form()
        if section_of(form, Section.OPTIONAL) is not None:
            return
        options = form.find(
            lambda node: node.role == POPUP and normalize(node.label()) == RESPONSE_OPTIONS
        )
        self._gateway.press(required(options, "Response options button"))
        item = self._waiter.require(
            lambda: menu_item(self._gateway.page(), ADD_OPTIONAL),
            lambda: ElementNotFoundError("Teams offers no Add optional attendees option"),
            MENU_WAIT,
        )
        self._gateway.press(item)
        self._waiter.require(
            lambda: attendee_field(self._form(), Section.OPTIONAL),
            lambda: UiTimeoutError("the optional attendees box did not appear"),
        )

    def _add_one(self, name: Section, address: str) -> None:
        form = self._form()
        before = len(pills(form, name))
        field = required(attendee_field(form, name), f"{FIELD_NAMES[name]} box")
        self._gateway.type_in(field, address)
        self._waiter.require(
            lambda: self._offered(name, address),
            lambda: self._not_offered(name, address),
            SUGGESTION_WAIT,
        )
        self._gateway.press_in(field, RETURN)
        self._waiter.require(
            lambda: len(pills(self._form(), name)) == before + 1 or None,
            lambda: TextEntryError(f"Teams did not add {address} to the event; nothing was sent"),
            COMMIT_WAIT,
        )

    def _offered(self, name: Section, address: str) -> bool | None:
        form = self._form()
        field = attendee_field(form, name)
        offer = suggestion(form, name)
        if field is None or offer is None or not offer.only(address):
            return None
        return field.value.strip(FILLER).casefold().endswith(address.casefold()) or None

    def _not_offered(self, name: Section, address: str) -> TargetNotFoundError:
        offer = suggestion(self._form(), name)
        seen = "no match" if offer is None else f"{offer.total} matches, first {offer.address}"
        return TargetNotFoundError(
            f"Teams did not offer exactly one person with the address {address} ({seen}), so "
            "nobody was added and nothing was sent"
        )

    def _remove_one(self, address: str) -> None:
        name, index = self._position(address)
        before = pills(self._form(), name)
        self._gateway.open_menu(before[index])
        item = self._waiter.require(
            lambda: menu_item(self._gateway.page(), REMOVE),
            lambda: ElementNotFoundError("Teams offers no Remove option for this attendee"),
            MENU_WAIT,
        )
        self._gateway.press(item)
        self._waiter.require(
            lambda: len(pills(self._form(), name)) == len(before) - 1 or None,
            lambda: ActionNotVerifiedError(f"{address} was not removed; nothing was sent"),
        )

    def _position(self, address: str) -> tuple[Section, int]:
        for name in (Section.REQUIRED, Section.OPTIONAL):
            for index, person in enumerate(self.read(name)):
                if person.address == address:
                    return name, index
        raise TargetNotFoundError(f"{address} is not invited to this event; nothing was sent")
