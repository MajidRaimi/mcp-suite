from __future__ import annotations

import re
from collections.abc import Callable
from contextlib import suppress

from office_mcp.features.teams.chats.sections import owner_id
from office_mcp.features.teams.gateway import TeamsGateway
from office_mcp.features.teams.patience import Patience
from office_mcp.features.teams.writing.newchat import (
    Recipient,
    card_addresses,
    card_openers,
    chip_name,
    chip_person,
    chips,
    new_message_button,
    one_to_one_thread,
    options,
    person_card,
    picker,
)
from office_mcp.shared.cleanup import CleanupStack
from office_mcp.shared.errors import (
    AmbiguousTargetError,
    ComposeBusyError,
    ElementNotFoundError,
    ForbiddenActionError,
    OfficeError,
    TargetError,
    TargetNotFoundError,
    UiTimeoutError,
)
from office_mcp.shared.node import Node
from office_mcp.shared.recipients import normalize_email
from office_mcp.shared.waiting import Waiter

CLEAR_FORM = "empty the new message form"
OPTION_WAIT = 8.0
CARD_WAIT = 5.0
CLOSE_WAIT = 3.0
STEADY_LOOKS = 2
MAX_CANDIDATES = 8
NO_MATCH = re.compile(r"find any match", re.IGNORECASE)
UNFINISHED = (
    "Teams already shows a new message with recipients; finish or close it first. Nothing was sent."
)
NOBODY = "Teams found nobody with the address {address!r}; nothing was sent"
NOT_A_PERSON = (
    "{address!r} is not one person in the owner's organisation (it may be a group, a channel or "
    "someone outside); office-mcp starts one to one chats only. Nothing was sent."
)


class AddressResolver:
    def __init__(self, gateway: TeamsGateway, waiter: Waiter) -> None:
        self._gateway = gateway
        self._waiter = waiter
        self._patience = Patience(gateway, waiter)

    def resolve(self, cleanup: CleanupStack, address: str) -> Recipient:
        wanted = normalize_email(address)
        self._open_form(cleanup)
        chip = self._pick(wanted)
        person = chip_person(chip)
        if person is None:
            raise ForbiddenActionError(NOT_A_PERSON.format(address=wanted))
        self._confirm_address(chip, wanted)
        root = self._require_only(person)
        owner = owner_id(root)
        if owner is None:
            raise ElementNotFoundError(
                "the Teams account could not be read from the chat list; nothing was sent"
            )
        return Recipient(
            address=wanted,
            name=chip_name(chip) or wanted,
            person_id=person,
            thread_id=one_to_one_thread(owner, person),
        )

    def clear(self) -> None:
        root = self._gateway.snapshot()
        if person_card(root) is not None:
            self._gateway.close_popups()
        for _ in range(len(chips(root))):
            left = chips(self._gateway.snapshot())
            if not left:
                break
            self._gateway.press(left[0])
            self._waiter.until(self._fewer_than(len(left)), CLOSE_WAIT)
        field = picker(self._gateway.snapshot())
        if field is not None and field.value:
            self._gateway.set_value(field, "")

    def _open_form(self, cleanup: CleanupStack) -> None:
        root = self._patience.reach(
            self._press_new_message,
            lambda current: current if picker(current) is not None else None,
            lambda: UiTimeoutError("Teams did not open a new message; nothing was sent"),
        )
        if chips(root):
            raise ComposeBusyError(UNFINISHED)
        cleanup.push(CLEAR_FORM, self.clear)

    def _press_new_message(self, root: Node) -> None:
        if picker(root) is not None:
            return
        button = new_message_button(root)
        if button is None:
            raise ElementNotFoundError("the Teams New message button was not found")
        self._gateway.press(button)

    def _pick(self, address: str) -> Node:
        option = self._only_option(address)
        self._gateway.press(option)
        picked = self._waiter.until(lambda: chips(self._gateway.snapshot()) or None, OPTION_WAIT)
        if not picked:
            raise TargetNotFoundError(NOBODY.format(address=address))
        if len(picked) > 1:
            raise ForbiddenActionError(NOT_A_PERSON.format(address=address))
        return picked[0]

    def _only_option(self, address: str) -> Node:
        field = picker(self._gateway.snapshot())
        if field is None:
            raise ElementNotFoundError("the Teams To field was not found; nothing was sent")
        self._gateway.set_value(field, address)
        found: list[Node] = []

        def sample() -> int:
            root = self._gateway.snapshot()
            box = picker(root)
            typed = box is not None and normalize_email(box.value) == address
            found[:] = options(root) if typed else []
            return 1 if len(found) == 1 else 0

        self._waiter.settle(sample, minimum=1, stable_rounds=STEADY_LOOKS, timeout=OPTION_WAIT)
        if len(found) > 1:
            names = [option.label() for option in found[:MAX_CANDIDATES]]
            raise AmbiguousTargetError(
                f"{address!r} matches several entries in Teams; nothing was sent.", names
            )
        if not found or NO_MATCH.search(found[0].label()):
            raise TargetNotFoundError(NOBODY.format(address=address))
        return found[0]

    def _confirm_address(self, chip: Node, address: str) -> None:
        shown = self._read_card(chip)
        if not shown:
            raise TargetError(
                f"the profile card of {chip_name(chip)!r} did not show an email address, so "
                f"{address!r} could not be confirmed; nothing was sent"
            )
        if address not in shown:
            raise TargetError(
                f"Teams matched {address!r} to {chip_name(chip)!r}, whose address is "
                f"{', '.join(sorted(shown))}; nothing was sent"
            )

    def _read_card(self, chip: Node) -> frozenset[str]:
        for opener in card_openers(chip):
            if not self._gateway.pressable(opener):
                continue
            with suppress(OfficeError):
                self._gateway.press(opener)
                shown = self._waiter.until(
                    lambda: card_addresses(self._gateway.snapshot()) or None, CARD_WAIT
                )
                if shown:
                    return shown
        return frozenset()

    def _require_only(self, person: str) -> Node:
        self._gateway.close_popups()
        root = self._waiter.until(self._card_closed, CLOSE_WAIT)
        if root is None:
            raise UiTimeoutError("the Teams profile card did not close; nothing was sent")
        if [chip_person(chip) for chip in chips(root)] != [person]:
            raise TargetError("the recipient of the new message changed; nothing was sent")
        return root

    def _card_closed(self) -> Node | None:
        root = self._gateway.snapshot()
        return root if person_card(root) is None else None

    def _fewer_than(self, count: int) -> Callable[[], bool]:
        return lambda: len(chips(self._gateway.snapshot())) < count
