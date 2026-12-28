from __future__ import annotations

from collections.abc import Mapping
from enum import StrEnum
from typing import Protocol

from office_mcp.features.outlook.actions.items import DetailedItem
from office_mcp.features.outlook.gateway import OutlookGateway
from office_mcp.features.outlook.message_facts import (
    REACT_BUTTON,
    react_button,
    reaction_name,
    shown_reactions,
)
from office_mcp.features.outlook.models import Email, Reaction
from office_mcp.features.outlook.reading import HEADER_DETAILS, parse_email
from office_mcp.features.outlook.service import OutlookService, PanePage, require_message
from office_mcp.shared.ax import AxApp
from office_mcp.shared.errors import (
    ActionNotVerifiedError,
    ElementNotFoundError,
    TargetError,
    UiTimeoutError,
)
from office_mcp.shared.node import Node
from office_mcp.shared.recipients import RecipientGuard
from office_mcp.shared.results import ActionResult
from office_mcp.shared.tree import find_all
from office_mcp.shared.waiting import Waiter

PICKER_SUBROLE = "AXUnknown"
PICKER_DEPTH = 8
PICKER_SECONDS = 4.0
SETTLE_SECONDS = 0.7
TONE_SECONDS = 1.5
SHOWN_SECONDS = 6.0
SELECTED = ", selected"
BODY_LIMIT = 2000
ALREADY = "this reaction is there already"
NONE_TO_REMOVE = "there is no such reaction to remove"
PICKER_OPEN = (
    "a reaction picker is open in Outlook already, so nothing was pressed; click beside it to "
    "close it, then try again"
)
SEVERAL_SHOWN = (
    "Outlook shows more than one message at once, so it is not clear which one gets the reaction"
)
OTHER_SHOWN = "Outlook shows another mail now, so nothing was sent; try again"
PICKER_LEFT = "the reaction picker is still open in Outlook; a click beside it closes it"
INSIDE_ONLY = "Outlook allows reactions only inside your organization"
NO_BUTTON = "Outlook shows no React button for this mail"
UNSURE = "The reaction may be visible to the others. Look at the mail before trying again."
NOT_ALL_READ = (
    "not every address of this mail can be read, so nothing was sent; everyone on the mail "
    "would see the reaction"
)


class MailReaction(StrEnum):
    LIKE = "like"
    LOVE = "love"
    LAUGH = "laugh"
    CELEBRATE = "celebrate"
    SURPRISED = "surprised"
    SAD = "sad"


PICKER_NAMES: Mapping[MailReaction, str] = {
    MailReaction.LIKE: "like",
    MailReaction.LOVE: "heart",
    MailReaction.LAUGH: "laugh",
    MailReaction.CELEBRATE: "celebrate",
    MailReaction.SURPRISED: "surprised",
    MailReaction.SAD: "sad",
}


class ReactionPicker(Protocol):
    def open(self) -> dict[str, bool]: ...

    def choose(self, name: str) -> None: ...

    def is_open(self) -> bool: ...


class AxReactionPicker:
    def __init__(self, app: AxApp, gateway: OutlookGateway, waiter: Waiter) -> None:
        self._app = app
        self._gateway = gateway
        self._waiter = waiter

    def open(self) -> dict[str, bool]:
        self._toggle()
        if not self._waiter.until(self._choices, PICKER_SECONDS):
            raise UiTimeoutError("the reaction picker of Outlook did not open")
        self._waiter.sleep(SETTLE_SECONDS)
        return {name: selected for name, (selected, _) in self._choices().items()}

    def choose(self, name: str) -> None:
        found = self._choices().get(name)
        if found is None:
            raise ElementNotFoundError(f"the reaction picker has no {name!r}")
        self._app.perform(found[1], "AXPress", name)
        if self._waiter.until(self._tones_or_closed, TONE_SECONDS) and self._offers_tones():
            self._waiter.sleep(SETTLE_SECONDS)
            tone = self._choices().get(name)
            if tone is not None:
                self._app.perform(tone[1], "AXPress", name)

    def is_open(self) -> bool:
        return not self._closed()

    def _closed(self) -> bool:
        return not self._choices()

    def _tones_or_closed(self) -> bool:
        return self._closed() or self._offers_tones()

    def _offers_tones(self) -> bool:
        names = [picker_choice(title)[0] for title, _ in self._buttons()]
        return len(names) != len(set(names))

    def _toggle(self) -> None:
        pane = self._gateway.reading_pane(with_body=False)
        button = react_button(pane) if pane is not None else None
        if button is None or button.handle is None:
            raise ElementNotFoundError(NO_BUTTON)
        self._app.perform(button.handle, "AXPress", "React")

    def _choices(self) -> dict[str, tuple[bool, object]]:
        found: dict[str, tuple[bool, object]] = {}
        for title, button in self._buttons():
            name, selected = picker_choice(title)
            if name not in found or selected:
                found[name] = (selected, button)
        return found

    def _buttons(self) -> list[tuple[str, object]]:
        known = set(PICKER_NAMES.values())
        return [
            (title, button)
            for window in self._app.windows()
            if self._app.text(window, "AXSubrole") == PICKER_SUBROLE
            for button in find_all(self._app, window, self._is_button, PICKER_DEPTH)
            for title in [self._app.text(button, "AXTitle")]
            if picker_choice(title)[0] in known
        ]

    def _is_button(self, element: object) -> bool:
        return self._app.text(element, "AXRole") == "AXButton"


class ReactionService:
    def __init__(
        self,
        core: OutlookService,
        gateway: OutlookGateway,
        picker: ReactionPicker,
        guard: RecipientGuard,
        waiter: Waiter,
    ) -> None:
        self._core = core
        self._gateway = gateway
        self._picker = picker
        self._guard = guard
        self._waiter = waiter

    def react(
        self, ref: str, reaction: MailReaction, remove: bool, folder: str | None
    ) -> ActionResult:
        name = PICKER_NAMES[reaction]
        self._core.warnings()
        with self._core.scope(foreground=True) as scope:
            if self._picker.is_open():
                raise ActionNotVerifiedError(PICKER_OPEN)
            page = PanePage(BODY_LIMIT, max_messages=1)
            conversation = self._core.open(scope, ref, folder, True, page, keys_only=True)
            opened = conversation.opened
            require_message(opened.email)
            require_one_message(opened.pane)
            require_button(opened.pane)
            self._guard.require_emails(everyone(opened.email))
            verified, detail, after = self._apply(name, remove, opened.email)
            notes = conversation.close()
        left = (
            ()
            if self._waiter.until(lambda: not self._picker.is_open(), TONE_SECONDS)
            else (PICKER_LEFT,)
        )
        item = DetailedItem(
            ref=ref,
            ok=True,
            label=opened.email.subject[:80],
            location=opened.row.summary.folder,
            verified=verified,
            detail=detail,
            facts=(("reactions", [item.to_record() for item in after]),),
        )
        return ActionResult(
            action="react",
            items=(item,),
            skipped=(),
            focus=scope.focus,
            notes=(*notes, *self._core.warnings(), *left),
        )

    def _apply(
        self, name: str, remove: bool, approved: Email
    ) -> tuple[bool, str, tuple[Reaction, ...]]:
        before = self._shown()
        if remove and count_of(before, name) == 0:
            return True, NONE_TO_REMOVE, before
        chosen = self._picker.open().get(name)
        if chosen is None:
            raise TargetError(f"Outlook does not offer the reaction {name!r} now")
        if chosen is not remove:
            return True, NONE_TO_REMOVE if remove else ALREADY, before
        self._require_same(approved)
        self._picker.choose(name)
        wanted = count_of(before, name) + (-1 if remove else 1)
        done = self._waiter.until(lambda: count_of(self._shown(), name) == wanted, SHOWN_SECONDS)
        change = "removed" if remove else "added"
        return bool(done), change if done else UNSURE, self._shown()

    def _require_same(self, approved: Email) -> None:
        pane = self._gateway.reading_pane(with_body=False)
        shown = parse_email(pane) if pane is not None else None
        if pane is None or shown is None or identity(shown) != identity(approved):
            raise TargetError(OTHER_SHOWN)
        require_one_message(pane)

    def _shown(self) -> tuple[Reaction, ...]:
        pane = self._gateway.reading_pane(with_body=False)
        if pane is None:
            raise ActionNotVerifiedError(UNSURE)
        return shown_reactions(pane)


def picker_choice(title: str) -> tuple[str, bool]:
    selected = title.endswith(SELECTED)
    return reaction_name(title.removesuffix(SELECTED)), selected


def count_of(reactions: tuple[Reaction, ...], name: str) -> int:
    return sum(reaction.count for reaction in reactions if reaction.name == name)


def identity(email: Email) -> tuple[str, str, tuple[str, ...]]:
    return email.subject, email.sent, everyone(email)


def require_one_message(pane: Node) -> None:
    headers = sum(node.description == HEADER_DETAILS for node in pane.walk())
    buttons = sum(node.dom_id == REACT_BUTTON for node in pane.walk())
    if headers > 1 or buttons > 1:
        raise TargetError(SEVERAL_SHOWN)


def require_button(pane: Node) -> None:
    button = react_button(pane)
    if button is None:
        raise TargetError(NO_BUTTON)
    if button.enabled is False:
        raise TargetError(INSIDE_ONLY)


def everyone(email: Email) -> tuple[str, ...]:
    people = [person for group in email.recipients.values() for person in group]
    if email.sender is None or not people or any(email.hidden_recipients.values()):
        raise TargetError(NOT_ALL_READ)
    addresses = [email.sender.email, *(person.email for person in people)]
    if not all(addresses):
        raise TargetError(NOT_ALL_READ)
    return tuple(dict.fromkeys(addresses))
