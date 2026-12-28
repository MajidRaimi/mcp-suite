from __future__ import annotations

import re
from collections.abc import Callable

from office_mcp.features.calendar.compose.gateway import FormGateway
from office_mcp.features.calendar.compose.models import ShowAs
from office_mcp.features.calendar.compose.page import (
    answers_invitation,
    folded,
    form_dialog,
    menu_item,
    required,
    toolbar_popup,
)
from office_mcp.features.calendar.compose.requests import REMINDERS
from office_mcp.shared.errors import ActionNotVerifiedError, ElementNotFoundError, SendRefusedError
from office_mcp.shared.node import Node
from office_mcp.shared.text import normalize
from office_mcp.shared.waiting import Waiter

MENU_WAIT = 4.0
NOT_PRESSED = "the button that sends or saves the form was not pressed"
SHOW_AS_LABELS: dict[ShowAs, str] = {
    ShowAs.FREE: "free",
    ShowAs.WORKING_ELSEWHERE: "working elsewhere",
    ShowAs.TENTATIVE: "tentative",
    ShowAs.BUSY: "busy",
    ShowAs.OUT_OF_OFFICE: "out of office",
}
SHOW_AS_CHOICES = {label: choice for choice, label in SHOW_AS_LABELS.items()}
REMINDER_LABELS = {minutes: normalize(label) for minutes, label in REMINDERS.items()}
REMINDER_CHOICES = {label: minutes for minutes, label in REMINDER_LABELS.items()}
REMINDER_POPUP = re.compile(r"^reminder, (?P<choice>.+?)(?: selected)?$")
PRIVACY_LABELS = {True: "private", False: "not private"}
PRIVACY_CHOICES = {label: private for private, label in PRIVACY_LABELS.items()}


def is_show_as(label: str) -> bool:
    return label in SHOW_AS_CHOICES


def is_reminder(label: str) -> bool:
    return REMINDER_POPUP.match(label) is not None


def is_privacy(label: str) -> bool:
    return label in PRIVACY_CHOICES


def shown_show_as(form: Node) -> ShowAs | None:
    popup = toolbar_popup(form, is_show_as)
    return SHOW_AS_CHOICES[folded(popup)] if popup is not None else None


def shown_reminder(form: Node) -> int | None:
    popup = toolbar_popup(form, is_reminder)
    match = REMINDER_POPUP.match(folded(popup)) if popup is not None else None
    return REMINDER_CHOICES.get(match["choice"]) if match is not None else None


def shown_privacy(form: Node) -> bool | None:
    popup = toolbar_popup(form, is_privacy)
    return PRIVACY_CHOICES[folded(popup)] if popup is not None else None


class OptionsEditor:
    def __init__(self, gateway: FormGateway, waiter: Waiter) -> None:
        self._gateway = gateway
        self._waiter = waiter
        self.chosen: list[str] = []
        self.shown: list[str] = []

    def choose_show_as(self, choice: ShowAs) -> None:
        self._choose(
            "show_as",
            is_show_as,
            SHOW_AS_LABELS[choice],
            lambda form: shown_show_as(form) is choice,
        )

    def choose_reminder(self, minutes: int) -> None:
        self._choose(
            "reminder_minutes",
            is_reminder,
            REMINDER_LABELS[minutes],
            lambda form: shown_reminder(form) == minutes,
        )

    def choose_privacy(self, private: bool) -> None:
        self._choose(
            "private",
            is_privacy,
            PRIVACY_LABELS[private],
            lambda form: shown_privacy(form) is private,
        )

    def _form(self) -> Node:
        return required(form_dialog(self._gateway.page()), "open form")

    def _choose(
        self,
        name: str,
        is_popup: Callable[[str], bool],
        label: str,
        done: Callable[[Node], bool],
    ) -> None:
        form = self._form()
        if done(form):
            return
        if answers_invitation(form):
            raise SendRefusedError(f"the {name} of an invitation is not changed here")
        self._gateway.press(required(toolbar_popup(form, is_popup), f"{name} menu"))
        item = self._waiter.require(
            lambda: menu_item(self._gateway.page(), label),
            lambda: ElementNotFoundError(
                f"the {name} menu of the event form has no {label!r}; {NOT_PRESSED}"
            ),
            MENU_WAIT,
        )
        self.chosen.append(name)
        self._gateway.press(item)
        self._waiter.require(
            lambda: done(self._form()),
            lambda: ActionNotVerifiedError(
                f"the {name} of the event form did not change to {label!r}; {NOT_PRESSED}"
            ),
            MENU_WAIT,
        )
        self.shown.append(name)

    def progress(self) -> str:
        unsure = [name for name in self.chosen if name not in self.shown]
        parts = [
            f"already saved in Teams: {', '.join(self.shown)}" if self.shown else "",
            f"chosen, and maybe saved: {', '.join(unsure)}" if unsure else "",
        ]
        return "; ".join(part for part in parts if part)
