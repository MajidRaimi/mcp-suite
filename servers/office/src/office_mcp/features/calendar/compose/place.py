from __future__ import annotations

from office_mcp.features.calendar.compose.gateway import FormGateway
from office_mcp.features.calendar.compose.page import (
    form_dialog,
    location_field,
    location_tags,
    location_text,
    required,
)
from office_mcp.shared.drafts import written_exactly
from office_mcp.shared.errors import ActionNotVerifiedError, TextEntryError
from office_mcp.shared.events import Key, Shortcut
from office_mcp.shared.node import Node
from office_mcp.shared.waiting import Waiter

RETURN = Shortcut(Key.RETURN)
LAST_SUGGESTION = Shortcut(Key.UP)
BACKSPACE = Shortcut(Key.DELETE)
SUGGESTION_PAUSES = (1.2, 2.5)
TAG_WAIT = 4.0
MAX_LOCATIONS = 10


class PlaceEditor:
    def __init__(self, gateway: FormGateway, waiter: Waiter) -> None:
        self._gateway = gateway
        self._waiter = waiter

    def write(self, text: str) -> None:
        self._clear()
        if not text:
            return
        for pause in SUGGESTION_PAUSES:
            if self._enter(text, pause):
                return
            self._clear()
        raise TextEntryError(
            f"Teams replaced the location {text!r} with one of its suggestions; nothing was sent"
        )

    def _form(self) -> Node:
        return required(form_dialog(self._gateway.page()), "open form")

    def _field(self) -> Node:
        return required(location_field(self._form()), "location box")

    def _count(self) -> int:
        return len(location_tags(self._form()))

    def _enter(self, text: str, pause: float) -> bool:
        field = self._field()
        self._gateway.focus(field)
        self._gateway.set_text(field, text)
        self._waiter.sleep(pause)
        self._gateway.press_in(field, LAST_SUGGESTION)
        self._gateway.press_in(field, RETURN)
        added = self._waiter.until(lambda: self._count() == 1, TAG_WAIT)
        return bool(added) and written_exactly(text, location_text(self._form()))

    def _clear(self) -> None:
        for _ in range(MAX_LOCATIONS):
            field = self._field()
            if field.value:
                self._gateway.set_text(field, "")
            count = self._count()
            if not count:
                return
            self._gateway.press_in(field, BACKSPACE)
            self._await_fewer(count)
        raise ActionNotVerifiedError("the event has too many locations; nothing was sent")

    def _await_fewer(self, count: int) -> None:
        self._waiter.require(
            lambda: self._count() < count,
            lambda: ActionNotVerifiedError(
                "a location on the event form could not be removed; nothing was sent"
            ),
            TAG_WAIT,
        )
