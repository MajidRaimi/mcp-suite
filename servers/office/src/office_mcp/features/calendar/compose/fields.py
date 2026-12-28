from __future__ import annotations

from collections.abc import Callable
from datetime import date

from office_mcp.features.calendar.compose.dates import DateShape, clock_shape, parse_clock
from office_mcp.features.calendar.compose.gateway import FormGateway
from office_mcp.features.calendar.compose.page import (
    END_DATE,
    END_TIME,
    START_DATE,
    START_TIME,
    combo,
    required,
)
from office_mcp.shared.errors import ActionNotVerifiedError, ElementNotFoundError, TextEntryError
from office_mcp.shared.events import Key, Shortcut
from office_mcp.shared.node import Node
from office_mcp.shared.waiting import Waiter

RETURN = Shortcut(Key.RETURN)
FIELD_WAIT = 3.0
FIELD_LABELS = (START_TIME, END_TIME, END_DATE, START_DATE)


class WhenFields:
    def __init__(self, gateway: FormGateway, waiter: Waiter, root: Callable[[], Node]) -> None:
        self._gateway = gateway
        self._waiter = waiter
        self._root = root

    def has(self, label: str) -> bool:
        return combo(self._root(), label) is not None

    def set_date(self, label: str, shape: DateShape, day: date) -> None:
        field = self._field(label)
        if shape.parse(field.value) == day:
            return
        self._gateway.focus(field)
        self._gateway.set_text(field, shape.format(day))
        self._gateway.focus(self._neighbor(label))
        self._waiter.require(
            lambda: self._shows_date(label, shape, day),
            lambda: TextEntryError(
                f"the {label} box did not take {day.isoformat()}; nothing was sent"
            ),
            FIELD_WAIT,
        )

    def set_time(self, label: str, minutes: int) -> None:
        field = self._field(label)
        if parse_clock(field.value) == minutes:
            return
        shape = clock_shape(field.value)
        if shape is None:
            raise ActionNotVerifiedError(
                f"could not tell how the event form writes times ({field.value!r}); "
                "nothing was sent"
            )
        text = shape.format(minutes)
        self._gateway.focus(field)
        self._gateway.set_text(field, text)
        self._gateway.press_in(field, RETURN)
        self._waiter.require(
            lambda: self._shows_time(label, minutes),
            lambda: TextEntryError(f"the {label} box did not take {text}; nothing was sent"),
            FIELD_WAIT,
        )

    def _field(self, label: str) -> Node:
        return required(combo(self._root(), label), f"{label} box")

    def _neighbor(self, label: str) -> Node:
        root = self._root()
        for other in FIELD_LABELS:
            field = combo(root, other) if other != label else None
            if field is not None:
                return field
        raise ElementNotFoundError(f"the event form shows only the {label} box; nothing was sent")

    def _shows_date(self, label: str, shape: DateShape, day: date) -> bool:
        field = combo(self._root(), label)
        return field is not None and shape.parse(field.value) == day

    def _shows_time(self, label: str, minutes: int) -> bool:
        field = combo(self._root(), label)
        return field is not None and parse_clock(field.value) == minutes
