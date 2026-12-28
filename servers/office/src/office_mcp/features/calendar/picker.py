from __future__ import annotations

from collections.abc import Callable
from datetime import date, timedelta

from office_mcp.features.calendar.gateway import CalendarGateway
from office_mcp.features.calendar.grid import (
    NEXT_MONTH_PREFIX,
    PREVIOUS_MONTH_PREFIX,
    date_picker,
    day_button,
    picker_month,
    toolbar_button,
)
from office_mcp.shared.errors import ElementNotFoundError, TargetError, UiTimeoutError
from office_mcp.shared.node import Node
from office_mcp.shared.waiting import Waiter

PICKER_WAIT = 2.0
MONTH_WAIT = 4.0
MAX_MONTH_STEPS = 60


class DatePicker:
    def __init__(
        self, gateway: CalendarGateway, waiter: Waiter, require_time: Callable[[], None]
    ) -> None:
        self._gateway = gateway
        self._waiter = waiter
        self._require_time = require_time

    def appears(self) -> bool:
        return bool(self._waiter.until(lambda: shows_month(self._gateway.snapshot()), PICKER_WAIT))

    def press(self, day: date) -> None:
        for _ in range(MAX_MONTH_STEPS):
            picker = self._shown()
            button = day_button(picker, day)
            if button is not None:
                self._gateway.press(button)
                return
            self._require_time()
            self._turn_month(picker, day)
        raise TargetError(f"{day.isoformat()} is too far from the week Teams shows")

    def _shown(self) -> Node:
        return self._waiter.require(
            lambda: date_picker(self._gateway.snapshot()),
            lambda: ElementNotFoundError("the Teams calendar date picker was not found"),
            MONTH_WAIT,
        )

    def _turn_month(self, picker: Node, day: date) -> None:
        shown = picker_month(picker)
        if shown is None:
            raise ElementNotFoundError("could not read the month of the Teams date picker")
        forward = day > shown
        button = toolbar_button(picker, NEXT_MONTH_PREFIX if forward else PREVIOUS_MONTH_PREFIX)
        if button is None:
            raise ElementNotFoundError("the Teams date picker has no month buttons")
        self._gateway.press(button)
        expected = month_after(shown) if forward else month_before(shown)
        self._waiter.require(
            lambda: picker_month(self._shown()) == expected,
            lambda: UiTimeoutError("the Teams date picker did not change the month"),
            MONTH_WAIT,
        )


def shows_month(root: Node) -> bool:
    picker = date_picker(root)
    return picker is not None and picker_month(picker) is not None


def month_after(first: date) -> date:
    return (first.replace(day=28) + timedelta(days=4)).replace(day=1)


def month_before(first: date) -> date:
    return (first - timedelta(days=1)).replace(day=1)
