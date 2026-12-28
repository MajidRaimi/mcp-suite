from __future__ import annotations

from contextlib import suppress
from datetime import tzinfo

from office_mcp.features.calendar.forms import ESCAPE, open_dialog
from office_mcp.features.calendar.gateway import CalendarGateway
from office_mcp.features.calendar.grid import buttons_for, title_box
from office_mcp.features.calendar.identity import Likeness, card_likeness, zone_of
from office_mcp.features.calendar.models import CalendarEvent
from office_mcp.features.calendar.peek import find_peek
from office_mcp.shared.cleanup import CleanupStack
from office_mcp.shared.errors import (
    ActionNotVerifiedError,
    AmbiguousTargetError,
    OfficeError,
    TargetNotFoundError,
    UiTimeoutError,
)
from office_mcp.shared.node import Node
from office_mcp.shared.waiting import Waiter

PEEK_WAIT = 6.0
SURE_WAIT = 2.0
MORE_PRESSES = 2
CLOSE_CARD = "close the Teams event card"
GONE = (
    "the event is no longer in the Teams calendar at that time (it was moved, renamed or "
    "removed); list events again"
)
OTHER_EVENT = (
    "Teams opened the card of another event than {event}, so nothing was read or changed; list "
    "events again and retry"
)
NOT_PROVEN = (
    "the event card does not show clearly that it is {event}, so nothing was sent; open it in "
    "Teams instead"
)
COLLISION = (
    "several events share this id (same subject, start, end and organizer, for example a "
    "duplicate invite); open it in Teams instead"
)


def pick_event(root: Node, zone: tzinfo, event_id: str) -> tuple[CalendarEvent, Node]:
    matches = buttons_for(root, zone, event_id)
    if not matches:
        raise TargetNotFoundError(GONE)
    if len(matches) > 1:
        raise AmbiguousTargetError(COLLISION, [describe(event) for event, _node in matches])
    return matches[0]


def describe(event: CalendarEvent) -> str:
    organizer = f" by {event.organizer}" if event.organizer else ""
    return f"{event.subject} ({event.start_text()} to {event.end_text()}{organizer})"


class EventCards:
    def __init__(self, gateway: CalendarGateway, waiter: Waiter) -> None:
        self._gateway = gateway
        self._waiter = waiter

    def open(self, cleanup: CleanupStack, button: Node, event: CalendarEvent) -> Node:
        self._gateway.press(button)
        cleanup.push(CLOSE_CARD, self.close)
        card = self._same_card(event)
        for _ in range(MORE_PRESSES):
            card = card or self._opened_again(event)
        card = card or self._any_card(event)
        if card is not None:
            return card
        if self.current() is None:
            raise UiTimeoutError("the Teams event card did not open")
        raise ActionNotVerifiedError(OTHER_EVENT.format(event=describe(event)))

    def _same_card(self, event: CalendarEvent) -> Node | None:
        self._waiter.until(lambda: self.like(event, Likeness.SAME) or self._renaming(), SURE_WAIT)
        return self.like(event, Likeness.SAME)

    def _renaming(self) -> Node | None:
        return title_box(self._gateway.snapshot())

    def _any_card(self, event: CalendarEvent) -> Node | None:
        return self._waiter.until(
            lambda: self.like(event, Likeness.SAME, Likeness.UNKNOWN), PEEK_WAIT - SURE_WAIT
        )

    def _opened_again(self, event: CalendarEvent) -> Node | None:
        root = self._gateway.snapshot()
        if find_peek(root) is not None or open_dialog(root) is not None:
            return None
        with suppress(OfficeError):
            self._gateway.press_key(ESCAPE)
        button = self._waiter.until(lambda: self._button_of(event), SURE_WAIT)
        if button is None:
            return None
        self._gateway.press(button)
        return self._same_card(event)

    def _button_of(self, event: CalendarEvent) -> Node | None:
        root = self._gateway.snapshot()
        found = buttons_for(root, zone_of(event), event.id)
        return found[0][1] if len(found) == 1 and title_box(root) is None else None

    def like(self, event: CalendarEvent, *accepted: Likeness) -> Node | None:
        card = self.current()
        return card if card is not None and card_likeness(card, event) in accepted else None

    def require_same(self, card: Node, event: CalendarEvent) -> Node:
        if card_likeness(card, event) is not Likeness.SAME:
            raise ActionNotVerifiedError(NOT_PROVEN.format(event=describe(event)))
        return card

    def current(self) -> Node | None:
        return find_peek(self._gateway.snapshot())

    def close(self) -> None:
        if self._renaming() is not None:
            self._gateway.press_key(ESCAPE)
        self._gateway.close_popups()
