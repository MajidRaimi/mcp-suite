from __future__ import annotations

from dataclasses import dataclass, field, replace
from datetime import date

from fakes.p4_calendar import menu
from fakes.p4_calendar_live import LiveDesk, LiveEvent, button, invitation
from office_mcp.shared.node import Node

MONDAY = date(2026, 11, 16)
ANSWERS = {
    "accept": 'You responded "Accept"',
    "decline": 'You responded "Decline"',
    "item:Tentative": 'You responded "Tentative"',
}
SCOPES = {"This event": "RSVP to this event", "All events in the series": "RSVP to this series"}


@dataclass
class RsvpDesk(LiveDesk):
    scope_label: str = "RSVP to this event"
    scope_menu: bool = False
    scope_stuck: bool = False
    scope_drifts: bool = False
    scope_hidden: bool = False
    controls_late: int = 2
    removes_declined: bool = False
    flickers: int = 0
    more_items: tuple[str, ...] = ("Tentative",)
    answered_for: list[str] = field(default_factory=list)

    def layers(self) -> list[Node]:
        layers = super().layers()
        if self.more_menu:
            layers.append(menu("more", *self.more_items))
        if self.scope_menu:
            layers.append(menu("scope", *SCOPES))
        return layers

    def shown_events(self, first: date, last: date) -> tuple[Node, ...]:
        if self.answered_for and self.flickers > 0:
            self.flickers -= 1
            return ()
        return super().shown_events(first, last)

    def rsvp_controls(self) -> tuple[Node, ...]:
        self.controls_late -= 1
        if self.controls_late >= 0:
            return ()
        shown = tuple(
            replace(node, value="1" if self.email_checked else "0")
            if node.handle == "email"
            else node
            for node in super().rsvp_controls()
        )
        if self.scope_hidden:
            return shown[1:]
        return (button(self.scope_label, "rsvp", role="AXPopUpButton"), *shown[1:])

    def press_control(self, handle: str) -> None:
        title = handle.removeprefix("item:")
        if handle == "rsvp":
            self.scope_menu = True
        elif title in SCOPES:
            self.scope_menu = False
            self.scope_label = self.scope_label if self.scope_stuck else SCOPES[title]
        else:
            if handle == "email" and self.scope_drifts:
                self.scope_label = SCOPES["All events in the series"]
            super().press_control(handle)

    def commit(self, handle: str) -> None:
        index = self.peek_for
        assert index is not None
        self.answered_for.append(self.scope_label)
        super().commit(handle)
        if self.apply_response:
            self.live(index).answered = ANSWERS[handle]
        if handle == "decline" and self.removes_declined:
            self.events.pop(index)


def meeting(recurring: bool = False) -> LiveEvent:
    event = invitation("Contoso sync", MONDAY)
    event.recurring = recurring
    if recurring:
        event.label += ", Recurring event"
    return event
