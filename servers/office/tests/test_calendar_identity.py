from __future__ import annotations

from datetime import UTC

import pytest
from fakes.p4_calendar import group, static

from office_mcp.features.calendar.identity import Likeness, card_likeness
from office_mcp.features.calendar.models import CalendarEvent
from office_mcp.features.calendar.parse import build_event
from office_mcp.shared.node import Node


def event_of(label: str) -> CalendarEvent:
    event = build_event(label, UTC)
    assert event is not None
    return event


def card(title: Node, when: str) -> Node:
    return Node(role="AXGroup", classes=("ms-Callout",), children=(title, group("Time", when)))


SYNC = event_of("Contoso sync, 13:00 to 13:15, Monday, December 28, 2026, By Jane Doe, Busy")
LATE = event_of("Release night, 23:15 to 01:00, Monday, December 28, 2026, Busy")
TRIP = event_of(
    "Field trip, all day event, Monday, December 28, 2026 to Tuesday, December 29, 2026"
)


@pytest.mark.parametrize(
    ("event", "title", "when", "expected"),
    [
        (SYNC, "Contoso sync", "Mon 12/28/2026 13:00 - 13:15", Likeness.SAME),
        (SYNC, "Contoso  Sync", "Mon 28/12/2026 1:00 PM - 1:15 PM", Likeness.SAME),
        (SYNC, "Canceled: Contoso sync", "Mon 12/28/2026 13:00 - 13:15", Likeness.SAME),
        (SYNC, "Contoso s...", "Mon 12/28/2026 13:00 - 13:15", Likeness.SAME),
        (SYNC, "Fabrikam...", "Mon 12/28/2026 13:00 - 13:15", Likeness.OTHER),
        (SYNC, "Contoso sync", "Mon 12/28/2026 14:00 - 14:15", Likeness.OTHER),
        (SYNC, "Contoso sync", "Tue 12/29/2026 13:00 - 13:15", Likeness.OTHER),
        (SYNC, "Contoso sync", "Mon 12/28/2026 (All day)", Likeness.OTHER),
        (SYNC, "Contoso sync", "Today at 13:00", Likeness.UNKNOWN),
        (SYNC, "", "Mon 12/28/2026 13:00 - 13:15", Likeness.UNKNOWN),
        (LATE, "Release night", "Mon 12/28/2026 23:15 - 01:00", Likeness.SAME),
        (LATE, "Release night", "Mon 12/28/2026, 23:15 to Tue 12/29/2026, 01:00", Likeness.SAME),
        (TRIP, "Field trip", "Mon 12/28/2026 to Tue 12/29/2026", Likeness.SAME),
        (TRIP, "Field trip", "Mon 12/28/2026 (All day)", Likeness.OTHER),
    ],
)
def test_a_card_is_compared_with_the_picked_event(
    event: CalendarEvent, title: str, when: str, expected: Likeness
) -> None:
    assert card_likeness(card(group("Title", title), when), event) is expected


def test_the_full_title_of_a_shortened_card_counts() -> None:
    title = Node(
        role="AXGroup", title="Title", help="Contoso sync", children=(static("Contoso s..."),)
    )

    assert card_likeness(card(title, "Mon 12/28/2026 13:00 - 13:15"), SYNC) is Likeness.SAME
