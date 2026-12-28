from __future__ import annotations

from datetime import UTC, date, datetime, timedelta
from zoneinfo import ZoneInfo

import pytest

from office_mcp.features.calendar.compose.dates import (
    DateOrder,
    DateShape,
    When,
    clock_shape,
    date_shapes,
    parse_clock,
    parse_when,
    standard_offset,
    zone_offset,
)
from office_mcp.features.calendar.compose.models import Attendee
from office_mcp.features.calendar.compose.page import (
    Section,
    Suggestion,
    close_button,
    form_dialog,
    suggestion,
)
from office_mcp.features.calendar.compose.people import difference, parse_copied
from office_mcp.shared.node import Node

MONTH_FIRST = DateShape(DateOrder.MONTH_FIRST)
DAY_FIRST = DateShape(DateOrder.DAY_FIRST)


def status(text: str) -> Node:
    field = Node(
        role="AXGroup",
        dom_id="EVENT_CalendarCompose_48_REQUIRED",
        children=(Node(role="AXStaticText", value=text),),
    )
    return Node(role="AXGroup", children=(field,))


@pytest.mark.parametrize(
    ("label", "pane", "expected"),
    [
        ("Mon 11/16/2026 10:00 - 10:30", None, (MONTH_FIRST,)),
        ("Mon 16/11/2026 10:00 - 10:30", None, (DAY_FIRST,)),
        ("Mon 16.11.2026 10:00 - 10:30", None, (DateShape(DateOrder.DAY_FIRST, "."),)),
        ("Mon 2026-11-16 10:00 - 10:30", None, (DateShape(DateOrder.YEAR_FIRST, "-"),)),
        ("Thu 12/11/2026 10:00 - 10:30", date(2026, 11, 12), (DAY_FIRST,)),
        ("Tue 12/11/2026 10:00 - 10:30", date(2026, 11, 12), ()),
        ("no date here", None, ()),
    ],
)
def test_date_shape_is_proven_by_weekday_and_side_pane(
    label: str, pane: date | None, expected: tuple[DateShape, ...]
) -> None:
    assert date_shapes(label, pane) == expected


@pytest.mark.parametrize(
    ("label", "expected"),
    [
        (
            "Mon 11/16/2026 10:00 - 10:30",
            When(date(2026, 11, 16), date(2026, 11, 16), 600, 630),
        ),
        (
            "Mon 11/16/2026, 11:15 PM to Tue 11/17/2026, 1:00 AM",
            When(date(2026, 11, 16), date(2026, 11, 17), 1395, 60),
        ),
        (
            "Mon 11/16/2026 (All day)",
            When(date(2026, 11, 16), date(2026, 11, 16), None, None),
        ),
        (
            "Mon 11/16/2026 to Tue 11/17/2026",
            When(date(2026, 11, 16), date(2026, 11, 17), None, None),
        ),
        ("Tue 11/16/2026 10:00 - 10:30", None),
        ("Mon 11/16/2026 10:00", None),
    ],
)
def test_time_text_of_the_form(label: str, expected: When | None) -> None:
    assert parse_when(label, MONTH_FIRST) == expected


@pytest.mark.parametrize(
    ("sample", "shown"),
    [
        ("09:00", ("00:05", "13:30")),
        ("9:00", ("0:05", "13:30")),
        ("9:00 AM", ("12:05 AM", "1:30 PM")),
        ("09:00 AM", ("12:05 AM", "01:30 PM")),
    ],
)
def test_times_are_written_the_way_the_field_shows_them(
    sample: str, shown: tuple[str, str]
) -> None:
    shape = clock_shape(sample)

    assert shape is not None
    assert (shape.format(5), shape.format(810)) == shown
    assert parse_clock(shape.format(810)) == 810


def test_time_zone_label_is_compared_by_standard_offset() -> None:
    summer = datetime(2026, 7, 1, 12, 0, tzinfo=ZoneInfo("Europe/Berlin"))

    assert zone_offset("(UTC+01:00) Amsterdam, Berlin, Bern") == standard_offset(summer)
    assert zone_offset("(UTC-03:30) Newfoundland") == -timedelta(hours=3, minutes=30)
    assert zone_offset("(UTC) Coordinated Universal Time") == standard_offset(
        datetime(2026, 7, 1, tzinfo=UTC)
    )
    assert zone_offset("Kuwait, Riyadh") is None


def test_only_one_match_with_the_same_address_is_accepted() -> None:
    offer = suggestion(status("Alice Example - Alice@example.com 1 of 1"), Section.REQUIRED)

    assert offer == Suggestion("Alice Example", "Alice@example.com", 1, 1)
    assert offer is not None
    assert offer.only("alice@example.com") is True
    assert offer.only("alice@contoso.com") is False


@pytest.mark.parametrize("text", ["Alice Example - alice@example.com 1 of 2", "No results"])
def test_other_suggestion_texts_are_not_accepted(text: str) -> None:
    offer = suggestion(status(text), Section.REQUIRED)

    assert offer is None or offer.only("alice@example.com") is False


def test_copied_attendees_keep_order_and_drop_what_has_no_address() -> None:
    copied = '"Example, Alice" <Alice@example.com>; Bob Example <bob@example.com>; "Room" <>'

    assert parse_copied(copied) == (
        Attendee("Example, Alice", "alice@example.com"),
        Attendee("Bob Example", "bob@example.com"),
    )


def test_difference_counts_repeated_addresses() -> None:
    assert difference(["A@example.com"], ["a@example.com"]) == ""
    assert "unexpected a@example.com" in difference(["a@example.com"] * 2, ["a@example.com"])


def test_close_button_of_the_form_is_never_the_one_of_a_side_pane() -> None:
    pane = Node(
        role="AXGroup",
        subrole="AXLandmarkRegion",
        title="Tracking Pane",
        children=(Node(role="AXButton", title="Close", handle="pane"),),
    )
    dialog = Node(
        role="AXGroup",
        subrole="AXApplicationDialog",
        children=(pane, Node(role="AXButton", title="Close", handle="form")),
    )

    found = close_button(dialog)

    assert found is not None
    assert found.handle == "form"
    assert form_dialog(Node(role="AXWebArea", children=(pane,))) is None
