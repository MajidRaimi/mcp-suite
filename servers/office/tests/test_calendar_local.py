from __future__ import annotations

from datetime import UTC, date, datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

import pytest
from fakes.store_calendar import Booking, Person, calendar_object
from fakes.store_desk import TODAY, local_calendar

from office_mcp.features.calendar.local.service import LocalCalendar
from office_mcp.features.calendar.models import EventListing, EventQuery, EventReference, MyResponse

ZONE = ZoneInfo("Asia/Riyadh")
NINE = datetime(2026, 11, 16, 6, tzinfo=UTC)
SERIES = "040000008200E00074C5B7101A82E008"


def asked(first: date = TODAY, days: int = 1, canceled: bool = False) -> EventQuery:
    return EventQuery(first, days, canceled, limit=100)


def listed(calendar: LocalCalendar, query: EventQuery) -> EventListing:
    listing = calendar.listing(query)
    assert listing is not None
    return listing


def test_events_carry_the_same_id_as_the_teams_reading(tmp_path: Path) -> None:
    calendar = local_calendar(tmp_path, Booking(1, "Budget", NINE, location="Room 4"))

    event = listed(calendar, asked()).events[0]

    assert event.id == (
        EventReference(
            "Budget",
            "2026-11-16T09:00:00+03:00",
            "2026-11-16T09:30:00+03:00",
            "Omar Example",
            False,
        ).id
    )
    assert (event.location, event.show_as, event.recurring) == ("Room 4", "busy", False)


def test_days_series_masters_and_canceled_events_are_filtered(tmp_path: Path) -> None:
    calendar = local_calendar(
        tmp_path,
        Booking(1, "Later", NINE + timedelta(hours=4)),
        Booking(2, "Earlier", NINE),
        Booking(3, "Tomorrow", NINE + timedelta(days=1)),
        Booking(4, "Series", NINE, type=3),
        Booking(5, "Weekly", NINE + timedelta(hours=1), type=1),
        Booking(6, "Canceled: Review", NINE + timedelta(hours=2)),
    )

    today = [(event.subject, event.recurring) for event in listed(calendar, asked()).events]
    every = [event.subject for event in listed(calendar, asked(canceled=True)).events]

    assert today == [("Earlier", False), ("Weekly", True), ("Later", False)]
    assert every == ["Earlier", "Weekly", "Review", "Later"]


def test_an_all_day_event_keeps_its_date(tmp_path: Path) -> None:
    midnight = datetime(2026, 11, 16, tzinfo=UTC)
    calendar = local_calendar(
        tmp_path, Booking(1, "Holiday", midnight, minutes=24 * 60, all_day=True)
    )

    event = listed(calendar, asked()).events[0]

    assert event.all_day
    assert (event.start.date(), event.end.date()) == (TODAY, TODAY + timedelta(days=1))
    assert not listed(calendar, asked(TODAY + timedelta(days=1))).events


def test_a_free_day_is_an_empty_answer(tmp_path: Path) -> None:
    calendar = local_calendar(tmp_path, Booking(1, "Budget", NINE))

    assert listed(calendar, asked(TODAY + timedelta(days=5))).events == ()


@pytest.mark.parametrize("first", [TODAY - timedelta(days=91), TODAY + timedelta(days=351)])
def test_days_outside_the_kept_window_are_left_to_teams(tmp_path: Path, first: date) -> None:
    calendar = local_calendar(tmp_path, Booking(1, "Budget", NINE))

    assert calendar.listing(asked(first)) is None


def test_an_empty_store_is_not_taken_for_a_free_calendar(tmp_path: Path) -> None:
    calendar = local_calendar(tmp_path, Booking(4, "Series", NINE, type=3))

    assert calendar.listing(asked()) is None


def test_the_newest_copy_of_an_event_is_used(tmp_path: Path) -> None:
    uid = "A" * 40
    calendar = local_calendar(
        tmp_path,
        Booking(1, "Old title", NINE, uid=uid, changed=1),
        Booking(2, "New title", NINE, uid=uid, changed=2),
    )

    assert [event.subject for event in listed(calendar, asked()).events] == ["New title"]


def test_event_details_are_complete_for_a_small_meeting(tmp_path: Path) -> None:
    people = (
        Person("Jane Example", "jane@example.com", response=0),
        Person("", "sara@example.com", optional=True, response=2),
    )
    booking = Booking(
        1,
        "Budget",
        NINE,
        link="https://teams.example/join",
        notes="<p>Bring the numbers</p>",
        people=people,
        response=4,
    )
    calendar = local_calendar(tmp_path, booking)
    event = listed(calendar, asked()).events[0]

    details = calendar.event(event.id)

    assert details is not None and details.page is not None
    page = details.page
    assert (page.join_url, page.notes) == ("https://teams.example/join", "Bring the numbers")
    assert page.my_response is MyResponse.NOT_RESPONDED
    assert [(who.name, who.response, who.required) for who in page.attendees.people] == [
        ("Jane Example", MyResponse.ACCEPTED, True),
        ("sara@example.com", MyResponse.DECLINED, False),
    ]
    assert not page.attendees.partial
    assert details.warnings == ()


def test_a_large_meeting_says_that_people_are_missing(tmp_path: Path) -> None:
    people = tuple(Person(f"Guest {at}", f"guest{at}@example.com") for at in range(8))
    calendar = local_calendar(tmp_path, Booking(1, "All hands", NINE, people=people))
    event = listed(calendar, asked()).events[0]

    details = calendar.event(event.id)

    assert details is not None and details.page is not None
    assert details.page.attendees.partial
    assert "full=true" in details.warnings[0]


def test_an_unknown_event_is_left_to_teams(tmp_path: Path) -> None:
    calendar = local_calendar(tmp_path, Booking(1, "Budget", NINE))
    unknown = EventReference("Other", "2026-11-16T09:00:00+03:00", "x", "", False).id

    assert calendar.event(unknown) is None


def test_no_answer_right_after_a_calendar_change(tmp_path: Path) -> None:
    calendar = local_calendar(tmp_path, Booking(1, "Budget", NINE))

    calendar.changed()

    assert calendar.listing(asked()) is None


def test_an_invitation_is_described_by_its_next_occurrence(tmp_path: Path) -> None:
    calendar = local_calendar(
        tmp_path,
        Booking(1, "Sync", NINE, uid=f"{SERIES}07EA0B10AAAA", type=1, location="Room 4"),
        Booking(
            2, "Sync", NINE + timedelta(days=7), uid=f"{SERIES}07EA0B17AAAA", type=1, minutes=60
        ),
    )
    invite = f"{SERIES}00000000AAAA"

    first = calendar.invitation(invite, NINE - timedelta(days=2))
    second = calendar.invitation(invite, NINE + timedelta(days=1))

    assert first == "Mon 16/11/2026, 09:00 (30 minutes) at Room 4"
    assert second == "Mon 23/11/2026, 09:00 (60 minutes)"
    assert calendar.invitation("unknown", NINE) == ""


def test_events_of_other_calendars_are_left_out(tmp_path: Path) -> None:
    calendar = local_calendar(
        tmp_path, Booking(1, "Mine", NINE), Booking(2, "National day", NINE, calendar=91)
    )

    assert [event.subject for event in listed(calendar, asked()).events] == ["Mine"]


def test_two_own_calendars_are_left_to_teams(tmp_path: Path) -> None:
    second = calendar_object(95, "Second")

    assert (
        local_calendar(tmp_path, Booking(1, "Mine", NINE), extra=(second,)).listing(asked()) is None
    )


def test_an_event_whose_details_are_missing_is_left_to_teams(tmp_path: Path) -> None:
    calendar = local_calendar(tmp_path, Booking(1, "Budget", NINE, detailed=False))
    event = listed(calendar, asked()).events[0]

    assert calendar.event(event.id) is None


def test_a_people_list_that_cannot_be_read_is_left_to_teams(tmp_path: Path) -> None:
    calendar = local_calendar(tmp_path, Booking(1, "Budget", NINE, counted=5000))
    event = listed(calendar, asked()).events[0]

    assert calendar.event(event.id) is None


@pytest.mark.parametrize("counted", [0, 2])
def test_a_people_list_that_ends_too_early_is_left_to_teams(tmp_path: Path, counted: int) -> None:
    people = [Person(f"P{at}", f"p{at}@example.com") for at in range(5)]
    booking = Booking(1, "Budget", NINE, people=people, counted=counted, response=3)
    calendar = local_calendar(tmp_path, booking)
    event = listed(calendar, asked()).events[0]

    assert calendar.event(event.id) is None
