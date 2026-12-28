from __future__ import annotations

import re
from datetime import UTC, date, datetime, timedelta, timezone

import pytest

from office_mcp.features.calendar.locations import event_day
from office_mcp.features.calendar.models import DateRange
from office_mcp.features.calendar.parse import (
    build_event,
    event_id,
    is_titled,
    parse_event_title,
    parse_range_label,
    parse_shown_label,
    parse_view_label,
)

UTC_PLUS_THREE = timezone(timedelta(hours=3))
MEETING = (
    "Project Atlas budget, 10:00 to 10:30, Monday, November 16, 2026, "
    "Microsoft Teams Meeting, By Jane Doe, Busy"
)


@pytest.mark.parametrize(
    ("title", "subject", "location", "organizer", "show_as", "recurring", "canceled"),
    [
        (
            MEETING,
            "Project Atlas budget",
            "Microsoft Teams Meeting",
            "Jane Doe",
            "busy",
            False,
            False,
        ),
        (
            "Weekly sync, 09:00 to 09:30, Tuesday, November 17, 2026, By Omar Haddad, Tentative",
            "Weekly sync",
            "",
            "Omar Haddad",
            "tentative",
            False,
            False,
        ),
        (
            "Standup, 08:30 to 08:45, Wednesday, November 18, 2026, Room 4, By Alex Example, "
            "Free, Recurring event",
            "Standup",
            "Room 4",
            "Alex Example",
            "free",
            True,
            False,
        ),
        (
            "Canceled: Vendor call, 13:00 to 14:00, Thursday, November 19, 2026, "
            "Microsoft Teams Meeting, By Jane Doe, Free",
            "Vendor call",
            "Microsoft Teams Meeting",
            "Jane Doe",
            "free",
            False,
            True,
        ),
        (
            "Review, plan, and ship, 15:00 to 16:00, Friday, November 20, 2026, "
            "Building 2, Floor 3, By Doe, Jane, Away",
            "Review, plan, and ship",
            "Building 2, Floor 3",
            "Doe, Jane",
            "out_of_office",
            False,
            False,
        ),
    ],
)
def test_title_parser_table(
    title: str,
    subject: str,
    location: str,
    organizer: str,
    show_as: str,
    recurring: bool,
    canceled: bool,
) -> None:
    parsed = parse_event_title(title)

    assert parsed is not None
    assert (parsed.subject, parsed.location, parsed.organizer) == (subject, location, organizer)
    assert (parsed.show_as, parsed.recurring, parsed.canceled) == (show_as, recurring, canceled)


def test_all_day_event_spans_the_whole_day() -> None:
    title = "Offsite, all day event, Saturday, November 21, 2026, By Jane Doe, Free"

    event = build_event(title, UTC)

    assert event is not None
    assert event.all_day is True
    assert event.to_record()["start"] == "2026-11-21"
    assert event.to_record()["end"] == "2026-11-22"


def test_times_carry_the_zone_offset_and_overnight_end_moves_to_next_day() -> None:
    title = "Release window, 23:00 to 01:00, Sunday, November 15, 2026, By Jane Doe, Busy"

    event = build_event(title, UTC_PLUS_THREE)

    assert event is not None
    assert event.start == datetime(2026, 11, 15, 23, 0, tzinfo=UTC_PLUS_THREE)
    assert event.end_text() == "2026-11-16T01:00:00+03:00"


def test_twelve_hour_times_with_narrow_spaces() -> None:
    title = "Lunch, 12:30\u202fPM to 1:15\u202fPM, Monday, November 16, 2026, By Jane Doe, Busy"

    event = build_event(title, UTC)

    assert event is not None
    assert (event.start.hour, event.start.minute, event.end.hour) == (12, 30, 13)


def test_online_meeting_follows_the_location() -> None:
    event = build_event(MEETING, UTC)

    assert event is not None
    assert event.online_meeting is True
    assert event.day == date(2026, 11, 16)


@pytest.mark.parametrize(
    "label",
    [
        "Go to today",
        "15, November, 2026",
        "Change the view of your calendar, button. Work week selected",
        "Project Atlas budget, 10:00, Monday",
    ],
)
def test_non_event_labels_do_not_parse(label: str) -> None:
    assert parse_event_title(label) is None


def test_id_names_the_day_and_depends_on_subject_times_organizer_and_state() -> None:
    first = build_event(MEETING, UTC)
    moved = build_event(MEETING.replace("10:00 to", "11:00 to"), UTC)
    longer = build_event(MEETING.replace("to 10:30", "to 11:30"), UTC)
    canceled = build_event("Canceled: " + MEETING, UTC)

    assert first is not None and moved is not None and longer is not None and canceled is not None
    assert first.id == event_id(
        "Project Atlas budget", first.start_text(), first.end_text(), "Jane Doe"
    )
    assert re.fullmatch(r"20261116-[0-9a-f]{12}", first.id)
    assert len({first.id, moved.id, longer.id, canceled.id}) == 4


def test_a_reference_finds_the_same_occurrence_again() -> None:
    event = build_event(MEETING, UTC)
    again = build_event(MEETING.replace("Busy", "Tentative"), UTC)
    next_week = build_event(MEETING.replace("November 16", "November 23"), UTC)

    assert event is not None and again is not None and next_week is not None
    assert event.reference.matches(again)
    assert event.id == event.reference.id == again.id
    assert not event.reference.matches(next_week)
    assert event_day(event.id) == date(2026, 11, 16)
    assert event_day("0123456789ab") is None


@pytest.mark.parametrize(
    ("label", "expected"),
    [
        ("November 15\u201321, 2026", DateRange(date(2026, 11, 15), date(2026, 11, 21))),
        ("November 29 \u2013 December 5, 2026", DateRange(date(2026, 11, 29), date(2026, 12, 5))),
        (
            "December 27, 2026 \u2013 January 2, 2027",
            DateRange(date(2026, 12, 27), date(2027, 1, 2)),
        ),
        ("Dec 27 - Jan 2, 2027", DateRange(date(2026, 12, 27), date(2027, 1, 2))),
        ("Nov 16-20, 2026", DateRange(date(2026, 11, 16), date(2026, 11, 20))),
    ],
)
def test_range_labels(label: str, expected: DateRange) -> None:
    assert parse_range_label(label) == expected


def test_range_label_rejects_plain_text() -> None:
    assert parse_range_label("Go to next week") is None


def test_view_label() -> None:
    label = "Change the view of your calendar, button. Work week selected"

    assert parse_view_label(label) == "work week"
    assert parse_view_label("Change the view of your calendar") is None


@pytest.mark.parametrize(
    ("label", "expected"),
    [
        (
            "December 27, 2026 \u2013 January 02, 2027, Jump to a specific date or date range.",
            DateRange(date(2026, 12, 27), date(2027, 1, 2)),
        ),
        (
            "September 27 \u2013 October 03, 2026, Jump to a specific date or date range.",
            DateRange(date(2026, 9, 27), date(2026, 10, 3)),
        ),
        (
            "December 28, 2026, Jump to a specific date or date range.",
            DateRange(date(2026, 12, 28), date(2026, 12, 28)),
        ),
        (
            "February 2028, Jump to a specific date or date range.",
            DateRange(date(2028, 2, 1), date(2028, 2, 29)),
        ),
    ],
)
def test_the_shown_range_reads_every_view(label: str, expected: DateRange) -> None:
    assert parse_shown_label(label) == expected


def test_a_recurring_exception_with_a_category_keeps_its_fields() -> None:
    parsed = parse_event_title(
        "Team sync, part 2 , 11:30 to 12:00, Monday, December 28, 2026, Room 4, North Tower, "
        "By Alice Example, Tentative, Exception to recurring event, Categorized as Purple category"
    )

    assert parsed is not None
    assert parsed.subject == "Team sync, part 2"
    assert parsed.location == "Room 4, North Tower"
    assert parsed.organizer == "Alice Example"
    assert parsed.show_as == "tentative"
    assert parsed.recurring is True


def test_an_own_appointment_has_no_organizer() -> None:
    parsed = parse_event_title("Lunch, 12:00 to 13:00, Monday, December 28, 2026, Busy")

    assert parsed is not None
    assert (parsed.subject, parsed.organizer, parsed.show_as) == ("Lunch", "", "busy")


def test_an_event_over_several_days_and_a_year_end() -> None:
    event = build_event(
        "Training class, 13:00 Tuesday, December 29, 2026 to 17:00 Saturday, January 02, 2027, "
        "By Alice Example, Tentative",
        UTC,
    )

    assert event is not None
    assert event.start_text() == "2026-12-29T13:00:00+00:00"
    assert event.end_text() == "2027-01-02T17:00:00+00:00"
    assert (event.day, event.last_day) == (date(2026, 12, 29), date(2027, 1, 2))
    assert event.all_day is False


def test_midnight_to_midnight_is_an_all_day_event_with_an_exclusive_end() -> None:
    event = build_event(
        "Public holiday, 00:00 Sunday, November 08, 2026 to 00:00 Tuesday, November 10, 2026, Free",
        UTC,
    )

    assert event is not None
    assert event.all_day is True
    assert (event.start_text(), event.end_text()) == ("2026-11-08", "2026-11-10")
    assert event.last_day == date(2026, 11, 9)


def test_a_bare_time_slot_is_not_an_event() -> None:
    assert parse_event_title("03:00 to 04:00, Monday, December 28, 2026") is None


def test_an_event_without_a_subject_is_still_an_event() -> None:
    parsed = parse_event_title("03:00 to 04:00, Monday, December 28, 2026, Busy")

    assert parsed is not None
    assert (parsed.subject, parsed.show_as) == ("", "busy")


@pytest.mark.parametrize(
    ("label", "subject"),
    [
        (
            "Professional icon, Budget talk, 10:00 to 10:30, Thursday, January 14, 2027",
            "Budget talk",
        ),
        ("Professional icon, Offsite, all day event, Monday, January 11, 2027, Free", "Offsite"),
        ("New icon review, 10:00 to 10:30, Thursday, January 14, 2027, Busy", "New icon review"),
        (
            "Fix the icon, then ship, 10:00 to 10:30, Thursday, January 14, 2027, Busy",
            "Fix the icon, then ship",
        ),
        (
            "New app icon, review, 10:00 to 10:30, Thursday, January 14, 2027, Busy",
            "New app icon, review",
        ),
    ],
)
def test_the_icon_that_outlook_adds_is_not_part_of_the_subject(label: str, subject: str) -> None:
    title = parse_event_title(label)

    assert title is not None
    assert title.subject == subject


@pytest.mark.parametrize(
    ("shown", "wanted", "same"),
    [
        ("Budget talk", "Budget talk", True),
        ("Budget talk", "Professional icon, Budget talk", True),
        ("Airplane icon, Budget talk", "Budget talk", True),
        ("Fix the icon, then ship", "Fix the icon, then ship", True),
        ("Budget talk", "Fix the icon, then ship", False),
    ],
)
def test_a_title_is_found_with_and_without_an_icon(shown: str, wanted: str, same: bool) -> None:
    assert is_titled(shown, wanted) is same


@pytest.mark.parametrize(
    "label",
    [
        "11:00 to 12:00, Monday, December 28, 2026, 2 events, 1 free, 1 tentative",
        "17:00 to 18:00, Tuesday, December 29, 2026, 1 event, 1 busy",
        "17:00 to 18:00, Tuesday, December 29, 2026, 0 events",
        "17:00 to 18:00, Tuesday, December 29, 2026, No events",
    ],
)
def test_the_summary_of_a_time_slot_is_not_an_event(label: str) -> None:
    assert parse_event_title(label) is None


def test_an_event_named_like_a_slot_summary_is_still_an_event() -> None:
    parsed = parse_event_title("2 events, 11:00 to 12:00, Monday, December 28, 2026, Busy")

    assert parsed is not None
    assert parsed.subject == "2 events"
