from __future__ import annotations

from dataclasses import replace
from datetime import date
from typing import Any

import pytest
from fakes.clock import FakeClock
from fakes.p4_calendar_live import (
    JOIN_LINK,
    OWNER,
    Invitee,
    LiveDesk,
    LiveEvent,
    invitation,
    live_rig,
    own_appointment,
    paragraph,
)

from office_mcp.features.calendar.ax import AxCalendar
from office_mcp.features.calendar.forms import OpenWorkError, refuse_typed_work
from office_mcp.features.calendar.links import meeting_url
from office_mcp.features.calendar.models import MAX_NOTES
from office_mcp.features.teams.rail import TeamsApp
from office_mcp.shared.errors import ActionNotVerifiedError, ComposeBusyError
from office_mcp.shared.node import Node
from office_mcp.shared.runner import Deadline
from office_mcp.shared.scope import ScopeOptions

MONDAY = date(2026, 11, 16)
SERIES = "Occurs every Monday from 10:00 to 10:30 effective Mon 11/02/2026 until Wed 03/31/2027"
NEVER = {"accept", "decline", "follow", "join", "chat", "page-accept", "email", "meet-now"}


def deadline() -> Deadline:
    return Deadline.after(FakeClock(), 120.0)


def details(desk: LiveDesk, notes_offset: int = 0, attendees_offset: int = 0) -> dict[str, Any]:
    service = live_rig(desk).service
    listed = service.events("2026-11-16", 1, True, 10, deadline())
    return service.event(listed[0].id, deadline()).to_record(notes_offset, attendees_offset)


def weekly() -> LiveEvent:
    return LiveEvent(
        "Weekly sync",
        MONDAY,
        recurring=True,
        series=SERIES,
        label=(
            "Weekly sync, 10:00 to 10:30, Monday, November 16, 2026, Microsoft Teams Meeting, "
            "By Jane Doe, Tentative, Recurring event"
        ),
        invitees=(
            Invitee("Alice Example", "Accepted"),
            Invitee("Bob Sample", "Tentative", required=False),
            Invitee("Carol Test", "Declined"),
            *(Invitee(f"Guest {number:02d}") for number in range(9)),
        ),
        body=(
            paragraph("Dear team,"),
            paragraph("Please bring ", "your numbers."),
        ),
    )


def test_a_recurring_invitation_is_read_from_its_page() -> None:
    desk = LiveDesk([weekly()])

    record = details(desk)

    assert record["organizer"] == "Jane Doe"
    assert record["is_organizer"] is False
    assert record["my_response"] == "not_responded"
    assert record["recurrence"] == SERIES
    assert record["time_text"] == "Mon 11/16/2026 10:00 - 10:30"
    assert record["notes"] == "Dear team,\nPlease bring your numbers."
    assert record["join_url"] == JOIN_LINK
    assert record["online_meeting"] is True
    assert record["location"] == "Microsoft Teams Meeting"
    assert record["warnings"] == []


def test_a_card_time_nobody_can_parse_is_still_read_and_shown() -> None:
    event = weekly()
    event.odd_time = "Tomorrow at 10:00"

    assert details(LiveDesk([event]))["time_text"] == "Tomorrow at 10:00"


def test_details_of_another_event_are_never_returned() -> None:
    desk = LiveDesk([weekly(), invitation("Budget talk", MONDAY)], opens_instead=0)

    with pytest.raises(ActionNotVerifiedError, match="another event"):
        details(desk)


def test_attendees_outside_the_visible_rows_are_scrolled_in_with_their_answers() -> None:
    record = details(LiveDesk([weekly()]))

    assert record["responses"] == {
        "invited": 12,
        "accepted": 1,
        "tentative": 1,
        "declined": 1,
        "not_responded": 9,
    }
    assert record["attendees_total"] == len(record["attendees"]) == 12
    assert record["attendees_complete"] is True
    assert record["attendees"][1] == {
        "name": "Bob Sample",
        "response": "tentative",
        "required": False,
    }
    assert {person["response"] for person in record["attendees"][3:]} == {"not_responded"}


def test_reading_an_event_presses_nothing_that_answers_or_joins() -> None:
    desk = LiveDesk([weekly()])

    details(desk)

    assert NEVER.isdisjoint(desk.pressed)
    assert desk.page_for is None
    assert desk.peek_for is None
    assert desk.app is TeamsApp.CHAT


@pytest.mark.parametrize(
    ("shown", "expected"),
    [
        ('You responded "Accept"', "accepted"),
        ('You responded "Tentative"', "tentative"),
        ('You responded "Decline"', "declined"),
        ("You didn\u2019t respond", "not_responded"),
    ],
)
def test_the_own_response_comes_from_the_tracking_pane(shown: str, expected: str) -> None:
    event = weekly()
    event.answered = shown

    assert details(LiveDesk([event]))["my_response"] == expected


def test_an_own_meeting_is_marked_as_organized_by_the_owner() -> None:
    event = invitation("Kickoff", MONDAY)
    event.organizer = OWNER
    event.label = event.label.replace("By Jane Doe", f"By {OWNER}")

    record = details(LiveDesk([event]))

    assert record["is_organizer"] is True
    assert record["my_response"] == "organizer"


def test_an_own_appointment_without_people() -> None:
    record = details(LiveDesk([own_appointment("Lunch", MONDAY)]))

    assert record["is_organizer"] is True
    assert record["join_url"] is None
    assert record["online_meeting"] is False


def test_the_card_is_used_with_a_warning_when_the_page_does_not_open() -> None:
    desk = LiveDesk([weekly()], page_opens=False)

    record = details(desk)

    assert record["organizer"] == "Jane Doe"
    assert record["attendees_complete"] is False
    assert "full event page could not be read" in record["warnings"][0]
    assert desk.peek_for is None


def test_long_notes_are_read_in_marked_pieces() -> None:
    event = weekly()
    event.body = (paragraph("word " * 5000),)

    first = details(LiveDesk([event]))
    rest = details(LiveDesk([event]), first["notes_next_offset"])

    assert len(first["notes"]) == first["notes_next_offset"] == MAX_NOTES
    assert first["notes_truncated"] is True
    assert (rest["notes_truncated"], rest["notes_next_offset"]) == (False, None)
    assert first["notes"] + rest["notes"] == ("word " * 5000).strip()


def test_a_table_in_the_notes_is_read_once_row_by_row() -> None:
    event = weekly()
    cells = (
        Node(role="AXCell", children=(paragraph("Topic"),)),
        Node(role="AXCell", children=(paragraph("Owner"),)),
    )
    event.body = (
        Node(
            role="AXTable",
            children=(
                Node(role="AXRow", children=cells),
                Node(role="AXColumn", children=cells[:1]),
                Node(role="AXColumn", children=cells[1:]),
            ),
        ),
    )

    assert details(LiveDesk([event]))["notes"] == "Topic | Owner"


@pytest.mark.parametrize(("subject", "invited"), [("Offsite plan", ""), ("", "Bob Sample")])
def test_an_unsaved_event_form_is_reported_and_left_alone(subject: str, invited: str) -> None:
    desk = LiveDesk(
        [weekly()], app=TeamsApp.CALENDAR, typed_subject=subject, invited_on_form=invited
    )
    service = live_rig(desk).service

    with pytest.raises(OpenWorkError, match="unsaved event form") as caught:
        service.events("2026-11-16", 1, False, 10, deadline())

    assert isinstance(caught.value, ComposeBusyError)
    assert "Offsite plan" not in str(caught.value)
    assert desk.typed_subject == subject
    assert desk.keys == []
    assert desk.pressed == []


def test_an_empty_event_form_is_closed_before_reading() -> None:
    desk = LiveDesk([weekly()], app=TeamsApp.CALENDAR, typed_subject="")
    service = live_rig(desk).service

    listed = service.events("2026-11-16", 1, False, 10, deadline())

    assert [event.subject for event in listed] == ["Weekly sync"]
    assert desk.typed_subject is None


def test_an_own_page_opened_for_reading_is_closed_even_with_a_save_button() -> None:
    desk = LiveDesk([own_appointment("Lunch", MONDAY)], commit_label="Save")

    record = details(desk)

    assert record["warnings"] == []
    assert desk.page_for is None
    assert desk.app is TeamsApp.CHAT


def test_an_open_question_is_reported_and_left_alone() -> None:
    desk = LiveDesk([weekly()], app=TeamsApp.CALENDAR, open_question="Discard event")
    service = live_rig(desk).service

    with pytest.raises(OpenWorkError, match="Discard event"):
        service.events("2026-11-16", 1, False, 10, deadline())

    assert desk.open_question == "Discard event"
    assert desk.keys == []


def test_a_typed_reply_on_a_card_is_reported_and_left_alone() -> None:
    desk = LiveDesk([weekly()], app=TeamsApp.CALENDAR, peek_for=0, message="Running late")
    service = live_rig(desk).service

    with pytest.raises(OpenWorkError, match="typed reply"):
        service.events("2026-11-16", 1, False, 10, deadline())

    assert desk.peek_for == 0
    assert desk.message == "Running late"
    assert desk.keys == []


def test_a_page_with_unsaved_changes_is_reported_and_stays_open() -> None:
    desk = LiveDesk([weekly()], app=TeamsApp.CALENDAR, page_for=0, page_has_changes=True)
    service = live_rig(desk).service

    with pytest.raises(OpenWorkError, match="unsaved changes"):
        service.events("2026-11-16", 1, False, 10, deadline())

    assert desk.page_for == 0
    assert desk.open_question == ""
    assert desk.pressed == []


def test_attendees_in_groups_below_the_visible_rows_are_found() -> None:
    event = weekly()
    event.invitees = (
        *(Invitee(f"Guest {number:02d}", "Accepted") for number in range(8)),
        Invitee("Doe, Dana", "Declined"),
        Invitee("Erin Sample"),
    )

    record = details(LiveDesk([event]))

    assert record["attendees_total"] == 10
    assert record["attendees_complete"] is True
    assert record["attendees"][8]["name"] == "Doe, Dana"
    assert record["responses"]["not_responded"] == 1


def test_attendees_that_cannot_be_scrolled_in_are_listed_as_unknown() -> None:
    record = details(LiveDesk([weekly()], rows_scroll=False))

    assert record["attendees_complete"] is False
    assert record["attendees_total"] == len(record["attendees"]) == 12
    assert record["attendees"][-1] == {
        "name": "Guest 08",
        "response": "unknown",
        "required": None,
    }


def test_a_very_long_attendee_list_is_paged() -> None:
    event = weekly()
    event.invitees = tuple(Invitee(f"Guest {number:03d}") for number in range(170))

    first = details(LiveDesk([event]))
    rest = details(LiveDesk([event]), attendees_offset=first["attendees_next_offset"])

    assert (len(first["attendees"]), first["attendees_truncated"]) == (150, True)
    assert (len(rest["attendees"]), rest["attendees_truncated"]) == (20, False)
    assert first["attendees_total"] == rest["attendees_total"] == 170


@pytest.mark.parametrize("commit", ["Save", "Send", "Send update"])
def test_an_edited_meeting_is_reported_without_a_key_press(commit: str) -> None:
    desk = LiveDesk(
        [own_appointment("Lunch", MONDAY)],
        app=TeamsApp.CALENDAR,
        page_for=0,
        page_has_changes=True,
        commit_label=commit,
    )
    service = live_rig(desk).service

    with pytest.raises(OpenWorkError, match="unsaved event form"):
        service.events("2026-11-16", 1, False, 10, deadline())

    assert desk.page_for == 0
    assert desk.keys == []


def test_closing_cards_never_sends_escape_to_an_open_event_page() -> None:
    desk = LiveDesk([weekly()], app=TeamsApp.CALENDAR, page_for=0)
    rig = live_rig(desk)
    gateway = AxCalendar(desk, rig.text, rig.driver.waiter)

    assert gateway.close_popups() == 0
    assert desk.page_for == 0
    assert desk.keys == []
    assert desk.close_calls == 0


def test_a_leftover_event_page_is_closed_before_reading() -> None:
    desk = LiveDesk([weekly()], app=TeamsApp.CALENDAR, page_for=0)
    service = live_rig(desk).service

    listed = service.events("2026-11-16", 1, False, 10, deadline())

    assert [event.subject for event in listed] == ["Weekly sync"]
    assert desk.page_for is None


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        (JOIN_LINK, JOIN_LINK),
        (
            "Join: https://example.zoom.us/j/123456?pwd=abc now",
            "https://example.zoom.us/j/123456?pwd=abc",
        ),
        ("https://meet.google.com/abc-defg-hij", "https://meet.google.com/abc-defg-hij"),
        (
            "https://eur01.safelinks.protection.outlook.com/?url="
            "https%3A%2F%2Fexample.webex.com%2Fmeet%2Falice&data=05",
            "https://example.webex.com/meet/alice",
        ),
        ("https://example.com/meet/alice", ""),
        ("https://aka.ms/JoinTeamsMeeting", ""),
    ],
)
def test_meeting_links(text: str, expected: str) -> None:
    assert meeting_url([text]) == expected


@pytest.mark.parametrize(
    ("desk", "refused"),
    [
        (LiveDesk([weekly()], app=TeamsApp.CALENDAR, typed_subject="Offsite plan"), True),
        (LiveDesk([weekly()], app=TeamsApp.CALENDAR, typed_subject=""), False),
        (LiveDesk([weekly()], app=TeamsApp.CALENDAR, open_question="Discard event"), True),
        (LiveDesk([weekly()], app=TeamsApp.CALENDAR, open_question="What is new"), False),
        (LiveDesk([weekly()], app=TeamsApp.CALENDAR), False),
        (LiveDesk([weekly()], app=TeamsApp.CHAT, typed_subject="Offsite plan"), False),
    ],
)
def test_other_teams_tools_stop_only_for_typed_work(desk: LiveDesk, refused: bool) -> None:
    root = desk.snapshot()

    if refused:
        with pytest.raises(OpenWorkError):
            refuse_typed_work(root)
    else:
        refuse_typed_work(root)


def test_a_teams_tool_leaves_a_typed_event_form_open() -> None:
    desk = LiveDesk([weekly()], app=TeamsApp.CALENDAR, typed_subject="Offsite plan")
    driver = replace(live_rig(desk).driver, refuse_unfinished=refuse_typed_work)

    with (
        pytest.raises(OpenWorkError, match="unsaved event form"),
        driver.scope(ScopeOptions(foreground=False, restore_view=False)),
    ):
        pass

    assert desk.typed_subject == "Offsite plan"
    assert desk.close_calls == 0
    assert desk.keys == []
