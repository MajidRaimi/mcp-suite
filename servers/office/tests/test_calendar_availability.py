from __future__ import annotations

from datetime import UTC, datetime

import pytest
from fakes.clock import FakeClock
from fakes.p4_calendar_live import OWNER
from fakes.p8_event_form import ComposeRig, compose_rig

from office_mcp.features.calendar.compose.availability import (
    MAX_SLOTS,
    Availability,
    availability_query,
)
from office_mcp.features.calendar.compose.presence import Presence, presence_of
from office_mcp.features.teams.rail import TeamsApp
from office_mcp.shared.errors import (
    ActionNotVerifiedError,
    ComposeBusyError,
    RecipientNotAllowedError,
    TargetError,
    TargetNotFoundError,
)
from office_mcp.shared.runner import Deadline

ALICE = "alice@example.com"
BOB = "bob@example.com"


def find(
    rig: ComposeRig,
    people: tuple[str, ...] = (ALICE, BOB),
    start: str = "2026-11-17T09:00",
    end: str = "2026-11-17T11:00",
    duration: int = 60,
    seconds: float = 90.0,
) -> Availability:
    query = availability_query(UTC, people, start, end, duration)
    return rig.compose.availability.find(query, Deadline.after(FakeClock(), seconds))


def test_every_slot_says_who_is_free_busy_tentative_or_away() -> None:
    rig = compose_rig()
    rig.desk.busy = {
        ("Alice Example", "2026-11-17 09:30"): "is busy",
        ("Bob Example", "2026-11-17 09:30"): "may be attending another meeting",
        ("Bob Example", "2026-11-17 10:00"): "is out of office",
    }

    slots = find(rig).to_record()["slots"]

    assert [slot["start"][11:16] for slot in slots] == ["09:00", "09:30", "10:00"]
    assert (slots[0]["all_free"], slots[0]["free"]) == (True, [ALICE, BOB])
    assert (slots[1]["busy"], slots[1]["tentative"]) == ([ALICE], [BOB])
    assert (slots[2]["free"], slots[2]["away"]) == ([ALICE], [BOB])
    assert [slot["all_free"] for slot in slots] == [True, False, False]


def test_the_form_is_always_discarded_and_nothing_is_sent() -> None:
    rig = compose_rig()

    find(rig)

    assert rig.desk.committed == []
    assert "scheduler-send" not in rig.desk.pressed
    assert rig.desk.discards == 1
    assert (rig.desk.form, rig.desk.app) == (None, TeamsApp.CHAT)


def test_the_same_hours_are_checked_on_every_day() -> None:
    rig = compose_rig()

    found = find(rig, start="2026-11-17T09:00", end="2026-11-19T10:00", duration=60)

    assert [slot.span.start.isoformat()[:16] for slot in found.slots] == [
        "2026-11-17T09:00",
        "2026-11-18T09:00",
        "2026-11-19T09:00",
    ]


def test_a_grid_that_takes_the_focus_after_a_new_day_does_not_hide_the_status() -> None:
    rig = compose_rig()
    rig.desk.grid_steals_focus = True
    rig.desk.busy = {("Alice Example", "2026-11-18 10:00"): "is out of the office"}

    found = find(rig, start="2026-11-17T09:30", end="2026-11-18T11:00", duration=60)

    away = [slot.span.start.isoformat()[:16] for slot in found.slots if slot.people[0][1] == "away"]
    assert away == ["2026-11-18T10:00"]
    assert all(status != "unknown" for slot in found.slots for _address, status in slot.people)


def test_owner_who_is_busy_makes_the_slot_not_free() -> None:
    rig = compose_rig()
    rig.desk.busy = {(OWNER, "2026-11-17 09:00"): "is busy"}

    record = find(rig, end="2026-11-17T10:00").to_record()

    assert record["slots"][0]["organizer"] == "busy"
    assert record["everyone_free"] == []


def test_person_whose_status_never_loads_is_unknown_and_never_free() -> None:
    rig = compose_rig()
    rig.desk.loading = {"Bob Example"}

    record = find(rig, end="2026-11-17T10:00").to_record()

    assert record["slots"][0]["unknown"] == [BOB]
    assert record["slots"][0]["free"] == [ALICE]
    assert record["everyone_free"] == []


def seconds_for(rig: ComposeRig, end: str = "2026-11-17T17:00") -> tuple[float, Availability]:
    started = rig.clock()
    found = find(rig, end=end, duration=30, seconds=1000.0)
    return rig.clock() - started, found


def test_one_person_who_never_loads_does_not_slow_down_every_slot() -> None:
    quick, _ = seconds_for(compose_rig())
    rig = compose_rig()
    rig.desk.loading = {"Bob Example"}

    slow, found = seconds_for(rig)

    assert len(found.slots) == 16
    assert all(slot.people[1][1] is Presence.UNKNOWN for slot in found.slots)
    assert slow - quick < 20.0


def test_people_who_share_a_name_do_not_slow_down_every_slot() -> None:
    quick, _ = seconds_for(compose_rig())
    rig = compose_rig()
    rig.desk.directory[BOB] = ("Alice Example", BOB)

    slow, _ = seconds_for(rig)

    assert slow - quick < 1.0


def test_wording_nobody_knows_is_accepted_once_it_stays_the_same() -> None:
    quick, _ = seconds_for(compose_rig(), end="2026-11-17T09:30")
    rig = compose_rig()
    rig.desk.busy = {("Bob Example", "2026-11-17 09:00"): "is freediving"}

    slow, found = seconds_for(rig, end="2026-11-17T09:30")

    assert found.slots[0].people[1][1] is Presence.UNKNOWN
    assert slow - quick < 2.0


def test_a_status_that_loads_late_is_read_again_at_the_end() -> None:
    rig = compose_rig()
    rig.desk.loading = {"Bob Example"}
    rig.desk.loads_at = rig.clock() + 8.0
    rig.desk.clock = rig.clock

    _, found = seconds_for(rig, end="2026-11-17T12:00")

    assert all(slot.all_free for slot in found.slots)


def test_the_time_editor_is_left_alone_when_the_date_order_is_certain() -> None:
    rig = compose_rig()

    find(rig)

    assert "when" not in rig.desk.pressed


def test_an_uncertain_date_order_is_proved_in_the_form_first() -> None:
    rig = compose_rig()
    rig.desk.opens_on = datetime(2026, 11, 11, 9, 0, tzinfo=UTC)

    slots = find(rig).slots

    assert "when" in rig.desk.pressed
    assert all(slot.all_free for slot in slots)


def test_wording_nobody_has_seen_before_is_unknown() -> None:
    rig = compose_rig()
    rig.desk.busy = {("Bob Example", "2026-11-17 09:00"): "is freediving"}

    assert find(rig, end="2026-11-17T10:00").to_record()["slots"][0]["unknown"] == [BOB]


def test_people_with_the_same_display_name_are_unknown_with_a_warning() -> None:
    rig = compose_rig()
    rig.desk.directory[BOB] = ("Alice Example", BOB)

    record = find(rig, end="2026-11-17T10:00").to_record()

    assert record["slots"][0]["unknown"] == [ALICE, BOB]
    assert "share a display name" in record["warnings"][0]


def test_running_out_of_time_reports_the_rest_as_not_checked() -> None:
    rig = compose_rig()

    record = find(rig, seconds=5.0).to_record()

    assert record["slots"] == []
    assert record["truncated"] is True
    assert "were not checked" in record["warnings"][0]
    assert rig.desk.form is None


def test_a_draft_that_new_event_brings_back_is_left_open() -> None:
    rig = compose_rig()
    rig.desk.draft_title = "Something private"

    with pytest.raises(ComposeBusyError, match="left open"):
        find(rig)

    assert rig.desk.form is not None
    assert rig.desk.discards == 0


def test_unknown_address_is_refused_and_the_form_discarded() -> None:
    rig = compose_rig()

    with pytest.raises(TargetNotFoundError):
        find(rig, people=("nobody@example.com",))

    assert (rig.desk.form, rig.desk.committed) == (None, [])


def test_people_who_cannot_be_read_back_are_refused() -> None:
    rig = compose_rig()
    rig.desk.copied_text = ""

    with pytest.raises(ActionNotVerifiedError):
        find(rig)

    assert rig.desk.form is None


def test_allowlist_is_checked_before_teams_is_touched() -> None:
    rig = compose_rig(allowlist=ALICE)

    with pytest.raises(RecipientNotAllowedError):
        find(rig)

    assert rig.desk.snapshots == 0


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("Alice Example is free.", Presence.FREE),
        ("Bob Example is busy. Alice Example is free.", Presence.FREE),
        ("Alice Example is free. Alice Example is busy.", Presence.UNKNOWN),
        ("Status for Alice Example is being loaded. Alice Example is free.", Presence.UNKNOWN),
        ("Mary Alice Example is free.", Presence.UNKNOWN),
        ("Alice Example is free until noon.", Presence.UNKNOWN),
        ("", Presence.UNKNOWN),
    ],
)
def test_presence_needs_exactly_one_known_sentence(text: str, expected: Presence) -> None:
    assert presence_of("Alice Example", text) is expected


def test_whole_days_use_working_hours_and_long_questions_are_cut() -> None:
    query = availability_query(UTC, [ALICE], "2026-11-16", "2026-11-27", 30)

    assert query.slots[0].start.isoformat() == "2026-11-16T09:00:00+00:00"
    assert len(query.slots) == MAX_SLOTS
    assert query.truncated is True


@pytest.mark.parametrize(
    ("people", "start", "end", "duration", "message"),
    [
        ([], "2026-11-16", "2026-11-17", 30, "1 to 20"),
        ([ALICE, ALICE], "2026-11-16", "2026-11-17", 30, "once"),
        ([ALICE], "2026-11-17", "2026-11-16", 30, "end must be after start"),
        ([ALICE], "2026-11-16", "2026-12-16", 30, "at most 14 days"),
        ([ALICE], "2026-11-16T14:00", "2026-11-17T09:00", 30, "hours to check on each day"),
        ([ALICE], "2026-11-16T09:00", "2026-11-16T09:15", 30, "no slot"),
        ([ALICE], "2026-11-16", "2026-11-17", 2, "duration_minutes"),
    ],
)
def test_question_validation(
    people: list[str], start: str, end: str, duration: int, message: str
) -> None:
    with pytest.raises(TargetError, match=message):
        availability_query(UTC, people, start, end, duration)
