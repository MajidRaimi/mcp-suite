from __future__ import annotations

from collections.abc import Callable
from datetime import UTC
from typing import TypedDict, Unpack

import pytest
from fakes.clock import FakeClock
from fakes.guard import RecordingGuard
from fakes.p4_calendar_live import OWNER, LiveEvent
from fakes.p8_event_form import ComposeRig, compose_rig

from office_mcp.features.calendar.compose.requests import event_plan
from office_mcp.features.calendar.forms import OpenWorkError
from office_mcp.features.calendar.parse import build_event
from office_mcp.features.teams.rail import TeamsApp
from office_mcp.shared.drafts import Channel, Draft, Review, Severity, Violation
from office_mcp.shared.errors import (
    ActionNotVerifiedError,
    ComposeBusyError,
    DuplicateSendError,
    OfficeError,
    PersonaViolationError,
    RecipientNotAllowedError,
    SendRefusedError,
    TargetError,
    TargetNotFoundError,
    TextEntryError,
    UiTimeoutError,
)
from office_mcp.shared.runner import Deadline

START = "2026-11-17T14:00"
END = "2026-11-17T14:45"


class Fields(TypedDict, total=False):
    subject: str
    start: str
    end: str
    attendees: list[str]
    optional_attendees: list[str]
    location: str
    teams_meeting: bool
    body: str
    all_day: bool
    show_as: str
    reminder_minutes: int
    private: bool
    dry_run: bool


def create(
    rig: ComposeRig,
    seconds: float = 90.0,
    clock: Callable[[], float] | None = None,
    **fields: Unpack[Fields],
) -> dict[str, object]:
    basics: Fields = {"subject": "Atlas kickoff", "start": START, "end": END}
    basics.update(fields)
    plan = event_plan(UTC, **basics)
    deadline = Deadline.after(clock or FakeClock(), seconds)
    return rig.compose.writer.create(plan, deadline).to_record()


def assert_left_clean(rig: ComposeRig) -> None:
    assert rig.desk.form is None
    assert rig.desk.stage == "grid"
    assert rig.desk.app is TeamsApp.CHAT
    assert rig.desk.mistakes == []


def assert_nothing_sent(rig: ComposeRig) -> None:
    assert rig.desk.committed == []
    assert_left_clean(rig)


def form_of(record: dict[str, object]) -> dict[str, object]:
    form = record["form"]
    assert isinstance(form, dict)
    return form


def test_event_with_attendees_is_read_back_sent_once_and_found_in_the_calendar() -> None:
    rig = compose_rig()

    record = create(
        rig,
        attendees=["alice@example.com", "bob@example.com"],
        optional_attendees=["carol@contoso.com"],
        location="Room Seven",
        body="Hello,\n\nfirst line\nsecond line",
        show_as="tentative",
        reminder_minutes=30,
        private=True,
    )

    assert record["status"] == "created"
    assert record["ok"] is True
    assert record["notified"] == ["alice@example.com", "bob@example.com", "carol@contoso.com"]
    assert rig.desk.committed == ["Send"]
    assert form_of(record) == {
        "subject": "Atlas kickoff",
        "start": "2026-11-17T14:00:00+00:00",
        "end": "2026-11-17T14:45:00+00:00",
        "all_day": False,
        "required": [
            {"name": "Alice Example", "address": "alice@example.com"},
            {"name": "Bob Example", "address": "bob@example.com"},
        ],
        "optional": [{"name": "Carol Contoso", "address": "carol@contoso.com"}],
        "location": "Room Seven",
        "teams_meeting": True,
        "body": "Hello,\n\nfirst line\nsecond line",
        "show_as": "tentative",
        "reminder_minutes": 30,
        "private": True,
        "final_button": "Send",
    }
    assert str(record["event"]).startswith("20261117-")
    assert_left_clean(rig)


def test_event_without_attendees_uses_save_and_notifies_nobody() -> None:
    rig = compose_rig()

    record = create(rig)

    assert record["status"] == "created"
    assert record["notified"] == []
    assert rig.desk.committed == ["Save"]
    assert form_of(record)["teams_meeting"] is False


def test_dry_run_reads_the_whole_form_back_and_discards_it() -> None:
    rig = compose_rig()

    record = create(rig, attendees=["alice@example.com"], dry_run=True)

    assert record["status"] == "dry_run"
    assert record["event"] is None
    assert record["notified"] == []
    assert form_of(record)["final_button"] == "Send"
    assert rig.desk.discards == 1
    assert_nothing_sent(rig)


@pytest.mark.parametrize("order", ["month_first", "day_first"])
@pytest.mark.parametrize("twelve_hour", [False, True])
def test_dates_and_times_follow_the_shape_the_form_shows(order: str, twelve_hour: bool) -> None:
    rig = compose_rig()
    rig.desk.order, rig.desk.twelve_hour = order, twelve_hour

    record = create(rig, start="2026-11-05T00:15", end="2026-11-05T12:30", dry_run=True)

    assert form_of(record)["start"] == "2026-11-05T00:15:00+00:00"
    assert form_of(record)["end"] == "2026-11-05T12:30:00+00:00"


def test_event_over_midnight_sets_the_end_date() -> None:
    rig = compose_rig()

    record = create(
        rig, subject="Release, part 1", start="2026-11-17T23:15", end="2026-11-18T01:00"
    )

    assert record["status"] == "created"
    assert form_of(record)["end"] == "2026-11-18T01:00:00+00:00"


def test_all_day_event_takes_the_last_day_and_keeps_the_chosen_options() -> None:
    rig = compose_rig()

    record = create(
        rig,
        start="2026-11-17",
        end="2026-11-18",
        all_day=True,
        show_as="busy",
        reminder_minutes=-1,
        dry_run=True,
    )

    form = form_of(record)
    assert (form["start"], form["end"], form["all_day"]) == ("2026-11-17", "2026-11-18", True)
    assert (form["show_as"], form["reminder_minutes"]) == ("busy", -1)


def test_saved_all_day_event_is_found_in_the_calendar() -> None:
    rig = compose_rig()

    assert create(rig, start="2026-11-17", end="2026-11-18", all_day=True)["status"] == "created"


def test_teams_meeting_can_be_left_out_of_an_invitation() -> None:
    rig = compose_rig()

    record = create(rig, attendees=["alice@example.com"], teams_meeting=False)

    assert form_of(record)["teams_meeting"] is False
    assert record["status"] == "created"
    assert record["join_url"] is None
    assert "without a Teams link" in str(record["warnings"])


def test_the_returned_id_is_the_one_teams_shows_once_it_names_the_organizer() -> None:
    rig = compose_rig()
    rig.desk.names_organizer_late = True

    record = create(rig, attendees=["alice@example.com"])
    event = rig.desk.events[0]
    assert isinstance(event, LiveEvent)
    early = build_event(event.title(), UTC)
    event.label = event.label.replace(", Busy", f", By {OWNER}, Busy")
    settled = build_event(event.title(), UTC)

    assert early is not None and settled is not None
    assert early.id != settled.id == record["event"]


def test_a_lost_attendee_is_reported_even_when_the_next_look_fails() -> None:
    rig = compose_rig()
    rig.desk.saved_people = ("alice@example.com",)
    rig.desk.opens_before_link, rig.desk.fails_from_look = 1_000, 2

    record = create(rig, attendees=["alice@example.com", "bob@example.com"])

    assert record["status"] == "unconfirmed"
    assert "bob@example.com" in str(record["detail"])
    assert record["event"] is not None


def test_an_invitation_is_a_teams_meeting_by_default_and_returns_the_join_link() -> None:
    rig = compose_rig()

    record = create(rig, attendees=["alice@example.com"])

    assert record["status"] == "created"
    assert form_of(record)["teams_meeting"] is True
    assert record["join_url"] == "https://teams.microsoft.com/meet/1234567890"
    assert record["warnings"] == []


def test_allowlist_is_checked_before_teams_is_touched() -> None:
    rig = compose_rig(allowlist="alice@example.com")

    with pytest.raises(RecipientNotAllowedError):
        create(rig, attendees=["alice@example.com"], optional_attendees=["bob@example.com"])

    assert rig.desk.snapshots == 0


def test_persona_is_checked_before_teams_is_touched() -> None:
    violation = Violation("characters", "forbidden character", Severity.ERROR)
    blocked = Review(Draft(Channel.RSVP, "x"), (violation,), (), "test")
    rig = compose_rig(guard=RecordingGuard([blocked]))

    with pytest.raises(PersonaViolationError):
        create(rig, body="Hello")

    assert rig.guard.reviewed[0].subject == "Atlas kickoff"
    assert rig.guard.reviewed[0].channel is Channel.RSVP
    assert rig.desk.snapshots == 0


def test_address_teams_does_not_know_is_refused() -> None:
    rig = compose_rig()

    with pytest.raises(TargetNotFoundError, match="nobody was added"):
        create(rig, attendees=["nobody@example.com"])

    assert_nothing_sent(rig)


def test_address_with_several_matches_is_refused() -> None:
    rig = compose_rig()
    rig.desk.matches["alice@example.com"] = 2

    with pytest.raises(TargetNotFoundError, match="2 matches"):
        create(rig, attendees=["alice@example.com"])

    assert_nothing_sent(rig)


def test_suggestion_with_another_address_is_refused() -> None:
    rig = compose_rig()
    rig.desk.directory["alice@example.com"] = ("Alice Other", "alice.other@example.com")

    with pytest.raises(TargetNotFoundError, match=r"alice\.other"):
        create(rig, attendees=["alice@example.com"])

    assert_nothing_sent(rig)


@pytest.mark.parametrize(
    "copied",
    ["", "Alice Example", '"Alice Example" <alice@example.com>; "Bob" <bob@example.com>'],
)
def test_attendee_whose_address_cannot_be_read_back_is_refused(copied: str) -> None:
    rig = compose_rig()
    rig.desk.copied_text = copied

    with pytest.raises(ActionNotVerifiedError, match="could be read"):
        create(rig, attendees=["alice@example.com"])

    assert_nothing_sent(rig)


def test_attendee_read_back_with_another_address_is_refused() -> None:
    rig = compose_rig()
    rig.desk.copied_text = '"Alice Example" <alice@contoso.com>'

    with pytest.raises(ActionNotVerifiedError, match=r"missing alice@example\.com"):
        create(rig, attendees=["alice@example.com"])

    assert_nothing_sent(rig)


def test_lost_focus_in_the_attendee_box_stops_everything() -> None:
    rig = compose_rig()
    rig.desk.focus_lost = True

    with pytest.raises(TextEntryError):
        create(rig, attendees=["alice@example.com"])

    assert_left_clean(rig)
    assert rig.desk.committed == []


def test_another_time_zone_in_the_form_is_refused() -> None:
    rig = compose_rig()
    rig.desk.zone_label = "(UTC+03:00) Kuwait, Riyadh"

    with pytest.raises(ActionNotVerifiedError, match="time zone"):
        create(rig)

    assert_nothing_sent(rig)


def test_title_that_reads_back_differently_is_refused() -> None:
    rig = compose_rig()
    rig.desk.title_typo = "Atlas kickof"

    with pytest.raises(TextEntryError, match="title"):
        create(rig)

    assert_nothing_sent(rig)


@pytest.mark.parametrize("label", ["Save", "Send later", "Request approval"])
def test_unexpected_final_button_is_a_refusal(label: str) -> None:
    rig = compose_rig()
    rig.desk.final_label = label

    with pytest.raises(SendRefusedError, match="instead of Send"):
        create(rig, attendees=["alice@example.com"])

    assert_nothing_sent(rig)


def test_same_event_already_in_the_calendar_is_refused() -> None:
    rig = compose_rig()
    create(rig)

    with pytest.raises(DuplicateSendError, match="already has"):
        create(rig)

    assert rig.desk.committed == ["Save"]


def test_event_missing_from_the_calendar_after_sending_is_unconfirmed() -> None:
    rig = compose_rig()
    rig.desk.saves_event = False

    record = create(rig, attendees=["alice@example.com"])

    assert record["status"] == "unconfirmed"
    assert record["ok"] is False
    assert "do not retry" in str(record["detail"])
    assert rig.desk.committed == ["Send"]


def test_form_that_stays_open_after_sending_is_left_alone_and_unconfirmed() -> None:
    rig = compose_rig()
    rig.desk.sends_close = False

    record = create(rig, attendees=["alice@example.com"])

    assert record["status"] == "unconfirmed"
    assert rig.desk.committed == ["Send"]
    assert rig.desk.discards == 0


def test_checks_after_sending_stop_before_the_client_gives_up() -> None:
    rig = compose_rig()
    rig.desk.sends_close = False
    started = rig.clock()

    record = create(
        rig, clock=lambda: rig.clock() * 2, seconds=40.0, attendees=["alice@example.com"]
    )

    assert record["status"] == "unconfirmed"
    assert "time ran out" in str(record["detail"])
    assert rig.desk.committed == ["Send"]
    assert rig.clock() - started <= 18.0


def test_too_little_time_to_check_the_calendar_means_nothing_is_sent() -> None:
    rig = compose_rig()

    with pytest.raises(UiTimeoutError, match="nothing was sent"):
        create(rig, clock=rig.clock, seconds=24.0, attendees=["alice@example.com"])

    assert_nothing_sent(rig)


def test_saved_event_without_an_attendee_is_unconfirmed() -> None:
    rig = compose_rig()
    rig.desk.saved_people = ("alice@example.com",)

    record = create(rig, attendees=["alice@example.com", "bob@example.com"])

    assert record["status"] == "unconfirmed"
    assert "bob@example.com" in str(record["detail"])
    assert rig.desk.committed == ["Send"]


def test_owner_who_invites_himself_is_not_missed_in_the_saved_event() -> None:
    rig = compose_rig()
    rig.desk.saved_people = ()

    record = create(rig, attendees=["alex@example.com"])

    assert record["status"] == "created"


def test_created_event_that_does_not_open_again_says_what_was_not_checked() -> None:
    rig = compose_rig()
    rig.desk.reopens = False

    record = create(rig, attendees=["alice@example.com"])

    assert record["status"] == "created"
    assert "could not be opened again" in str(record["detail"])
    assert "invitations were sent" not in str(record["detail"])
    assert rig.desk.committed == ["Send"]


@pytest.mark.parametrize("still_loading", [True, False])
def test_nothing_is_created_while_the_week_is_incomplete(still_loading: bool) -> None:
    rig = compose_rig()
    rig.desk.announced_extra = 2
    rig.desk.restless = still_loading

    with pytest.raises(UiTimeoutError, match="nothing was sent"):
        create(rig)

    assert "new-event" not in rig.desk.pressed
    assert_nothing_sent(rig)


def test_draft_that_new_event_brings_back_is_left_open() -> None:
    rig = compose_rig()
    rig.desk.draft_title = "Something private"

    with pytest.raises(ComposeBusyError, match="left open"):
        create(rig)

    assert rig.desk.form is not None
    assert rig.desk.form.title == "Something private"
    assert rig.desk.discards == 0
    assert rig.desk.committed == []


def test_no_time_left_before_the_final_press_discards_the_form() -> None:
    rig = compose_rig()

    with pytest.raises(UiTimeoutError, match="nothing was sent"):
        create(rig, seconds=1.0)

    assert_nothing_sent(rig)


def test_half_written_form_of_the_owner_is_never_touched() -> None:
    rig = compose_rig()
    rig.desk.app = TeamsApp.CALENDAR
    rig.desk.typed_subject = "Something private"

    with pytest.raises(OpenWorkError):
        create(rig)

    assert rig.desk.typed_subject == "Something private"
    assert rig.desk.committed == []


@pytest.mark.parametrize(
    ("changes", "message"),
    [
        ({"start": "tomorrow"}, "ISO date"),
        ({"start": "2026-11-17"}, "needs a time"),
        ({"end": START}, "end must be after start"),
        ({"end": "2027-11-17T15:00"}, "at most 31 days"),
        ({"subject": "two\nlines"}, "single line"),
        ({"subject": "  "}, "must not be empty"),
        ({"attendees": ["Alice Example"]}, "not an email address"),
        (
            {"attendees": ["alice@example.com"], "optional_attendees": ["Alice@example.com"]},
            "may appear once",
        ),
        ({"reminder_minutes": 7}, "reminder_minutes must be one of"),
        ({"show_as": "napping"}, "show_as must be one of"),
        ({"all_day": True}, "ISO date such as 2026-11-15 when all_day"),
    ],
)
def test_request_validation(changes: Fields, message: str) -> None:
    with pytest.raises(TargetError, match=message):
        create(compose_rig(), **changes)


def test_times_with_an_offset_are_moved_to_the_configured_zone() -> None:
    plan = event_plan(UTC, "Call", "2026-11-17T14:00+03:00", "2026-11-17T15:00+03:00")

    assert plan.span.describe() == "2026-11-17T11:00:00+00:00 to 2026-11-17T12:00:00+00:00"


def test_every_failure_is_an_office_error() -> None:
    rig = compose_rig()
    rig.desk.late_after_editor = 1000

    with pytest.raises(OfficeError, match="did not close"):
        create(rig)

    assert rig.desk.committed == []
