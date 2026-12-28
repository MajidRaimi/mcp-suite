from __future__ import annotations

from datetime import UTC
from typing import TypedDict, Unpack

import pytest
from fakes.p4_calendar_live import OWNER, TODAY, LiveEvent, invitation
from fakes.p8_event_form import JOIN_BLOCK, ComposeRig, compose_rig, own_meeting

from office_mcp.features.calendar.compose.models import WriteResult
from office_mcp.features.calendar.compose.requests import cancellation, event_changes
from office_mcp.features.calendar.parse import build_event
from office_mcp.features.teams.rail import TeamsApp
from office_mcp.shared.errors import (
    ActionNotVerifiedError,
    RecipientNotAllowedError,
    SendRefusedError,
    TargetError,
    TargetNotFoundError,
    TextEntryError,
    UiTimeoutError,
)
from office_mcp.shared.node import Node
from office_mcp.shared.runner import Deadline


class Changes(TypedDict, total=False):
    scope: str
    subject: str
    start: str
    end: str
    location: str
    body: str
    teams_meeting: bool
    add_attendees: list[str]
    add_optional_attendees: list[str]
    remove_attendees: list[str]
    show_as: str
    reminder_minutes: int
    private: bool
    dry_run: bool


def id_of(event: LiveEvent) -> str:
    built = build_event(event.title(), UTC)
    assert built is not None
    return built.id


def update(rig: ComposeRig, event: LiveEvent, **fields: Unpack[Changes]) -> WriteResult:
    changes = event_changes(id_of(event), **fields)
    return rig.compose.writer.update(changes, Deadline.after(rig.clock, 90.0))


def cancel(
    rig: ComposeRig,
    event: LiveEvent,
    message: str = "",
    scope: str | None = None,
    dry_run: bool = False,
) -> WriteResult:
    request = cancellation(id_of(event), message, scope, dry_run)
    return rig.compose.writer.cancel(request, Deadline.after(rig.clock, 90.0))


def assert_nothing_sent(rig: ComposeRig) -> None:
    assert rig.desk.committed == []
    assert rig.desk.form is None
    assert rig.desk.app is TeamsApp.CHAT
    assert rig.desk.mistakes == []


def test_moving_an_event_keeps_its_length_and_is_read_back_after_saving() -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)

    result = update(rig, meeting, start="2026-11-17T15:00")

    assert result.status == "updated"
    assert result.form is not None
    assert result.form.span.describe() == "2026-11-17T15:00:00+00:00 to 2026-11-17T15:30:00+00:00"
    assert rig.desk.committed == ["Send"]
    assert result.notified == ("alice@example.com",)
    assert rig.desk.form is None


def test_new_text_alone_makes_teams_offer_save() -> None:
    meeting = own_meeting(people=())
    rig = compose_rig(meeting)

    result = update(rig, meeting, body="First line\n\nThird line")

    assert result.status == "updated"
    assert rig.desk.committed == ["Save"]
    assert rig.desk.sent_forms[0].body == "First line\n\nThird line"


@pytest.mark.parametrize(
    "changes",
    [Changes(show_as="tentative"), Changes(reminder_minutes=15), Changes(private=True)],
)
def test_options_that_teams_saves_at_once_need_no_save_button(changes: Changes) -> None:
    meeting = own_meeting(people=())
    rig = compose_rig(meeting)

    result = update(rig, meeting, **changes)

    assert result.status == "updated"
    assert rig.desk.committed == []
    assert update(rig, meeting, **changes).status == "unchanged"


def test_dry_run_does_not_touch_the_options_that_teams_saves_at_once() -> None:
    meeting = own_meeting(people=())
    rig = compose_rig(meeting)

    result = update(rig, meeting, show_as="tentative", private=True, dry_run=True)

    assert result.status == "dry_run"
    assert "not tried" in result.detail
    assert update(rig, meeting, show_as="busy", private=False).status == "unchanged"
    assert_nothing_sent(rig)


def test_options_are_saved_only_after_the_rest_of_the_form_was_checked() -> None:
    meeting = own_meeting(people=())
    rig = compose_rig(meeting)
    rig.desk.title_typo = "Atlas"

    with pytest.raises(TextEntryError):
        update(rig, meeting, subject="Atlas review two", show_as="tentative")
    rig.desk.title_typo = ""

    assert update(rig, meeting, show_as="busy").status == "unchanged"


def test_a_press_that_opens_the_title_for_editing_is_undone_and_the_card_opened() -> None:
    meeting = own_meeting(people=())
    rig = compose_rig(meeting)
    rig.desk.sticks_after_saving = True

    result = update(rig, meeting, subject="Atlas review two")

    assert result.status == "updated"
    assert rig.desk.committed == ["Save"]


def test_the_id_of_a_plain_event_never_reaches_a_meeting_like_it() -> None:
    plain, meeting = own_meeting(people=()), own_meeting()
    rig = compose_rig(plain, meeting)

    assert cancel(rig, plain).status == "deleted"
    with pytest.raises(TargetNotFoundError):
        cancel(rig, plain)

    assert rig.desk.events == [meeting]


def test_cancelling_next_to_the_same_event_of_someone_else_is_confirmed() -> None:
    meeting, other = own_meeting(), own_meeting()
    other.label = other.label.replace(f"By {OWNER}", "By Alice Example")
    other.organizer = "Alice Example"
    rig = compose_rig(meeting, other)

    assert cancel(rig, meeting).status == "canceled"
    assert rig.desk.events == [other]


def test_a_later_look_that_fails_keeps_what_the_first_look_proved() -> None:
    meeting = own_meeting(teams=True)
    rig = compose_rig(meeting)
    rig.desk.adds_join_block, rig.desk.fails_from_look = False, 2

    result = update(rig, meeting, start="2026-11-17T15:00")

    assert result.status == "updated"
    assert any("join link" in warning for warning in result.warnings)


def test_a_link_the_owner_typed_is_not_the_join_link() -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)
    rig.desk.typed_links = (Node(role="AXLink", title="https://zoom.us/j/123456789"),)
    rig.desk.opens_before_link = 1

    result = update(rig, meeting, teams_meeting=True)

    assert result.status == "updated"
    assert result.join_url == "https://teams.microsoft.com/meet/1234567890"


def test_the_first_attendee_without_a_teams_link_is_reported() -> None:
    meeting = own_meeting(people=())
    rig = compose_rig(meeting)

    result = update(rig, meeting, add_attendees=["alice@example.com"], teams_meeting=False)

    assert result.status == "updated"
    assert any("without a Teams link" in warning for warning in result.warnings)


def test_a_saved_change_that_cannot_be_opened_again_still_returns_the_new_id() -> None:
    meeting = own_meeting(people=())
    rig = compose_rig(meeting)
    rig.desk.sticks_after_saving = True
    rig.desk.escape_frees_cards = False

    result = update(rig, meeting, subject="Atlas review two")

    assert result.status == "unconfirmed"
    assert result.event_id is not None
    assert "could not be opened again" in result.detail
    assert rig.desk.renaming == ""


def test_several_fields_change_and_the_rest_stays() -> None:
    meeting = own_meeting(people=("alice@example.com", "bob@example.com"))
    rig = compose_rig(meeting)

    result = update(
        rig,
        meeting,
        subject="Atlas review, second round",
        location="Room Nine",
        body="New agenda",
        add_optional_attendees=["carol@contoso.com"],
        remove_attendees=["bob@example.com"],
        show_as="out_of_office",
        reminder_minutes=60,
        private=True,
        teams_meeting=False,
    )

    assert result.status == "updated"
    sent = rig.desk.sent_forms[0]
    assert [person.name for person in sent.required] == ["Alice Example"]
    assert [person.name for person in sent.optional] == ["Carol Contoso"]
    assert (sent.title, sent.location, sent.body) == (
        "Atlas review, second round",
        ["Room Nine"],
        "New agenda",
    )


def test_update_dry_run_discards_the_changes() -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)

    result = update(rig, meeting, subject="Atlas review two", dry_run=True)

    assert result.status == "dry_run"
    assert result.form is not None
    assert result.form.title == "Atlas review two"
    assert rig.desk.discards == 1
    assert_nothing_sent(rig)


def test_card_of_another_event_is_never_changed_or_cancelled() -> None:
    meeting, other = own_meeting(), own_meeting("Budget talk")
    rig = compose_rig(meeting, other)
    rig.desk.opens_instead = 1

    with pytest.raises(ActionNotVerifiedError, match="another event"):
        update(rig, meeting, start="2026-11-17T15:00")
    with pytest.raises(ActionNotVerifiedError, match="another event"):
        cancel(rig, meeting)

    assert "view" not in rig.desk.pressed
    assert_nothing_sent(rig)


@pytest.mark.parametrize("scope", [None, "series"])
def test_form_of_another_event_is_closed_before_anything_is_edited(scope: str | None) -> None:
    meeting = own_meeting(recurring=scope is not None)
    other = own_meeting("Budget talk", recurring=scope is not None)
    rig = compose_rig(meeting, other)
    rig.desk.form_instead = 1

    with pytest.raises(SendRefusedError, match="form of another event"):
        cancel(rig, meeting, scope=scope)

    assert "form-series" not in rig.desk.pressed
    assert "form-cancel" not in rig.desk.pressed
    assert_nothing_sent(rig)


def test_nothing_to_change_presses_nothing() -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)

    assert update(rig, meeting, subject="Atlas review").status == "unchanged"
    assert_nothing_sent(rig)


def test_invitation_from_someone_else_is_refused_before_it_is_opened() -> None:
    other = invitation("Contoso sync", TODAY)
    rig = compose_rig(other)

    with pytest.raises(SendRefusedError, match="only events the owner organizes"):
        update(rig, other, subject="Mine now")
    with pytest.raises(SendRefusedError, match="only events the owner organizes"):
        cancel(rig, other)

    assert "view" not in rig.desk.pressed
    assert_nothing_sent(rig)


def test_existing_attendees_outside_the_allowlist_stop_the_change() -> None:
    meeting = own_meeting(people=("alice@example.com", "bob@example.com"))
    rig = compose_rig(meeting, allowlist="alice@example.com")

    with pytest.raises(RecipientNotAllowedError):
        update(rig, meeting, subject="Atlas review two")
    with pytest.raises(RecipientNotAllowedError):
        cancel(rig, meeting)

    assert rig.desk.discards == 0
    assert_nothing_sent(rig)


def test_repeating_event_needs_a_scope() -> None:
    meeting = own_meeting(recurring=True)
    rig = compose_rig(meeting)

    with pytest.raises(TargetError, match="scope=occurrence"):
        update(rig, meeting, subject="Atlas weekly")
    with pytest.raises(TargetError, match="scope=occurrence"):
        cancel(rig, meeting)

    assert_nothing_sent(rig)


def test_series_scope_on_a_single_event_is_refused() -> None:
    meeting = own_meeting()

    with pytest.raises(TargetError, match="does not repeat"):
        update(compose_rig(meeting), meeting, subject="Atlas weekly", scope="series")


@pytest.mark.parametrize("scope", ["occurrence", "series"])
def test_repeating_event_changes_with_the_given_scope(scope: str) -> None:
    meeting = own_meeting(recurring=True)
    rig = compose_rig(meeting)

    result = update(rig, meeting, subject="Atlas weekly", scope=scope)

    assert result.status == "updated"
    assert rig.desk.sent_forms[0].series is (scope == "series")


def test_moving_a_whole_series_is_refused() -> None:
    with pytest.raises(TargetError, match="whole series"):
        event_changes("20261115-0123456789ab", scope="series", start="2026-11-17T15:00")


def test_text_with_teams_join_details_is_never_replaced() -> None:
    meeting = own_meeting(teams=True, body=f"Agenda\n{JOIN_BLOCK}")
    rig = compose_rig(meeting)

    with pytest.raises(SendRefusedError, match="join details"):
        update(rig, meeting, body="New agenda")

    assert_nothing_sent(rig)


def test_a_plain_event_becomes_a_teams_meeting_and_the_join_link_is_returned() -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)

    result = update(rig, meeting, teams_meeting=True)

    assert result.status == "updated"
    assert result.join_url == "https://teams.microsoft.com/meet/1234567890"
    assert rig.desk.sent_forms[0].teams is True
    assert rig.desk.committed == ["Send"]


def test_a_join_link_that_teams_attaches_late_is_waited_for() -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)
    rig.desk.opens_before_link = 2

    result = update(rig, meeting, teams_meeting=True)

    assert result.status == "updated"
    assert result.join_url == "https://teams.microsoft.com/meet/1234567890"
    assert rig.desk.committed == ["Send"]


def test_an_event_that_never_becomes_a_teams_meeting_is_unconfirmed() -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)
    rig.desk.opens_before_link = 1_000

    result = update(rig, meeting, teams_meeting=True)

    assert result.status == "unconfirmed"
    assert "Teams meeting is False" in result.detail


def test_text_that_teams_lost_while_adding_the_join_details_is_unconfirmed() -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)
    rig.desk.loses_text = True

    result = update(rig, meeting, teams_meeting=True)

    assert result.status == "unconfirmed"
    assert "body is" in result.detail


def test_a_teams_meeting_that_shows_no_join_link_says_so() -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)
    rig.desk.adds_join_block = False

    result = update(rig, meeting, teams_meeting=True)

    assert result.status == "updated"
    assert result.join_url == ""
    assert any("join link" in warning for warning in result.warnings)


@pytest.mark.parametrize(
    ("changes", "online"),
    [
        (Changes(add_attendees=["alice@example.com"]), True),
        (Changes(add_attendees=["alice@example.com"], teams_meeting=False), False),
    ],
)
def test_the_first_attendee_makes_it_a_teams_meeting_unless_told_otherwise(
    changes: Changes, online: bool
) -> None:
    meeting = own_meeting(people=())
    rig = compose_rig(meeting)

    result = update(rig, meeting, **changes)

    assert result.status == "updated"
    assert rig.desk.sent_forms[0].teams is online


def test_another_attendee_leaves_a_plain_meeting_plain() -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)

    result = update(rig, meeting, add_attendees=["bob@example.com"])

    assert result.status == "updated"
    assert rig.desk.sent_forms[0].teams is False


def test_online_meeting_of_an_existing_event_cannot_be_switched_off() -> None:
    meeting = own_meeting(teams=True)
    rig = compose_rig(meeting)

    with pytest.raises(SendRefusedError, match="online meeting"):
        update(rig, meeting, teams_meeting=False)

    assert_nothing_sent(rig)


@pytest.mark.parametrize(
    ("changes", "message"),
    [
        ({"remove_attendees": ["bob@example.com"]}, "not invited"),
        ({"add_attendees": ["alice@example.com"]}, "already invited"),
        ({"end": "2026-11-16T08:00"}, "end must be after start"),
        ({"start": "2026-11-17"}, "turn a timed event into an all-day one"),
    ],
)
def test_impossible_changes_are_refused_after_reading_the_event(
    changes: Changes, message: str
) -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)

    with pytest.raises(TargetError, match=message):
        update(rig, meeting, **changes)

    assert_nothing_sent(rig)


def test_removing_everybody_points_to_cancel() -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)

    with pytest.raises(SendRefusedError, match="calendar_cancel"):
        update(rig, meeting, remove_attendees=["alice@example.com"])

    assert_nothing_sent(rig)


def test_saved_event_that_reads_back_differently_is_unconfirmed() -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)
    rig.desk.reopened_title = "Something else"

    result = update(rig, meeting, location="Room Nine")

    assert result.status == "unconfirmed"
    assert rig.desk.committed == ["Send"]


def test_change_without_any_field_is_refused() -> None:
    with pytest.raises(TargetError, match="at least one field"):
        event_changes("20261115-0123456789ab")


def test_cancel_with_the_assumed_message_step_sends_once_and_checks_the_calendar() -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)

    result = cancel(rig, meeting, "We will meet next week instead.")

    assert result.status == "canceled"
    assert rig.desk.committed == ["Send"]
    assert rig.desk.cancel_message == "We will meet next week instead."
    assert rig.desk.events == []


def test_cancel_dry_run_stops_before_the_cancel_button() -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)

    result = cancel(rig, meeting, dry_run=True)

    assert result.status == "dry_run"
    assert rig.desk.stage == "grid"
    assert_nothing_sent(rig)


@pytest.mark.parametrize("labels", [("OK", "Close"), ("Yes", "No"), ("Send", "Send"), ()])
def test_unknown_cancellation_step_is_closed_and_reported_as_unconfirmed(
    labels: tuple[str, ...],
) -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)
    rig.desk.cancel_dialog = labels

    result = cancel(rig, meeting)

    assert result.status == "unconfirmed"
    assert "not known whether the event was canceled" in result.detail
    assert "check the event in Teams" in result.detail
    assert rig.desk.events == [meeting]
    assert_nothing_sent(rig)


def test_cancel_press_that_fails_after_its_effect_is_unconfirmed() -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)
    rig.desk.cancel_fails_late = True

    result = cancel(rig, meeting)

    assert result.status == "unconfirmed"
    assert "do not retry" in result.detail


@pytest.mark.parametrize("others", [(), ("Budget talk", "Lunch")])
def test_calendar_that_is_still_redrawing_does_not_confirm_a_cancellation(
    others: tuple[str, ...],
) -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting, *(own_meeting(name) for name in others))
    rig.desk.drops_cancelled = False
    rig.desk.blank_after_send = 1_000 if others else 18

    result = cancel(rig, meeting)

    assert result.status == "unconfirmed"
    assert "do not retry" in result.detail


def test_cancelled_event_is_confirmed_after_a_short_redraw_with_the_others_still_there() -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting, own_meeting("Budget talk"))
    rig.desk.blank_after_send = 5

    assert cancel(rig, meeting).status == "canceled"


def test_cancel_is_refused_when_the_form_offers_both_send_and_save() -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)
    rig.desk.offers_both = True

    with pytest.raises(SendRefusedError, match="mistaken for an update"):
        cancel(rig, meeting)

    assert "form-cancel" not in rig.desk.pressed
    assert_nothing_sent(rig)


@pytest.mark.parametrize("scope", [None, "occurrence", "series"])
def test_scope_is_asked_when_only_the_form_shows_that_the_event_repeats(
    scope: str | None,
) -> None:
    meeting = own_meeting(recurring=True)
    meeting.label = meeting.label.removesuffix(", Recurring event")
    rig = compose_rig(meeting)

    if scope is not None:
        assert cancel(rig, meeting, scope=scope).status == "canceled"
        return
    with pytest.raises(TargetError, match="this event repeats"):
        cancel(rig, meeting)
    assert_nothing_sent(rig)


def test_a_change_is_not_confirmed_by_an_event_that_was_already_there() -> None:
    meeting = own_meeting("Atlas sync")
    twin = own_meeting("Atlas review")
    rig = compose_rig(meeting, twin)
    rig.desk.saves_event = False

    result = update(rig, meeting, subject="Atlas review")

    assert result.status == "unconfirmed"
    assert "does not show the change" in result.detail


def test_cancel_is_refused_when_the_form_already_offers_send() -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)
    rig.desk.offers_final_early = True

    with pytest.raises(SendRefusedError, match="mistaken for an update"):
        cancel(rig, meeting)

    assert_nothing_sent(rig)


def test_event_that_closes_right_after_cancel_is_unconfirmed() -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)
    rig.desk.cancel_closes = True

    result = cancel(rig, meeting)

    assert result.status == "unconfirmed"
    assert "do not retry" in result.detail


def test_a_cancel_message_that_someone_already_typed_is_never_replaced() -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)
    rig.desk.cancel_hint = "I am ill today"

    with pytest.raises(SendRefusedError, match="message box"):
        cancel(rig, meeting, "We will meet next week instead.")

    assert_nothing_sent(rig)


def test_a_cancel_message_that_teams_did_not_notice_is_never_sent() -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)
    rig.desk.cancel_ignores_typing = True

    with pytest.raises(TextEntryError, match="nothing was sent"):
        cancel(rig, meeting, "We will meet next week instead.")

    assert_nothing_sent(rig)


def test_cancel_message_without_a_box_is_refused() -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)
    rig.desk.cancel_box = False

    with pytest.raises(SendRefusedError, match="message box"):
        cancel(rig, meeting, "We will meet next week instead.")

    assert_nothing_sent(rig)


def test_cancel_that_leaves_the_event_in_the_calendar_is_unconfirmed() -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)
    rig.desk.drops_cancelled = False

    result = cancel(rig, meeting)

    assert result.status == "unconfirmed"
    assert "do not retry" in result.detail


@pytest.mark.parametrize(("asks", "pressed"), [(True, ["Delete", "Delete"]), (False, ["Delete"])])
def test_event_without_attendees_is_deleted_and_the_others_stay(
    asks: bool, pressed: list[str]
) -> None:
    meeting, other = own_meeting(people=()), own_meeting("Budget talk", people=())
    rig = compose_rig(meeting, other)
    rig.desk.delete_asks = asks

    result = cancel(rig, meeting)

    assert result.status == "deleted"
    assert result.notified == ()
    assert rig.desk.committed == pressed
    assert rig.desk.events == [other]


def test_delete_dry_run_presses_nothing() -> None:
    meeting = own_meeting(people=())
    rig = compose_rig(meeting)

    result = cancel(rig, meeting, dry_run=True)

    assert result.status == "dry_run"
    assert "Delete button" in result.detail
    assert rig.desk.events == [meeting]
    assert_nothing_sent(rig)


def test_a_message_for_nobody_deletes_nothing() -> None:
    meeting = own_meeting(people=())
    rig = compose_rig(meeting)

    with pytest.raises(TargetError, match="no attendees"):
        cancel(rig, meeting, "We will meet next week instead.")

    assert_nothing_sent(rig)


def test_the_delete_menu_of_a_received_event_is_never_used() -> None:
    meeting = own_meeting(people=())
    rig = compose_rig(meeting)
    rig.desk.delete_role = "AXPopUpButton"

    with pytest.raises(SendRefusedError, match="nothing was deleted"):
        cancel(rig, meeting)

    assert_nothing_sent(rig)


@pytest.mark.parametrize("labels", [("Yes", "No"), ("Delete", "Delete event", "Cancel")])
def test_an_unknown_question_after_delete_is_left_unanswered(labels: tuple[str, ...]) -> None:
    meeting = own_meeting(people=())
    rig = compose_rig(meeting)
    rig.desk.delete_labels = labels

    result = cancel(rig, meeting)

    assert result.status == "unconfirmed"
    assert rig.desk.committed == ["Delete"]
    assert rig.desk.events == [meeting]


def test_a_deleted_event_that_stays_in_the_calendar_is_unconfirmed() -> None:
    meeting = own_meeting(people=())
    rig = compose_rig(meeting)
    rig.desk.drops_cancelled = False

    assert cancel(rig, meeting).status == "unconfirmed"


@pytest.mark.parametrize("dry_run", [False, True])
@pytest.mark.parametrize("scope", ["occurrence", "series"])
@pytest.mark.parametrize("listed_as_repeating", [False, True])
def test_a_repeating_event_without_attendees_is_never_deleted(
    scope: str, dry_run: bool, listed_as_repeating: bool
) -> None:
    meeting = own_meeting(people=(), recurring=True)
    if not listed_as_repeating:
        meeting.label = meeting.label.removesuffix(", Recurring event")
    rig = compose_rig(meeting)

    with pytest.raises(TargetError, match="scope=occurrence"):
        cancel(rig, meeting)
    with pytest.raises(SendRefusedError, match="delete it in Teams"):
        cancel(rig, meeting, scope=scope, dry_run=dry_run)

    assert rig.desk.events == [meeting]
    assert_nothing_sent(rig)


@pytest.mark.parametrize(
    "question",
    [
        "Delete all events in this series?",
        "Are you sure you want to delete this event and notify the attendees?",
        "This will permanently delete the event.",
        "Something else happened",
        "Are you sure you want to delete this event? It has files.",
        "Delete this event and the next event?",
    ],
)
def test_a_wider_question_after_delete_is_answered_with_no(question: str) -> None:
    meeting = own_meeting(people=())
    rig = compose_rig(meeting)
    rig.desk.delete_question = question

    with pytest.raises(SendRefusedError, match="nothing was deleted") as caught:
        cancel(rig, meeting)

    assert question in str(caught.value)
    assert rig.desk.committed == ["Delete"]
    assert rig.desk.events == [meeting]
    assert rig.desk.form is None


def test_the_question_that_was_confirmed_is_reported() -> None:
    meeting = own_meeting(people=())
    result = cancel(compose_rig(meeting), meeting)

    assert "Are you sure you want to delete this event?" in result.detail


@pytest.mark.parametrize(
    "changes", [Changes(subject="Atlas review two"), Changes(start="2026-11-17T15:00")]
)
def test_changes_that_an_option_wiped_from_the_form_are_never_sent(changes: Changes) -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)
    rig.desk.redraws_after_option = True
    asked = changes.copy()
    asked["show_as"] = "tentative"

    result = update(rig, meeting, **asked)

    assert result.status == "unconfirmed"
    assert "already saved in Teams: show_as" in result.detail
    assert "was not pressed" in result.detail
    assert rig.desk.committed == []
    assert rig.desk.form is None


def test_an_option_that_fails_after_another_was_saved_says_so() -> None:
    meeting = own_meeting(people=())
    rig = compose_rig(meeting)
    rig.desk.stuck_menu = "reminder"

    result = update(rig, meeting, show_as="free", reminder_minutes=15)

    assert result.status == "unconfirmed"
    assert "already saved in Teams: show_as" in result.detail
    assert "maybe saved: reminder_minutes" in result.detail
    assert "nothing was sent" not in result.detail


def test_an_event_with_the_word_icon_in_its_title_is_changed_like_any_other() -> None:
    meeting = own_meeting("Fix the icon, then ship")
    rig = compose_rig(meeting)

    assert update(rig, meeting, location="Room Nine").status == "updated"


def test_event_form_that_never_loads_is_closed() -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)
    rig.desk.opens_late = 10_000

    with pytest.raises(UiTimeoutError):
        update(rig, meeting, subject="Atlas review two")

    assert_nothing_sent(rig)


def test_attendee_without_a_readable_address_stops_the_change() -> None:
    meeting = own_meeting()
    rig = compose_rig(meeting)
    rig.desk.copied_text = OWNER

    with pytest.raises(ActionNotVerifiedError, match="could be read"):
        update(rig, meeting, subject="Atlas review two")

    assert_nothing_sent(rig)
