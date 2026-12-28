from __future__ import annotations

from datetime import date

import pytest
from fakes.clock import FakeClock
from fakes.guard import RecordingGuard
from fakes.p4_calendar import CalendarDesk, CalendarRig, DeskEvent, calendar_rig
from fakes.p4_calendar_live import invitation, live_rig, own_appointment
from fakes.p8_rsvp_card import ANSWERS, RsvpDesk, meeting
from fakes.workspace import FakeWorkspace

from office_mcp.features.calendar.models import MyResponse
from office_mcp.features.calendar.rsvp import rsvp_request
from office_mcp.features.teams.rail import TeamsApp
from office_mcp.shared.drafts import Channel, Draft, Review, Severity, Violation
from office_mcp.shared.errors import (
    ActionNotVerifiedError,
    ComposeBusyError,
    ElementNotFoundError,
    PersonaViolationError,
    RecipientNotAllowedError,
    SendRefusedError,
    TargetError,
    TextEntryError,
    UiTimeoutError,
)
from office_mcp.shared.focus import FocusOutcome
from office_mcp.shared.recipients import RecipientGuard, parse_allowlist
from office_mcp.shared.runner import Deadline

MONDAY = date(2026, 11, 16)
OWNER_APP = 100
COMMITS = ("accept", "decline", "item:Tentative")


def deadline() -> Deadline:
    return Deadline.after(FakeClock(), 45.0)


def listed_rig(
    response: MyResponse = MyResponse.NOT_RESPONDED,
    recipients: RecipientGuard | None = None,
    guard: RecordingGuard | None = None,
) -> tuple[CalendarRig, str]:
    desk = CalendarDesk([DeskEvent("Project Atlas budget", MONDAY, response=response)])
    rig = calendar_rig(desk, recipients, guard, workspace=FakeWorkspace(frontmost=OWNER_APP))
    listed = rig.service.events("2026-11-16", 1, False, 10, deadline())
    desk.pressed.clear()
    desk.snapshots = 0
    return rig, listed[0].id


def respond(
    rig: CalendarRig,
    event: str,
    response: str,
    notify: bool = True,
    comment: str | None = None,
    dry_run: bool = False,
    scope: str = "occurrence",
) -> dict[str, object]:
    request = rsvp_request(event, response, notify, comment, dry_run, scope)
    return rig.service.respond(request, deadline()).to_record()


def commits(rig: CalendarRig) -> list[str]:
    return [item for item in rig.desk.pressed if item in COMMITS]


def test_accept_presses_once_verifies_and_restores_everything() -> None:
    rig, event = listed_rig()

    record = respond(rig, event, "accept")

    assert record["ok"] is True
    assert record["verified"] is True
    assert record["notified"] is True
    assert record["persona"] is None
    assert record["focus_restored"] == FocusOutcome.RESTORED.value
    assert commits(rig) == ["accept"]
    assert rig.desk.events[0].response is MyResponse.ACCEPTED
    assert rig.desk.app is TeamsApp.CHAT
    assert rig.desk.peek_for is None
    assert rig.workspace.frontmost == OWNER_APP


def test_tentative_goes_through_more_options() -> None:
    rig, event = listed_rig()

    record = respond(rig, event, "tentative")

    assert record["verified"] is True
    assert rig.desk.pressed.index("more") < rig.desk.pressed.index("item:Tentative")
    assert commits(rig) == ["item:Tentative"]
    assert rig.desk.events[0].response is MyResponse.TENTATIVE


def test_notify_false_unticks_email_organizer_first() -> None:
    rig, event = listed_rig()

    record = respond(rig, event, "decline", notify=False)

    assert record["notified"] is False
    assert record["verified"] is True
    assert rig.desk.pressed.index("email") < rig.desk.pressed.index("decline")


def test_same_response_is_a_no_op() -> None:
    rig, event = listed_rig(MyResponse.ACCEPTED)

    record = respond(rig, event, "accept")

    assert record["ok"] is True
    assert "already accepted" in str(record["detail"])
    assert record["notified"] is False
    assert commits(rig) == []


def test_refused_under_allowlist_with_notify_before_any_ui() -> None:
    allowlist = RecipientGuard(parse_allowlist("jane@example.com,teams:self"), "48:notes")
    rig, event = listed_rig(recipients=allowlist)

    with pytest.raises(RecipientNotAllowedError, match="notify=false"):
        respond(rig, event, "accept")

    assert rig.desk.snapshots == 0
    record = respond(rig, event, "accept", notify=False)
    assert record["verified"] is True


def test_persona_gate_on_the_comment_uses_the_rsvp_channel() -> None:
    violation = Violation("characters", "forbidden character", Severity.ERROR)
    blocked = Review(Draft(Channel.RSVP, "x"), (violation,), (), "test")
    guard = RecordingGuard([blocked])
    rig, event = listed_rig(guard=guard)

    with pytest.raises(PersonaViolationError):
        respond(rig, event, "accept", comment="See you there \u2014 thanks")

    assert guard.reviewed[0].channel is Channel.RSVP
    assert guard.reviewed[0].body == "See you there \u2014 thanks"
    assert rig.desk.snapshots == 0


def test_comment_is_written_checked_and_sent() -> None:
    rig, event = listed_rig()

    record = respond(rig, event, "accept", comment="See you there")

    assert rig.text.writes == ["See you there"]
    assert rig.guard.verified[0][1] == "See you there"
    assert record["persona"] == {"version": "test", "fixes": [], "warnings": []}
    assert commits(rig) == ["accept"]


def test_comment_that_reads_back_differently_is_not_sent() -> None:
    rig, event = listed_rig()
    rig.text.typo = "See you there."

    with pytest.raises(TextEntryError):
        respond(rig, event, "accept", comment="See you there")

    assert commits(rig) == []
    assert rig.desk.message == "See you there."
    assert rig.desk.events[0].response is MyResponse.NOT_RESPONDED


def test_failure_after_typing_clears_only_the_typed_comment() -> None:
    rig, event = listed_rig()
    rig.desk.more_items = ("Follow",)

    with pytest.raises(ElementNotFoundError, match="nothing was sent"):
        respond(rig, event, "tentative", comment="See you there")

    assert rig.text.cleared == ["See you there"]
    assert rig.desk.message == ""
    assert commits(rig) == []
    assert rig.desk.more_menu is False


def test_busy_message_box_refuses() -> None:
    rig, event = listed_rig()
    rig.desk.message = "half typed by the owner"

    with pytest.raises(ComposeBusyError):
        respond(rig, event, "accept")

    assert commits(rig) == []
    assert rig.desk.message == "half typed by the owner"


def test_series_prompt_is_closed_and_refused() -> None:
    rig, event = listed_rig()
    rig.desk.series_prompt = True

    with pytest.raises(SendRefusedError, match="nothing was sent"):
        respond(rig, event, "decline")

    assert rig.desk.series_menu is False
    assert rig.desk.events[0].response is MyResponse.NOT_RESPONDED


def test_unconfirmed_response_is_not_ok_and_says_check_first() -> None:
    rig, event = listed_rig()
    rig.desk.apply_response = False

    record = respond(rig, event, "accept")

    assert record["ok"] is False
    assert record["verified"] is False
    assert "before retrying" in str(record["detail"])
    assert commits(rig) == ["accept"]


def test_dry_run_opens_the_card_checks_it_and_changes_nothing() -> None:
    rig, event = listed_rig()

    record = respond(rig, event, "accept", comment="See you there", dry_run=True)

    assert record["ok"] is True
    assert record["verified"] is False
    assert record["notified"] is False
    assert "event:0" in rig.desk.pressed
    assert {"email", "more", *COMMITS}.isdisjoint(rig.desk.pressed)
    assert rig.text.writes == []
    assert rig.desk.peek_for is None
    assert rig.guard.reviewed[0].channel is Channel.RSVP


def test_dry_run_finds_what_would_stop_the_answer() -> None:
    rig, event = live_card(RsvpDesk([own_appointment("Atlas review", MONDAY)]))

    with pytest.raises(TargetError, match="the owner organizes this event"):
        respond(rig, event, "accept", dry_run=True)


def test_dry_run_of_a_repeating_event_needs_the_scope_choice() -> None:
    rig, event = live_card(RsvpDesk([meeting(recurring=True)], scope_hidden=True))

    with pytest.raises(SendRefusedError, match="whole series"):
        respond(rig, event, "accept", dry_run=True)


@pytest.mark.parametrize(
    ("response", "notify", "comment", "message"),
    [
        ("maybe", True, None, "accept, tentative or decline"),
        ("accept", False, "see you", "notify=true"),
        ("accept", True, "x" * 2001, "2000"),
    ],
)
def test_request_validation(response: str, notify: bool, comment: str | None, message: str) -> None:
    with pytest.raises(TargetError, match=message):
        rsvp_request("0123456789ab", response, notify, comment, False)


def live_card(desk: RsvpDesk) -> tuple[CalendarRig, str]:
    rig = live_rig(desk)
    event = rig.service.events("2026-11-16", 1, False, 10, deadline())[0]
    desk.pressed.clear()
    return rig, event.id


def final_presses(rig: CalendarRig) -> list[str]:
    return [handle for handle in rig.desk.pressed if handle in ANSWERS]


@pytest.mark.parametrize(
    ("response", "pressed"),
    [("accept", "accept"), ("decline", "decline"), ("tentative", "item:Tentative")],
)
def test_card_without_dom_ids_is_answered_once_and_checked_on_the_event_page(
    response: str, pressed: str
) -> None:
    rig, event = live_card(RsvpDesk([meeting()]))

    record = respond(rig, event, response)

    assert record["verified"] is True
    assert final_presses(rig) == [pressed]
    assert "follow" not in rig.desk.pressed


def test_card_of_another_event_is_never_answered() -> None:
    other = invitation("Contoso sync", MONDAY, "15:00 to 15:30")
    rig, event = live_card(RsvpDesk([meeting(), other]))
    rig.desk.opens_instead = 1

    with pytest.raises(ActionNotVerifiedError, match="another event"):
        respond(rig, event, "accept")

    assert final_presses(rig) == []
    assert rig.desk.peek_for is None


def test_card_whose_time_cannot_be_read_is_not_answered() -> None:
    odd = meeting()
    odd.odd_time = "Tomorrow at 10:00"
    rig, event = live_card(RsvpDesk([odd]))

    with pytest.raises(ActionNotVerifiedError, match="does not show clearly"):
        respond(rig, event, "accept")

    assert final_presses(rig) == []


def test_only_the_occurrence_is_answered_by_default() -> None:
    desk = RsvpDesk([meeting(recurring=True)], scope_label="RSVP to this series")
    rig, event = live_card(desk)

    assert respond(rig, event, "accept")["verified"] is True
    assert desk.answered_for == ["RSVP to this event"]


def test_the_series_is_answered_only_when_asked() -> None:
    desk = RsvpDesk([meeting(recurring=True)])
    rig, event = live_card(desk)

    assert respond(rig, event, "accept", scope="series")["verified"] is True
    assert desk.answered_for == ["RSVP to this series"]


def test_repeating_event_without_a_scope_choice_is_not_answered() -> None:
    desk = RsvpDesk([meeting(recurring=True)], scope_hidden=True)
    rig, event = live_card(desk)

    with pytest.raises(SendRefusedError, match="whole series"):
        respond(rig, event, "accept")

    assert final_presses(rig) == []


def test_scope_that_does_not_change_sends_nothing() -> None:
    desk = RsvpDesk([meeting(recurring=True)], scope_stuck=True)
    rig, event = live_card(desk)

    with pytest.raises(ActionNotVerifiedError, match="did not switch"):
        respond(rig, event, "accept", scope="series")

    assert final_presses(rig) == []


def test_scope_that_changes_before_the_answer_sends_nothing() -> None:
    desk = RsvpDesk([meeting(recurring=True)], scope_drifts=True)
    rig, event = live_card(desk)

    with pytest.raises(ActionNotVerifiedError, match="any more"):
        respond(rig, event, "accept", notify=False)

    assert final_presses(rig) == []


def test_event_already_answered_the_same_way_is_left_alone() -> None:
    done = meeting()
    done.answered = 'You responded "Accept"'
    rig, event = live_card(RsvpDesk([done]))

    record = respond(rig, event, "accept")

    assert "already accepted" in str(record["detail"])
    assert record["notified"] is False
    assert final_presses(rig) == []


def test_event_answered_differently_is_refused() -> None:
    done = meeting()
    done.answered = 'You responded "Accept"'
    rig, event = live_card(RsvpDesk([done]))

    with pytest.raises(TargetError, match="already answered"):
        respond(rig, event, "decline")

    assert final_presses(rig) == []


def test_declined_event_that_leaves_the_calendar_is_confirmed() -> None:
    rig, event = live_card(RsvpDesk([meeting()], removes_declined=True))

    assert respond(rig, event, "decline")["verified"] is True


def test_event_missing_during_a_redraw_does_not_confirm_a_decline() -> None:
    rig, event = live_card(RsvpDesk([meeting()], apply_response=False, flickers=1))

    record = respond(rig, event, "decline")

    assert record["ok"] is False
    assert "before retrying" in str(record["detail"])
    assert final_presses(rig) == ["decline"]


def test_empty_calendar_after_a_decline_is_no_proof_while_other_events_are_missing() -> None:
    other = invitation("Budget talk", MONDAY)
    desk = RsvpDesk([meeting(), other], apply_response=False, flickers=1_000)
    rig = live_rig(desk)
    listed = rig.service.events("2026-11-16", 1, False, 10, deadline())
    event = next(item for item in listed if item.subject == "Contoso sync")

    record = respond(rig, event.id, "decline")

    assert record["ok"] is False
    assert "before retrying" in str(record["detail"])


def test_nothing_is_answered_without_time_to_check_it_afterwards() -> None:
    rig, event = live_card(RsvpDesk([meeting()]))
    request = rsvp_request(event, "accept", True, None, False)

    with pytest.raises(UiTimeoutError, match="nothing was sent"):
        rig.service.respond(request, Deadline.after(FakeClock(), 20.0))

    assert final_presses(rig) == []


def test_event_missing_during_a_redraw_is_looked_for_again_after_accepting() -> None:
    rig, event = live_card(RsvpDesk([meeting()], flickers=2))

    assert respond(rig, event, "accept")["verified"] is True
    assert final_presses(rig) == ["accept"]


def test_own_event_is_refused_without_opening_its_form() -> None:
    rig, event = live_card(RsvpDesk([own_appointment("Atlas review", MONDAY)]))

    with pytest.raises(TargetError, match="the owner organizes this event"):
        respond(rig, event, "decline")

    assert "view" not in rig.desk.pressed
    assert final_presses(rig) == []


def test_missing_tentative_choice_sends_nothing() -> None:
    rig, event = live_card(RsvpDesk([meeting()], more_items=("Propose new time",)))

    with pytest.raises(ElementNotFoundError, match="nothing was sent"):
        respond(rig, event, "tentative")

    assert final_presses(rig) == []


def test_comment_the_box_did_not_take_sends_nothing() -> None:
    rig, event = live_card(RsvpDesk([meeting()]))
    rig.text.typo = "\n"

    with pytest.raises(TextEntryError):
        respond(rig, event, "accept", comment="See you there")

    assert final_presses(rig) == []


def test_scope_must_be_known() -> None:
    with pytest.raises(TargetError, match="occurrence or series"):
        rsvp_request("20261116-0123456789ab", "accept", True, None, False, "everything")
