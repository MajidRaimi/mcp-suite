from __future__ import annotations

from datetime import date

import pytest
from fakes.p4_calendar import CalendarDesk, DeskEvent
from fakes.p4_calendar_live import OWNER, Invitee, LiveDesk, LiveEvent

from office_mcp.features.calendar.models import MyResponse, Responses
from office_mcp.features.calendar.peek import (
    find_peek,
    message_area,
    my_response,
    parse_peek,
    response_button,
    series_prompt,
)
from office_mcp.shared.node import Node

MONDAY = date(2026, 11, 16)


def peek_of(event: DeskEvent) -> Node:
    desk = CalendarDesk([event])
    root = desk.peek(event)
    found = find_peek(Node(role="AXWindow", children=(root,)))
    assert found is not None
    return found


def test_peek_parse_reads_every_field() -> None:
    event = DeskEvent("Project Atlas budget", MONDAY, recurring=True)

    peek = parse_peek(peek_of(event))

    assert peek.subject == "Project Atlas budget"
    assert peek.time_text == "Mon 11/16/2026 10:00 - 10:30"
    assert peek.recurrence == "Series"
    assert peek.location == "Microsoft Teams Meeting"
    assert peek.organizer == "Jane Doe"
    assert peek.invited_text == "Jane Doe invited you."
    assert peek.responses == Responses(accepted=2, not_responded=12)
    assert peek.notes == "Agenda: review the numbers."
    assert peek.has_join_button is True
    assert peek.my_response is MyResponse.NOT_RESPONDED


@pytest.mark.parametrize("state", [MyResponse.ACCEPTED, MyResponse.DECLINED, MyResponse.TENTATIVE])
def test_my_response_from_the_respond_form(state: MyResponse) -> None:
    event = DeskEvent("Weekly sync", MONDAY, response=state)

    assert my_response(peek_of(event)) is state


def test_a_card_without_a_form_does_not_claim_a_response() -> None:
    event = DeskEvent("Focus time", MONDAY, invited=False)

    assert parse_peek(peek_of(event)).my_response is MyResponse.UNKNOWN


def live_card(event: LiveEvent) -> Node:
    found = find_peek(Node(role="AXWindow", children=(LiveDesk([event]).peek(event),)))
    assert found is not None
    return found


def test_the_card_of_an_own_meeting_names_the_organizer() -> None:
    event = LiveEvent(
        "Atlas planning",
        MONDAY,
        organizer=OWNER,
        invitees=(Invitee("Alice Example", "Accepted"), Invitee("Bob Sample")),
    )

    peek = parse_peek(live_card(event))

    assert peek.my_response is MyResponse.ORGANIZER
    assert peek.responses == Responses(accepted=1, invited=2)


def test_a_shortened_card_title_is_read_in_full() -> None:
    subject = "Quarterly review of the Atlas warehouse numbers"

    assert parse_peek(live_card(LiveEvent(subject, MONDAY))).subject == subject


def test_live_response_buttons_are_found_without_dom_ids() -> None:
    card = live_card(LiveEvent("Weekly sync", MONDAY))

    accept, decline = response_button(card, "Accept"), response_button(card, "Decline")

    assert accept is not None and accept.handle == "accept"
    assert decline is not None and decline.handle == "decline"
    assert my_response(card) is MyResponse.NOT_RESPONDED
    assert message_area(card) is not None


def test_an_answered_live_card_shows_no_response() -> None:
    event = LiveEvent("Weekly sync", MONDAY, answered='You responded "Accept"')

    assert my_response(live_card(event)) is MyResponse.UNKNOWN


def test_find_peek_ignores_trees_without_a_card() -> None:
    assert find_peek(Node(role="AXWindow", children=(Node(role="AXButton", title="Join"),))) is None


def test_series_prompt_is_recognised_only_in_menus() -> None:
    prompt = Node(
        role="AXMenu",
        children=(Node(role="AXMenuItem", title="All events in the series"),),
    )
    unrelated = Node(role="AXMenu", children=(Node(role="AXMenuItem", title="Tentative"),))

    assert series_prompt(Node(role="AXWindow", children=(prompt,))) is prompt
    assert series_prompt(Node(role="AXWindow", children=(unrelated,))) is None
