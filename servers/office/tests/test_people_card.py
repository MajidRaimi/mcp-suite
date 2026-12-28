from __future__ import annotations

from test_people_world import STAFF, OutlookWorld, Staff, contact_window, people_service

from office_mcp.features.people.card import parse_contact_card
from office_mcp.features.people.models import ContactCard, Phone
from office_mcp.shared.ax import AxApp
from office_mcp.shared.node import Node


def snapshot(staff: Staff, complete: bool) -> Node:
    world = OutlookWorld()
    service = people_service(world)
    app = service_app(service)
    return app.snapshot(contact_window(staff, complete))


def service_app(service: object) -> AxApp:
    deps = vars(service)["_deps"]
    app = vars(deps.gateway)["_app"]
    assert isinstance(app, AxApp)
    return app


def staff_named(name: str) -> Staff:
    return next(staff for staff in STAFF if staff.name == name)


def test_every_field_of_the_card_is_read() -> None:
    card = parse_contact_card(snapshot(staff_named("Erin Example"), complete=True))

    assert card == ContactCard(
        name="Erin Example",
        email="erin@example.com",
        company="Contoso",
        title="Director, Delivery",
        department="Delivery & Support",
        office="Fairview",
        presence="Away",
        availability="Free all day",
        working_from="Working remotely",
        work_hours="07:15 - 15:45",
        local_time="06:40",
        time_zone="Your time zone is 3 hours ahead",
    )


def test_phones_come_from_contact_rows_and_not_from_chat_or_text_rows() -> None:
    card = parse_contact_card(snapshot(staff_named("Bob Example"), complete=True))
    numbered = parse_contact_card(
        snapshot(Staff("Kim", "kim@example.com", "Clerk", "400100"), complete=True)
    )

    assert card is not None and numbered is not None
    assert card.phones == (Phone("Mobile", "+1 555 0100"),)
    assert numbered.phones == ()
    assert numbered.department == "400100"


def test_a_group_card_leaves_every_personal_field_empty() -> None:
    card = parse_contact_card(snapshot(staff_named("Team-Notices"), complete=True))

    assert card is not None
    assert card.email == "team-notices@example.com"
    assert not card.looks_like_a_person
    assert card.title is None and card.department is None and card.phones == ()
    assert card.presence == "Away" and card.availability is None


def test_a_window_without_a_name_is_not_a_contact_card() -> None:
    assert parse_contact_card(Node(role="AXWindow", title="Inbox • alice@example.com")) is None
