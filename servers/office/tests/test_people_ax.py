from __future__ import annotations

import pytest
from test_people_card import service_app
from test_people_world import OutlookWorld, org_web_area, people_service

from office_mcp.features.people.ax import AxPeople
from office_mcp.shared.errors import ForbiddenActionError
from office_mcp.shared.node import Node


def buttons(world: OutlookWorld, name: str) -> tuple[AxPeople, dict[str, Node]]:
    service = people_service(world)
    gateway = vars(service)["_deps"].gateway
    assert isinstance(gateway, AxPeople)
    page = service_app(service).snapshot(org_web_area(world, world.person(name)))
    return gateway, {node.label(): node for node in page.walk() if node.label()}


@pytest.mark.parametrize(
    ("person", "label"),
    [
        ("alice@example.com", "Feedback"),
        ("alice@example.com", "Alice Example also works with information"),
        ("Nadia Ridge", "Expand team for Nadia Ridge"),
    ],
)
def test_buttons_that_are_not_people_are_never_pressed(person: str, label: str) -> None:
    world = OutlookWorld()
    gateway, found = buttons(world, person)

    with pytest.raises(ForbiddenActionError):
        gateway.press_on_page(found[label])

    assert world.backend.performed == []


def test_a_report_with_a_team_of_their_own_can_be_opened() -> None:
    world = OutlookWorld()
    gateway, found = buttons(world, "Nadia Ridge")
    label = next(text for text in found if text.startswith("Bob Example away Bob Example"))
    assert label.endswith("Reports count information")

    gateway.press_on_page(found[label])

    assert len(world.backend.performed) == 1
