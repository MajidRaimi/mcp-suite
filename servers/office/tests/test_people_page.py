from __future__ import annotations

from test_people_card import service_app
from test_people_world import OutlookWorld, org_web_area, people_service

from office_mcp.features.people.models import OrgPerson, Section
from office_mcp.features.people.page import OrgPage, parse_page
from office_mcp.shared.node import Node


def page_of(world: OutlookWorld, name: str) -> OrgPage:
    app = service_app(people_service(world))
    page = parse_page(app.snapshot(org_web_area(world, world.person(name))))
    assert page is not None
    return page


def names(page: OrgPage, section: Section) -> list[str]:
    return [card.name for card in page.of(section)]


def test_the_focus_card_gives_exact_title_department_and_counts() -> None:
    assert page_of(OutlookWorld(), "Nadia Ridge").focus == OrgPerson(
        name="Nadia Ridge",
        title="VP, Research & Logistics",
        department="Research & Logistics",
        reports=6,
        direct_reports=2,
        reports_to="Oscar Al-Peak",
        presence="Offline",
        location="Fairview",
    )


def test_two_places_on_the_focus_card_are_kept_apart_from_the_department() -> None:
    focus = page_of(OutlookWorld(), "Erin Example").focus

    assert focus.department == "Delivery & Support"
    assert focus.location == "Working remotely, Fairview"


def test_sections_leave_out_their_own_buttons() -> None:
    page = page_of(OutlookWorld(), "alice@example.com")

    assert names(page, Section.MANAGERS) == ["Nadia Ridge", "Bob Example"]
    assert names(page, Section.PEERS) == ["Alice Example", "Carol Example", "Dave Example"]
    assert names(page, Section.DIRECT_REPORTS) == []
    assert page.hidden_managers is not None
    assert page.hidden_managers.label().startswith("Show 2 more hidden managers")
    assert set(page.more) == {Section.PEERS, Section.WORKS_WITH}
    assert page.peers_report_to == "Bob Example"
    assert page.at_home


def test_manager_titles_stay_unsplit_until_a_department_is_known() -> None:
    boss = page_of(OutlookWorld(), "alice@example.com").of(Section.MANAGERS)[-1].person

    assert boss.name == "Bob Example"
    assert boss.title is None and boss.department is None
    assert boss.shown == "Director, Field Systems, Research & Logistics"
    assert (boss.reports, boss.reports_to, boss.presence) == (3, "Nadia Ridge", "Away")


def test_works_with_holds_the_full_title_and_no_department() -> None:
    coworkers = page_of(OutlookWorld(), "alice@example.com").of(Section.WORKS_WITH)

    assert coworkers[0].person == OrgPerson(
        name="Carol Example", title="Engineer, Route Safety", presence="Away"
    )


def test_report_cards_keep_the_glued_title_and_place_as_shown() -> None:
    page = page_of(OutlookWorld(), "Nadia Ridge")
    cards = page.of(Section.DIRECT_REPORTS)

    assert [(card.name, card.person.title, card.has_reports) for card in cards] == [
        ("Bob Example", None, True),
        ("Erin Example", None, True),
    ]
    assert cards[0].person.shown == "Director, Field Systems Lakeside"
    assert cards[1].person.shown == "Director, Delivery Working remotelyFairview"
    assert not page.at_home


def test_a_page_that_is_still_loading_is_not_a_page() -> None:
    assert parse_page(Node(role="AXWebArea", description="Org Explorer")) is None
