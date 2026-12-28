from __future__ import annotations

from dataclasses import replace
from datetime import datetime

import pytest
from fakes.ax_backend import element
from test_people_world import ACCOUNT, STAFF, OutlookWorld, people_service

from office_mcp.features.people.ax import AxPeople
from office_mcp.features.people.models import OrgChart, OrgPerson, OrgRequest, Section
from office_mcp.shared.errors import (
    AmbiguousTargetError,
    ElementNotFoundError,
    RecipientNotAllowedError,
    TargetError,
    TargetNotFoundError,
    TextEntryError,
)
from office_mcp.shared.events import Key
from office_mcp.shared.node import Node
from office_mcp.shared.runner import Deadline

EVERYTHING = OrgRequest()
PRESSED_NEVER = (
    "Edit",
    "Delete",
    "Add to Contacts",
    "Add to Favorites",
    "Call",
    "Email to",
    "Start chat",
    "Feedback",
    "Expand team",
)


def pressed_labels(world: OutlookWorld) -> list[str]:
    return [
        str(node.attributes.get("AXDescription") or node.attributes.get("AXTitle") or "")
        for node in world.backend.actions_of("AXPress")
    ]


def assert_left_clean(world: OutlookWorld) -> None:
    assert world.module == "Mail"
    assert world.windows == [world.main]
    assert world.query == ""
    assert not [label for label in pressed_labels(world) if label.startswith(PRESSED_NEVER)]


def names(people: tuple[OrgPerson, ...] | None) -> list[str]:
    return [person.name for person in people or ()]


def owner_chart(world: OutlookWorld) -> OrgChart:
    return people_service(world).org(None, EVERYTHING)


def test_the_owner_is_read_without_searching() -> None:
    world = OutlookWorld()

    chart = owner_chart(world)

    assert chart.person.name == "Alice Example"
    assert chart.person.title == "Senior Engineer, Route Planning"
    assert chart.person.location == "In the office"
    assert chart.email == ACCOUNT
    assert world.press_key_log() == []
    assert_left_clean(world)


def test_managers_run_from_the_top_to_the_direct_manager_with_exact_titles() -> None:
    chart = owner_chart(OutlookWorld())

    assert [(boss.name, boss.title, boss.department) for boss in chart.managers] == [
        ("Rania Summit", "Managing Partner", "Board Office"),
        ("Oscar Al-Peak", "President, Harbor Unit", "Contoso Harbor"),
        ("Nadia Ridge", "VP, Research & Logistics", "Research & Logistics"),
        ("Bob Example", "Director, Field Systems", "Research & Logistics"),
    ]
    assert [boss.presence for boss in chart.managers] == ["Offline", "Away", "Offline", "Away"]
    assert chart.managers[-1].reports == 3
    assert chart.truncated == ()


def test_peers_leave_the_person_out_and_take_titles_only_when_two_lists_agree() -> None:
    chart = owner_chart(OutlookWorld())

    assert names(chart.peers) == ["Carol Example", "Dave Example"]
    assert [peer.title for peer in chart.peers or ()] == [
        "Engineer, Route Safety",
        "Principal Planner, Routes",
    ]
    assert {peer.reports_to for peer in chart.peers or ()} == {"Bob Example"}


def test_a_peer_without_a_second_source_keeps_the_raw_text() -> None:
    chart = people_service(OutlookWorld()).org("nridge@example.com", EVERYTHING)
    erin_side = people_service(OutlookWorld()).org("bob@example.com", EVERYTHING)

    assert names(chart.peers) == []
    assert [(peer.name, peer.title, peer.shown) for peer in erin_side.peers or ()] == [
        ("Erin Example", None, "Director, Delivery Working remotelyFairview")
    ]
    assert any("title is null" in note for note in erin_side.notes)


def test_someone_else_is_chosen_by_exact_address() -> None:
    world = OutlookWorld()

    chart = people_service(world).org("NRidge@example.com", EVERYTHING)

    assert chart.person.name == "Nadia Ridge"
    assert (chart.person.reports, chart.person.direct_reports) == (6, 2)
    assert names(chart.managers) == ["Rania Summit", "Oscar Al-Peak"]
    assert world.press_key_log() == [Key.DOWN, Key.RETURN]
    assert_left_clean(world)


def test_direct_reports_are_read_from_their_own_pages() -> None:
    chart = people_service(OutlookWorld()).org("Nadia Ridge", EVERYTHING)

    assert [
        (member.name, member.title, member.department, member.reports, member.location)
        for member in chart.direct_reports or ()
    ] == [
        (
            "Bob Example",
            "Director, Field Systems",
            "Research & Logistics",
            3,
            "Lakeside",
        ),
        (
            "Erin Example",
            "Director, Delivery",
            "Delivery & Support",
            1,
            "Working remotely, Fairview",
        ),
    ]


def test_the_right_row_is_selected_before_return() -> None:
    world = OutlookWorld()

    chart = people_service(world).org("Sam Snow", OrgRequest(peers=False, reports=False))

    assert chart.email == "sam.snow@example.com"
    assert world.visited[1] == "Sam Snow"


def test_return_is_not_pressed_when_the_wanted_row_was_not_selected() -> None:
    world = OutlookWorld(down_works=False)

    with pytest.raises(TargetNotFoundError):
        people_service(world).org("Sam Snow", EVERYTHING)

    assert Key.RETURN not in world.press_key_log()
    assert world.visited == ["Alice Example"]
    assert_left_clean(world)


def test_no_key_reaches_a_draft_that_took_the_focus() -> None:
    world = OutlookWorld(focus_stolen_by_down=True)

    with pytest.raises(TextEntryError):
        people_service(world).org("Sam Snow", EVERYTHING)

    assert Key.RETURN not in world.press_key_log()
    assert world.module == "Mail"
    assert world.query == ""


def test_no_key_is_pressed_when_the_search_is_not_set_to_people() -> None:
    world = OutlookWorld(explorer_scope="Current Mailbox")

    with pytest.raises(ElementNotFoundError, match="set to Current Mailbox"):
        people_service(world).org("Sam Snow", EVERYTHING)

    assert not {Key.DOWN, Key.RETURN} & set(world.press_key_log())


def test_a_card_of_someone_else_is_refused() -> None:
    swapped = {"sam.snow@example.com": "sam.stone@example.com"}

    with pytest.raises(TargetError, match=r"card of sam\.stone@example\.com instead"):
        people_service(OutlookWorld(wrong_cards=swapped)).profile("sam.snow@example.com")

    outcome = people_service(OutlookWorld(wrong_cards=swapped)).search("Sam Snow", 1)
    assert [person.title for person in outcome.people] == [None]
    assert "No details for sam.snow@example.com" in outcome.notes[0]


def test_a_slow_answer_is_awaited_past_the_earlier_list() -> None:
    outcome = people_service(OutlookWorld(answer_seconds=2.5)).search("Sam", 5)

    assert [person.name for person in outcome.people] == ["Sam Stone", "Sam Snow"]


def test_a_name_that_fits_two_people_opens_nobody() -> None:
    world = OutlookWorld()

    with pytest.raises(AmbiguousTargetError) as raised:
        people_service(world).org("Sam", EVERYTHING)

    assert raised.value.candidates == (
        "Sam Stone <sam.stone@example.com>",
        "Sam Snow <sam.snow@example.com>",
    )
    assert world.visited == ["Alice Example"]
    assert_left_clean(world)


def test_the_list_shown_before_typing_is_never_the_answer() -> None:
    world = OutlookWorld()

    with pytest.raises(TargetNotFoundError, match="nobody named 'Oscar Nobody'"):
        people_service(world).org("Oscar Nobody", EVERYTHING)

    outcome = people_service(OutlookWorld()).search("zzqx", 5)
    assert outcome.people == ()
    assert_left_clean(world)


def test_a_namesake_of_the_owner_is_not_mistaken_for_the_owner() -> None:
    chart = people_service(OutlookWorld()).org(
        "alice2@example.com", OrgRequest(peers=False, reports=False)
    )

    assert (chart.person.name, chart.person.title) == ("Alice Example", "Buyer")
    assert chart.email == "alice2@example.com"


def test_a_lost_return_key_is_tried_again_once() -> None:
    world = OutlookWorld(ignored_returns=1)

    chart = people_service(world).org("erin@example.com", OrgRequest(peers=False, reports=False))

    assert chart.person.name == "Erin Example"
    assert world.press_key_log().count(Key.RETURN) == 2


def test_a_group_has_no_org_page_and_says_so() -> None:
    world = OutlookWorld()

    with pytest.raises(TargetNotFoundError, match="may be a group"):
        people_service(world).org("team-notices@example.com", EVERYTHING)

    assert_left_clean(world)


def test_the_page_of_one_visit_is_used_for_the_next_step(monkeypatch: pytest.MonkeyPatch) -> None:
    world = OutlookWorld()
    reads: list[int] = []
    read_page = AxPeople.org_page

    def counted(gateway: AxPeople) -> Node | None:
        page = read_page(gateway)
        reads.append(len(world.visited))
        return page

    monkeypatch.setattr(AxPeople, "org_page", counted)

    people_service(world).org("Nadia Ridge", EVERYTHING)

    first_report = world.visited.index("Bob Example") + 1
    assert world.visited[first_report] == "Erin Example"
    assert reads.count(first_report) == 1


def test_a_short_list_of_reports_is_marked_truncated() -> None:
    chart = people_service(OutlookWorld(direct_note=5)).org("Nadia Ridge", EVERYTHING)

    assert Section.DIRECT_REPORTS in chart.truncated


def test_pages_beyond_the_limit_are_marked_truncated() -> None:
    crowd = tuple(
        replace(STAFF[5], name=f"Peer {number:02d}", email=f"peer{number}@example.com")
        for number in range(20)
    )

    chart = owner_chart(OutlookWorld(staff=(*STAFF, *crowd)))

    assert Section.PEERS in chart.truncated
    assert Section.WORKS_WITH not in chart.truncated


def test_peers_and_reports_can_be_left_out() -> None:
    chart = people_service(OutlookWorld()).org(None, OrgRequest(peers=False, reports=False))

    assert chart.peers is None and chart.direct_reports is None
    assert chart.to_record()["peers"] is None


def test_detail_visits_stop_when_time_runs_out() -> None:
    world = OutlookWorld()
    deadline = Deadline.after(world.clock, 15.0)

    chart = people_service(world).org("Nadia Ridge", EVERYTHING, deadline)

    assert world.visited == ["Alice Example", "Nadia Ridge"]
    assert [member.title for member in chart.direct_reports or ()] == [
        "Director, Field Systems",
        None,
    ]
    assert chart.managers[0].shown == "Managing Partner, Board Office"


def test_a_repeated_question_is_answered_from_the_cache_for_ten_minutes() -> None:
    world = OutlookWorld()
    service = people_service(world)
    first = service.org(None, EVERYTHING)
    pressed = len(world.backend.performed)

    again = service.org(None, EVERYTHING)
    assert again.cached and not first.cached
    assert again.read_at == first.read_at
    assert datetime.fromisoformat(first.read_at).tzinfo is not None
    assert len(world.backend.performed) == pressed

    world.clock.advance(601)
    assert not service.org(None, EVERYTHING).cached


def test_the_profile_waits_for_the_late_fields_and_adds_the_manager() -> None:
    world = OutlookWorld()

    record = people_service(world).profile("bob@example.com").to_record()

    assert record == {
        "name": "Bob Example",
        "email": "bob@example.com",
        "phones": [{"label": "Mobile", "number": "+1 555 0100"}],
        "company": "Contoso",
        "title": "Director, Field Systems",
        "department": "Research & Logistics",
        "office": "Lakeside",
        "manager": "Nadia Ridge",
        "presence": "Away",
        "availability": "Free all day",
        "working_from": None,
        "work_hours": "07:15 - 15:45",
        "local_time": "06:40",
        "time_zone": "Your time zone is 3 hours ahead",
        "notes": [],
    }
    assert world.opened_cards == ["bob@example.com"]
    assert_left_clean(world)


def test_the_profile_keeps_the_full_name_when_the_card_shortens_it() -> None:
    staff = tuple(
        replace(person, card_name="Bob") if person.name == "Bob Example" else person
        for person in STAFF
    )

    profile = people_service(OutlookWorld(staff=staff)).profile("bob@example.com")

    assert profile.card.name == "Bob Example"


def test_the_profile_of_a_group_is_empty_and_says_so() -> None:
    profile = people_service(OutlookWorld()).profile("team-notices@example.com")

    assert profile.card.email == "team-notices@example.com"
    assert profile.card.title is None and profile.card.manager is None
    assert "may be a group" in profile.notes[0]


def test_a_group_is_refused_when_an_allowlist_is_active() -> None:
    world = OutlookWorld()
    guarded = people_service(world, allow_only=ACCOUNT)

    with pytest.raises(RecipientNotAllowedError):
        guarded.profile("team-notices@example.com")

    assert guarded.profile("bob@example.com").card.email == "bob@example.com"
    assert_left_clean(world)


def test_search_adds_title_and_department_from_each_card() -> None:
    world = OutlookWorld()

    record = people_service(world).search("Sam", 5).to_record()

    assert record["people"] == [
        {
            "name": "Sam Stone",
            "email": "sam.stone@example.com",
            "title": "Analyst",
            "department": "Finance",
        },
        {
            "name": "Sam Snow",
            "email": "sam.snow@example.com",
            "title": "Analyst",
            "department": "Finance",
        },
    ]
    assert record["count"] == 2 and record["may_have_more"] is False
    assert_left_clean(world)


def test_search_says_when_outlook_may_know_more_people() -> None:
    outcome = people_service(OutlookWorld()).search("example", 2)

    assert len(outcome.people) == 2
    assert outcome.may_have_more
    assert "best few matches" in outcome.notes[0]


def test_a_refused_press_on_mail_is_tried_again() -> None:
    world = OutlookWorld(mail_press_failures=1)

    owner_chart(world)

    assert_left_clean(world)


STUCK = "go back from Org Explorer failed"


def test_a_view_that_could_not_be_put_back_is_reported() -> None:
    chart = owner_chart(OutlookWorld(mail_press_failures=99))
    profile = people_service(OutlookWorld(mail_press_failures=99)).profile("bob@example.com")
    outcome = people_service(OutlookWorld(mail_press_failures=99)).search("Sam", 5)

    assert [STUCK in " ".join(found.notes) for found in (chart, profile, outcome)] == [True] * 3


def test_a_cleanup_problem_is_not_repeated_by_later_answers() -> None:
    world = OutlookWorld(mail_press_failures=99)
    service = people_service(world)
    first = service.org(None, EVERYTHING)
    world.mail_press_failures = 0

    again = service.org(None, EVERYTHING)
    profile = service.profile("bob@example.com")

    assert STUCK in " ".join(first.notes)
    assert again.cached and STUCK not in " ".join(again.notes)
    assert STUCK not in " ".join(profile.notes)
    assert_left_clean(world)


def test_the_calendar_is_shown_again_when_it_was_open_before() -> None:
    world = OutlookWorld(module="Calendar")

    owner_chart(world)

    assert world.module == "Calendar"


def test_a_contact_window_that_was_already_open_stays_open() -> None:
    world = OutlookWorld()
    mine = element("AXWindow", AXSubrole="AXStandardWindow", AXTitle="Kim Lee • alice@example.com")
    mine.add(element("AXStaticText", AXIdentifier="header_primary_text", AXValue="Kim Lee"))
    world.root.add(mine)
    world.windows.append(mine)

    people_service(world).profile("bob@example.com")

    assert world.windows == [world.main, mine]


def test_a_missing_org_explorer_button_is_explained() -> None:
    world = OutlookWorld(modules=("Mail", "Calendar", "People"))

    with pytest.raises(ElementNotFoundError, match="pin Org Explorer"):
        owner_chart(world)
