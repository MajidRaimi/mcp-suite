from __future__ import annotations

import pytest
from conftest import TODAY
from fakes.drivers import fake_runtime, teams_rig
from fakes.p6_trees import (
    ScriptedTeamsGateway,
    search_box,
    search_item,
    search_popup,
    teams_screen,
)

from office_mcp.features.teams.rail import TeamsApp
from office_mcp.features.teams.reading.factory import build_teams_reading
from office_mcp.features.teams.reading.service import TeamsReadingService
from office_mcp.features.teams.search.models import Match, ResultType, SearchResult
from office_mcp.features.teams.search.parse import parse_results
from office_mcp.features.teams.search.service import UNMATCHED, UNRELATED
from office_mcp.shared.errors import TargetError, UiTimeoutError
from office_mcp.shared.events import Key, Shortcut
from office_mcp.shared.node import Node

MESSAGE = search_item(
    "Message from Omar at Omar: the <b>atlas</b> numbers are in , Alex Example: the atlas numbers",
    ("Omar: the ", "atlas", " numbers are in"),
    "Alex Example",
    "12/27",
)
GROUP = search_item(
    "Group chat Project Atlas, Jane Doe, Omar Haddad",
    ("Project ", "Atlas"),
    "Jane Doe, Omar Haddad",
)
SUGGESTION = search_item("Suggestion atlas budget", ("atlas", " budget"))
SLIDES = search_item(
    "Powerpoint file result Atlas plan.pptx, Created by Jane Doe",
    ("Atlas", " plan.pptx"),
    "Created by Jane Doe",
)
PDF = search_item(
    "PDF document result Atlas_Report.pdf, Shared by Jane Doe",
    ("Atlas", "_Report.pdf"),
    "Shared by Jane Doe",
)
PERSON = search_item("Person Atlas Example (AEXAMPLE) ENGINEER", ("Atlas", " Example"))
MORE = search_item("See more messages for atlas", ("See more messages for ", "atlas"))
FILTER = search_item("Messages", ("Messages",))
FOOTER = search_item("Press Enter to view all results", ("Press ", "Enter", " to view all results"))
RECENT = (
    search_item("Person Carol Sample (CSAMPLE) ANALYST", ("Carol Sample",)),
    search_item("Group chat Weekly sync, Carol Sample", ("Weekly sync",), "Carol Sample"),
    search_item("Excel file result Contoso.xlsx, Shared by Carol Sample", ("Contoso.xlsx",)),
)
OPENING = (
    search_item("Person Dan Example (DEXAMPLE) BUYER", ("Dan Example",)),
    search_item("Group chat Lunch plans, Dan Example", ("Lunch plans",), "Dan Example"),
)
TYPEAHEAD = (FILTER, GROUP, SUGGESTION, SLIDES, MESSAGE, MORE, PDF, GROUP, PERSON)


def idle() -> Node:
    return teams_screen(TeamsApp.CHAT, search_box())


def typed(query: str, *items: Node) -> Node:
    return teams_screen(TeamsApp.CHAT, search_box(query), search_popup(*items))


def scripted(
    *items: Node, first: tuple[Node, ...] | None = None, empty: tuple[Node, ...] = ()
) -> ScriptedTeamsGateway:
    gateway = ScriptedTeamsGateway([idle()])
    typings: list[str] = []

    def on_value(_node: Node, value: str) -> None:
        if not value:
            gateway.show(typed("", *empty) if empty else idle())
            return
        typings.append(value)
        opening = first is not None and len(typings) == 1
        gateway.show(typed(value, *(first if opening and first else items)))

    gateway.on_value = on_value
    return gateway


def reading(gateway: ScriptedTeamsGateway) -> TeamsReadingService:
    return build_teams_reading(fake_runtime(), teams_rig(gateway).driver)


def test_suggestions_are_typed_from_their_real_tree() -> None:
    results = parse_results(typed("atlas", *TYPEAHEAD), TODAY, "atlas")

    assert results == [
        SearchResult(
            ResultType.GROUP_CHAT,
            "Project Atlas",
            chat="Project Atlas",
            members="Jane Doe, Omar Haddad",
        ),
        SearchResult(ResultType.SUGGESTION, "atlas budget"),
        SearchResult(ResultType.FILE, "Atlas plan.pptx, Created by Jane Doe"),
        SearchResult(
            ResultType.MESSAGE,
            "Omar: the atlas numbers are in",
            chat="Alex Example",
            time="12/27",
        ),
        SearchResult(ResultType.FILE, "Atlas_Report.pdf, Shared by Jane Doe"),
        SearchResult(ResultType.PERSON, "Atlas Example (AEXAMPLE) ENGINEER"),
    ]
    assert results[0].to_record() == {
        "type": "group_chat",
        "text": "Project Atlas",
        "chat": "Project Atlas",
        "members": "Jane Doe, Omar Haddad",
        "time": "",
        "match": "all",
    }


def test_message_without_children_falls_back_to_its_label() -> None:
    bare = Node(role="AXStaticText", value="Message from Jane at Jane: <b>draft</b> attached")

    assert parse_results(typed("draft", bare), TODAY, "draft") == [
        SearchResult(ResultType.MESSAGE, "Jane: draft attached")
    ]


def test_no_popup_means_no_results() -> None:
    assert parse_results(idle(), TODAY, "atlas") == []


def test_search_types_the_query_reads_results_and_clears_the_box() -> None:
    gateway = scripted(*TYPEAHEAD)

    found = reading(gateway).search("  atlas  ")

    assert len(found.value) == 6
    assert found.notes == ()
    assert gateway.values == [("search-box", "atlas"), ("search-box", "")]
    assert gateway.keys == [Shortcut(Key.ESCAPE), Shortcut(Key.ESCAPE)]
    assert set(gateway.focused) == {"search-box"}
    assert gateway.pressed == []


def test_a_list_with_the_answer_footer_is_an_answer_even_without_a_match() -> None:
    person = search_item("Person Alice Example (AEXAMPLE) ENGINEER", ("Alice Example",))
    gateway = scripted(person, FOOTER, empty=RECENT)

    found = reading(gateway).search("Alyce")

    assert [result.match for result in found.value] == [Match.NONE]
    assert found.notes == (UNMATCHED,)
    assert gateway.values == [("search-box", "Alyce"), ("search-box", "")]


def test_an_empty_list_with_the_answer_footer_means_that_nothing_was_found() -> None:
    gateway = scripted(FILTER, FOOTER, empty=RECENT)

    found = reading(gateway).search("zzqx")

    assert found.value == []
    assert found.notes == ()
    assert gateway.values == [("search-box", "zzqx"), ("search-box", "")]


def test_the_list_teams_opens_with_is_replaced_by_the_answer_that_has_the_footer() -> None:
    gateway = scripted(*TYPEAHEAD, FOOTER, empty=RECENT)

    def on_value(_node: Node, value: str) -> None:
        early = [typed(value, *RECENT)] * 3
        gateway.show(*early, typed(value, *TYPEAHEAD, FOOTER)) if value else gateway.show(idle())

    gateway.on_value = on_value

    found = reading(gateway).search("atlas")

    assert len(found.value) == 6
    assert not any("Carol" in result.text for result in found.value)
    assert gateway.values == [("search-box", "atlas"), ("search-box", "")]


def test_search_without_suggestions_returns_empty_and_still_clears() -> None:
    gateway = scripted()

    assert reading(gateway).search("zzqx").value == []
    assert gateway.values[-1] == ("search-box", "")
    assert gateway.keys == [Shortcut(Key.ESCAPE), Shortcut(Key.ESCAPE)]


def test_what_the_popup_showed_before_is_not_a_result_of_this_query() -> None:
    gateway = scripted(*TYPEAHEAD, first=OPENING, empty=RECENT)
    answer = gateway.on_value

    def on_value(node: Node, value: str) -> None:
        assert answer is not None
        answer(node, value)
        if value:
            gateway.show(*[typed(value, *RECENT)] * 6, typed(value, *TYPEAHEAD))

    gateway.on_value = on_value

    found = reading(gateway).search("atlas")

    assert len(found.value) == 6
    assert not any("Carol" in result.text for result in found.value)
    assert {value for _, value in gateway.values} == {"atlas", ""}


def test_a_query_that_only_got_the_general_list_is_typed_once_more() -> None:
    gateway = scripted(*TYPEAHEAD)
    typed_texts: list[str] = []

    def on_value(_node: Node, value: str) -> None:
        typed_texts.append(value)
        shown = TYPEAHEAD if typed_texts.count("atlas") > 1 else RECENT
        gateway.show(typed(value, *shown) if value else idle())

    gateway.on_value = on_value

    assert len(reading(gateway).search("atlas").value) == 6
    assert typed_texts == ["atlas", "", "atlas", ""]


def test_general_suggestions_are_left_out_and_that_is_said() -> None:
    found = reading(scripted(*RECENT, first=OPENING, empty=RECENT)).search("zzqx")

    assert found.value == []
    assert found.notes == (UNRELATED,)


def test_a_popup_that_never_changes_is_no_answer() -> None:
    found = reading(scripted(*OPENING)).search("zzqx")

    assert found.value == []
    assert found.notes == (UNRELATED,)


def test_a_chance_match_in_the_list_teams_opens_with_does_not_end_the_search() -> None:
    chance = search_item("Person Atlas Sample (ASAMPLE) DRIVER", ("Atlas Sample",))
    gateway = scripted(*TYPEAHEAD, first=(chance, *OPENING), empty=(chance, *RECENT))

    found = reading(gateway).search("atlas")

    assert len(found.value) == 6
    assert not any("Sample" in result.text for result in found.value)


def test_an_answer_that_arrives_in_parts_is_awaited() -> None:
    gateway = scripted(*TYPEAHEAD, first=OPENING, empty=RECENT)
    answer = gateway.on_value

    def on_value(node: Node, value: str) -> None:
        assert answer is not None
        answer(node, value)
        if value and ("search-box", "") in gateway.values:
            early = [typed(value, *RECENT)] * 2 + [typed(value, PERSON)] * 2
            gateway.show(*early, typed(value, *TYPEAHEAD))

    gateway.on_value = on_value

    found = reading(gateway).search("atlas")

    assert len(found.value) == 6
    assert not any(result.match is Match.NONE for result in found.value)


@pytest.mark.parametrize("first", [None, OPENING])
def test_people_and_group_chats_found_by_another_spelling_are_kept_and_marked(
    first: tuple[Node, ...] | None,
) -> None:
    person = search_item("Person Alice Example (AEXAMPLE) ENGINEER", ("Alice Example",))
    other = search_item("Suggestion quarterly plan", ("quarterly plan",))
    gateway = scripted(person, GROUP, other, first=first, empty=RECENT)

    found = reading(gateway).search("Alyce")

    assert [(result.type, result.match) for result in found.value] == [
        (ResultType.PERSON, Match.NONE),
        (ResultType.GROUP_CHAT, Match.NONE),
    ]
    assert found.notes == (UNMATCHED,)


def test_a_person_searched_by_address_matches_by_the_part_before_the_at_sign() -> None:
    person = search_item("Person Alice Example (AEXAMPLE) ENGINEER", ("Alice Example",))

    found = reading(scripted(person)).search("alice@example.com")

    assert [result.match for result in found.value] == [Match.ALL]
    assert found.notes == ()


def test_an_entry_with_only_some_of_the_words_is_marked_or_left_out() -> None:
    partial = search_item("Suggestion atlas timeline", ("atlas timeline",))
    results = parse_results(typed("", partial, MESSAGE), TODAY, "atlas budget")

    assert [(result.type, result.match) for result in results] == [(ResultType.MESSAGE, Match.SOME)]


def test_a_list_shown_while_the_box_does_not_hold_the_query_is_no_answer() -> None:
    gateway = scripted(*TYPEAHEAD)
    gateway.on_value = lambda _node, _value: gateway.show(typed("", *TYPEAHEAD))

    with pytest.raises(UiTimeoutError):
        reading(gateway).search("atlas")


def test_short_words_do_not_make_an_entry_a_match() -> None:
    root = typed("", search_item("Suggestion plan for the week", ("plan for the week",)))

    assert parse_results(root, TODAY, "budget for the team") == []
    assert len(parse_results(root, TODAY, "for")) == 1


def test_search_waits_for_a_box_that_shows_up_late() -> None:
    gateway = scripted(*TYPEAHEAD)
    missing = teams_screen(TeamsApp.CHAT)
    gateway.show(*[missing] * 9, idle())

    assert len(reading(gateway).search("atlas").value) == 6


def test_search_types_again_when_the_first_try_shows_nothing() -> None:
    gateway = scripted(*TYPEAHEAD)
    answer = gateway.on_value
    tries: list[str] = []

    def on_value(node: Node, value: str) -> None:
        tries.append(value)
        if len(tries) > 1 and answer is not None:
            answer(node, value)

    gateway.on_value = on_value

    assert len(reading(gateway).search("atlas").value) == 6
    assert tries == ["atlas", "atlas", ""]


def test_search_that_never_answers_is_an_error_and_not_an_empty_list() -> None:
    gateway = ScriptedTeamsGateway([idle()])

    with pytest.raises(UiTimeoutError, match="did not show its search suggestions"):
        reading(gateway).search("atlas")


@pytest.mark.parametrize("query", ["a", " ", "x" * 201])
def test_bad_query_is_refused_before_any_ui(query: str) -> None:
    gateway = scripted(*TYPEAHEAD)

    with pytest.raises(TargetError, match="2 to 200 characters"):
        reading(gateway).search(query)

    assert gateway.snapshots == 0
    assert gateway.values == []
