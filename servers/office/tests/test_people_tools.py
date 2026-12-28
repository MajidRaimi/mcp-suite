from __future__ import annotations

import pytest
from fakes.clock import FakeClock
from fakes.lock import MemoryUiLock
from mcp.server.mcpserver.exceptions import ToolError
from test_people_world import OutlookWorld, people_service

from office_mcp.features.people.tools import PeopleTools
from office_mcp.shared.owner import Owner
from office_mcp.shared.registry import Effect, Stability, ToolGroup
from office_mcp.shared.runner import Lazy, Runner


def tools_for(world: OutlookWorld) -> PeopleTools:
    runner = Runner(MemoryUiLock(), FakeClock(), 20, 10)
    return PeopleTools(runner, Lazy(lambda: people_service(world)), Owner("Alice"))


def test_the_three_tools_are_stable_reads() -> None:
    specs = tools_for(OutlookWorld()).specs()

    assert [spec.name for spec in specs] == ["people_search", "people_profile", "people_org"]
    assert {spec.group for spec in specs} == {ToolGroup.READ}
    assert {spec.effect for spec in specs} == {Effect.READS}
    assert {spec.stability for spec in specs} == {Stability.STABLE}
    assert "for Alice" in specs[2].description


def test_descriptions_have_no_long_dashes() -> None:
    for spec in tools_for(OutlookWorld()).specs():
        assert chr(0x2013) not in spec.description
        assert chr(0x2014) not in spec.description


def test_people_org_returns_the_documented_record() -> None:
    record = tools_for(OutlookWorld()).people_org()

    assert list(record) == [
        "person",
        "managers",
        "direct_reports",
        "peers",
        "works_with",
        "truncated",
        "read_at",
        "cached",
        "notes",
    ]
    assert record["person"]["email"] == "alice@example.com"
    assert set(record["managers"][0]) == {
        "name",
        "title",
        "department",
        "reports",
        "direct_reports",
        "reports_to",
        "presence",
        "location",
        "shown",
    }


def test_an_ambiguous_name_reaches_the_caller_with_candidates() -> None:
    with pytest.raises(ToolError, match=r"Candidates: Sam Stone <sam\.stone@example\.com>"):
        tools_for(OutlookWorld()).people_profile("Sam")


def test_search_returns_a_record() -> None:
    record = tools_for(OutlookWorld()).people_search("oscar@example.com")

    assert record["people"][0]["title"] == "President, Harbor Unit"
