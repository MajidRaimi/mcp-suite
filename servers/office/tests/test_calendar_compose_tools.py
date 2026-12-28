from __future__ import annotations

import inspect

import pytest
from fakes.clock import FakeClock
from fakes.drivers import fake_runtime, teams_rig
from fakes.guard import RecordingGuard
from fakes.lock import MemoryUiLock
from fakes.p8_event_form import ComposeRig, compose_rig
from fakes.teams_gateway import FakeTeamsGateway
from fakes.trees import teams_window
from mcp.server.mcpserver.exceptions import ToolError

from office_mcp.features.calendar.compose.factory import CalendarCompose, build_calendar_compose
from office_mcp.features.calendar.compose.tools import CalendarComposeTools
from office_mcp.shared.errors import ToolDisabledError
from office_mcp.shared.owner import Owner
from office_mcp.shared.registry import EXPERIMENTAL_PREFIX, Effect, Stability, ToolGroup
from office_mcp.shared.runner import Lazy, Runner

WRITES = ("calendar_create", "calendar_update", "calendar_cancel")


class SilentTypist:
    def type_character(self, pid: int, character: str) -> None:
        raise AssertionError("building the tools never types")


def tools_for(rig: ComposeRig, saves_repeats: bool = False) -> CalendarComposeTools:
    runner = Runner(MemoryUiLock(), FakeClock(), lock_timeout=20, stale_after=10)
    return CalendarComposeTools(
        runner,
        Lazy(lambda: rig.compose),
        Owner("Alex Example"),
        saves_repeats=saves_repeats,
    )


def test_specs_names_groups_effects_and_stability() -> None:
    specs = {spec.name: spec for spec in tools_for(compose_rig()).specs()}

    assert list(specs) == ["calendar_availability", *WRITES]
    reading = specs["calendar_availability"]
    assert (reading.group, reading.effect) == (ToolGroup.READ, Effect.READS)
    assert reading.stability is Stability.STABLE
    for name in WRITES:
        spec = specs[name]
        effect = Effect.CANCELS if name == "calendar_cancel" else Effect.SENDS
        assert (spec.group, spec.effect) == (ToolGroup.SEND, effect)
        assert spec.stability is Stability.STABLE
        assert not spec.description.startswith(EXPERIMENTAL_PREFIX)


def test_descriptions_are_dash_free() -> None:
    for spec in tools_for(compose_rig()).specs():
        assert "\u2013" not in spec.description
        assert "\u2014" not in spec.description


def test_create_takes_the_fields_of_the_catalogue() -> None:
    tools = tools_for(compose_rig())

    assert list(inspect.signature(tools.calendar_create).parameters) == [
        "subject",
        "start",
        "end",
        "attendees",
        "optional_attendees",
        "location",
        "teams_meeting",
        "body",
        "all_day",
        "show_as",
        "reminder_minutes",
        "private",
        "repeat",
        "repeat_until",
        "dry_run",
    ]


def test_tools_return_records_through_the_runner() -> None:
    rig = compose_rig()
    tools = tools_for(rig)

    created = tools.calendar_create("Atlas kickoff", "2026-11-17T14:00", "2026-11-17T14:30")
    event = str(created["event"])
    moved = tools.calendar_update(event, start="2026-11-17T15:00", dry_run=True)
    slots = tools.calendar_availability(
        ["alice@example.com"], "2026-11-17T09:00", "2026-11-17T10:00"
    )

    assert (created["status"], created["ok"]) == ("created", True)
    assert moved["status"] == "dry_run"
    assert len(slots["slots"]) == 2
    assert rig.desk.committed == ["Save"]


def test_errors_become_tool_errors() -> None:
    tools = tools_for(compose_rig())

    with pytest.raises(ToolError, match="needs a time"):
        tools.calendar_create("Atlas kickoff", "2026-11-17", "2026-11-17T14:30")
    with pytest.raises(ToolError, match="id from calendar_events"):
        tools.calendar_cancel("Atlas kickoff")
    with pytest.raises(ToolError, match="not an email address"):
        tools.calendar_availability(["Alice Example"], "2026-11-17", "2026-11-18")


def test_factory_builds_everything_from_the_teams_driver() -> None:
    teams = teams_rig(FakeTeamsGateway([teams_window("Chat", [], [])])).driver

    compose = build_calendar_compose(fake_runtime(), teams, RecordingGuard(), SilentTypist())

    assert isinstance(compose, CalendarCompose)


def weekly(tools: CalendarComposeTools, dry_run: bool) -> dict[str, object]:
    return tools.calendar_create(
        "Atlas sync",
        "2026-11-17T14:00",
        "2026-11-17T14:30",
        repeat="weekly",
        repeat_until="2026-12-15",
        dry_run=dry_run,
    )


def test_a_repeating_event_is_only_checked_until_saving_is_opted_in() -> None:
    rig = compose_rig()

    with pytest.raises(ToolDisabledError, match="nothing was sent"):
        weekly(tools_for(rig), dry_run=False)

    assert weekly(tools_for(rig), dry_run=True)["status"] == "dry_run"
    assert weekly(tools_for(rig, saves_repeats=True), dry_run=False)["status"] == "created"
