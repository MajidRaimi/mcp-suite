from __future__ import annotations

from fakes.ax_backend import FakeElement, element
from fakes.trees import AppRig, app_rig, window

from office_mcp.features.calendar.health import calendar_record
from office_mcp.features.teams.health import (
    NO_RAIL,
    NO_WINDOW,
    NOT_RUNNING,
    PROFILE_ID,
    TeamsHealth,
    read_teams_health,
)
from office_mcp.features.teams.rail import TeamsApp
from office_mcp.shared.ax import ENHANCED_INTERFACE

APPS = (TeamsApp.ACTIVITY, TeamsApp.CHAT, TeamsApp.CALENDAR)


def nested(depth: int, *kids: FakeElement) -> FakeElement:
    inner = element("AXGroup", *kids)
    for _ in range(depth):
        inner = element("AXGroup", inner)
    return inner


def profile(label: str = "Your profile, status Available ") -> FakeElement:
    return element("AXButton", AXDOMIdentifier=PROFILE_ID, AXTitle=label)


def main_window(*apps: TeamsApp, who: FakeElement | None = None) -> FakeElement:
    buttons = [element("AXCheckBox", AXDOMIdentifier=app.value) for app in apps]
    return window(
        "Chat | Microsoft Teams",
        nested(16, *([who] if who is not None else []), nested(1, *buttons)),
        AXSubrole="AXStandardWindow",
    )


def test_a_signed_in_teams_is_working_with_presence_and_apps() -> None:
    rig = app_rig(main_window(*APPS, who=profile()))

    health = read_teams_health(rig.app)

    assert health == TeamsHealth(True, "Available", frozenset(APPS))
    assert health.to_record() == {
        "teams_working": True,
        "teams_presence": "Available",
        "teams_problems": [],
    }


def test_the_check_changes_nothing() -> None:
    rig = app_rig(main_window(*APPS, who=profile()))

    read_teams_health(rig.app)

    assert rig.backend.sets == []
    assert rig.backend.performed == []
    assert ENHANCED_INTERFACE not in rig.root.attributes
    assert rig.processes.launched == []


def test_presence_of_several_words_is_kept_whole_and_missing_presence_is_null() -> None:
    away = app_rig(main_window(*APPS, who=profile("Your profile, status In a meeting ")))
    unknown = app_rig(main_window(*APPS, who=profile("Your profile")))

    assert read_teams_health(away.app).presence == "In a meeting"
    assert read_teams_health(unknown.app).presence is None


def test_a_window_without_an_app_bar_is_not_working() -> None:
    rig = app_rig(window("Microsoft Teams", nested(3), AXSubrole="AXStandardWindow"))

    assert read_teams_health(rig.app) == TeamsHealth(False, problems=(NO_RAIL,))


def test_a_second_window_without_an_app_bar_does_not_hide_the_main_one() -> None:
    popped_out = window("Alice Example", nested(3), AXSubrole="AXStandardWindow")
    rig = app_rig(popped_out, main_window(*APPS, who=profile()))

    assert read_teams_health(rig.app).working is True


def test_no_window_is_unknown_and_not_running_is_not_working() -> None:
    assert read_teams_health(app_rig().app) == TeamsHealth(None, problems=(NO_WINDOW,))
    closed = app_rig(running=False)
    assert read_teams_health(closed.app) == TeamsHealth(False, problems=(NOT_RUNNING,))
    assert closed.processes.launched == []


def test_missing_permission_is_reported() -> None:
    rig: AppRig = app_rig(main_window(*APPS))
    rig.backend.trusted = False

    health = read_teams_health(rig.app)

    assert health.working is False
    assert "Accessibility permission is missing" in health.problems[0]


def test_the_calendar_is_ready_only_with_its_button() -> None:
    ready = calendar_record(TeamsHealth(True, None, frozenset(APPS)))
    unpinned = calendar_record(TeamsHealth(True, None, frozenset({TeamsApp.CHAT})))
    unknown = calendar_record(TeamsHealth(None, problems=(NO_WINDOW,)))

    assert ready == {"calendar_ready": True, "calendar_problems": []}
    assert unpinned["calendar_ready"] is False
    assert "pin Calendar" in unpinned["calendar_problems"][0]
    assert unknown["calendar_ready"] is None
    assert unknown["calendar_problems"]
