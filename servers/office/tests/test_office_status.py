from __future__ import annotations

from typing import Any

from fakes.ax_backend import element
from fakes.drivers import OutlookRig, TeamsRig, outlook_rig, teams_rig
from fakes.teams_gateway import FakeTeamsGateway

from office_mcp.features.outlook.driver import OutlookDriver
from office_mcp.features.people.ax import NO_EXPLORER
from office_mcp.features.people.health import people_record
from office_mcp.features.teams.driver import TeamsDriver
from office_mcp.shared.errors import AccessibilityError
from office_mcp.tools import apps_record

HEALTH = {"outlook_working": None, "outlook_sign_in_needed": True, "outlook_problems": ["Sign in"]}


def status(outlook: OutlookDriver, teams: TeamsDriver) -> dict[str, Any]:
    return apps_record(outlook, teams, lambda: dict(HEALTH))


def rigs() -> tuple[OutlookRig, TeamsRig]:
    return outlook_rig(), teams_rig(FakeTeamsGateway([]))


def pin_explorer(rig: OutlookRig) -> None:
    rig.app.root.children[0].add(element("AXButton", AXHelp="Org Explorer"))


def test_status_reports_outlook_people_teams_and_calendar() -> None:
    outlook, teams = rigs()
    pin_explorer(outlook)

    record = status(outlook.driver, teams.driver)

    assert record["outlook_running"] is True
    assert record["outlook_working"] is None
    assert record["outlook_sign_in_needed"] is True
    assert record["people_ready"] is True
    assert record["teams_running"] is True
    assert record["teams_working"] is None
    assert record["calendar_ready"] is None
    assert record["accessibility"] is True


def test_closed_apps_are_reported_without_being_opened() -> None:
    outlook, teams = rigs()
    outlook.app.processes.pids.clear()
    teams.app.processes.pids.clear()

    record = status(outlook.driver, teams.driver)

    assert record["outlook_working"] is False
    assert record["outlook_problems"] == [
        "Microsoft Outlook is not running on this Mac. Open it and sign in."
    ]
    assert record["people_ready"] is None
    assert record["teams_working"] is False
    assert record["calendar_ready"] is None
    assert "outlook_account" not in record
    assert outlook.app.processes.launched == []
    assert teams.app.processes.launched == []


def test_one_part_that_cannot_be_read_does_not_hide_the_others() -> None:
    outlook, teams = rigs()

    def broken() -> list[object]:
        raise AccessibilityError("Teams did not answer")

    object.__setattr__(teams.driver.app, "windows", broken)

    record = status(outlook.driver, teams.driver)

    assert record["teams_working"] is None
    assert record["teams_problems"] == ["Teams did not answer"]
    assert record["calendar_ready"] is None
    assert record["people_ready"] is False


def test_people_need_org_explorer_in_the_side_bar() -> None:
    outlook, _teams = rigs()

    assert people_record(outlook.driver) == {
        "people_ready": False,
        "people_problems": [NO_EXPLORER],
    }
    outlook.app.root.attributes["AXWindows"] = []
    assert people_record(outlook.driver)["people_ready"] is None
