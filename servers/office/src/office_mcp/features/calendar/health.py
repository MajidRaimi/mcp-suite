from __future__ import annotations

from typing import Any

from office_mcp.features.teams.health import TeamsHealth
from office_mcp.features.teams.rail import TeamsApp

NO_CALENDAR = (
    "The Teams app bar has no Calendar button, so no calendar tool can open the calendar. In "
    "Teams open View more apps and pin Calendar."
)
TEAMS_FIRST = "The calendar is read through Teams, and Teams is not confirmed to work right now."


def calendar_record(teams: TeamsHealth) -> dict[str, Any]:
    if teams.working is not True:
        return record(None, TEAMS_FIRST)
    if TeamsApp.CALENDAR not in teams.apps:
        return record(False, NO_CALENDAR)
    return record(True)


def record(ready: bool | None, *problems: str) -> dict[str, Any]:
    return {"calendar_ready": ready, "calendar_problems": list(problems)}
