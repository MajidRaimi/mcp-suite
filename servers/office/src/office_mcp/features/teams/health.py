from __future__ import annotations

import re
from collections.abc import Sequence
from dataclasses import dataclass
from typing import Any

from office_mcp.features.teams.ax import STANDARD_WINDOW
from office_mcp.features.teams.rail import TeamsApp
from office_mcp.shared.ax import PERMISSION_HINT, AxApp
from office_mcp.shared.tree import find_all

PROFILE_ID = "idna-me-control-avatar-trigger"
RAIL_IDS = frozenset(app.value for app in TeamsApp)
LANDMARK_IDS = RAIL_IDS | {PROFILE_ID}
LANDMARK_DEPTH = 26
PRESENCE = re.compile(r"\bstatus (?P<presence>\S.*?)\s*$")
NOT_RUNNING = "Microsoft Teams is not running on this Mac. Open it and sign in."
NO_WINDOW = (
    "Teams is running without a window, so its state could not be checked. The next Teams or "
    "calendar tool opens one."
)
NO_RAIL = (
    "Teams shows no app bar, so no Teams or calendar tool can work. It may be signed out, still "
    "loading or asking something: look at Teams on the Mac."
)


@dataclass(frozen=True)
class TeamsHealth:
    working: bool | None
    presence: str | None = None
    apps: frozenset[TeamsApp] = frozenset()
    problems: tuple[str, ...] = ()

    def to_record(self) -> dict[str, Any]:
        return {
            "teams_working": self.working,
            "teams_presence": self.presence,
            "teams_problems": list(self.problems),
        }


@dataclass(frozen=True)
class Landmark:
    dom_id: str
    label: str


def read_teams_health(app: AxApp) -> TeamsHealth:
    if not app.trusted():
        return TeamsHealth(False, problems=(PERMISSION_HINT,))
    if not app.running():
        return TeamsHealth(False, problems=(NOT_RUNNING,))
    windows = [
        window for window in app.windows() if app.text(window, "AXSubrole") == STANDARD_WINDOW
    ]
    if not windows:
        return TeamsHealth(None, problems=(NO_WINDOW,))
    return health_of(max((landmarks(app, window) for window in windows), key=len))


def health_of(shown: Sequence[Landmark]) -> TeamsHealth:
    apps = frozenset(TeamsApp(item.dom_id) for item in shown if item.dom_id in RAIL_IDS)
    if not apps:
        return TeamsHealth(False, problems=(NO_RAIL,))
    return TeamsHealth(True, presence_in(shown), apps)


def presence_in(shown: Sequence[Landmark]) -> str | None:
    profile = next((item.label for item in shown if item.dom_id == PROFILE_ID), "")
    match = PRESENCE.search(profile)
    return match["presence"] if match is not None else None


def landmarks(app: AxApp, window: object) -> tuple[Landmark, ...]:
    found = find_all(
        app,
        window,
        lambda element: app.text(element, "AXDOMIdentifier") in LANDMARK_IDS,
        LANDMARK_DEPTH,
        limit=len(LANDMARK_IDS),
    )
    return tuple(
        Landmark(
            app.text(element, "AXDOMIdentifier"),
            app.text(element, "AXTitle") or app.text(element, "AXDescription"),
        )
        for element in found
    )
