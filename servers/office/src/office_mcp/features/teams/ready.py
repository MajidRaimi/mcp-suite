from __future__ import annotations

from dataclasses import replace

from office_mcp.features.teams.gateway import TeamsGateway
from office_mcp.features.teams.rail import rail_ready
from office_mcp.shared.ax import ENHANCED_INTERFACE, AxApp, as_bool
from office_mcp.shared.errors import AccessibilityModeError
from office_mcp.shared.node import Node
from office_mcp.shared.waiting import Waiter

ENHANCED_WAIT = 3.0
RAIL_WAIT = 8.0
RAIL_POLL = 0.1
RENEWAL_GRACE = 0.3


def enhanced_now(app: AxApp) -> bool:
    return as_bool(app.attribute(app.application(), ENHANCED_INTERFACE)) is True


def confirm_enhanced(app: AxApp, waiter: Waiter) -> None:
    failures: list[AccessibilityModeError] = []

    def switch_on() -> bool | None:
        try:
            app.set_enhanced(True)
        except AccessibilityModeError as error:
            failures[:] = [error]
            return None
        return True

    if waiter.until(switch_on, ENHANCED_WAIT) is None:
        raise failures[0]


def renew_tree(app: AxApp, waiter: Waiter) -> None:
    app.set_enhanced(False)
    confirm_enhanced(app, waiter)


def await_rail(app: AxApp, gateway: TeamsGateway, waiter: Waiter) -> Node:
    latest: list[Node] = []

    def shown() -> bool:
        latest[:] = [gateway.snapshot()]
        if rail_ready(latest[0]):
            return True
        if not enhanced_now(app):
            confirm_enhanced(app, waiter)
        return False

    replace(waiter, poll=RAIL_POLL).until(shown, RAIL_WAIT)
    return latest[0]
