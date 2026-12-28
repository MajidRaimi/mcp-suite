from __future__ import annotations

from dataclasses import dataclass
from datetime import tzinfo

from office_mcp.features.calendar.compose.availability import AvailabilityReader
from office_mcp.features.calendar.compose.ax import AxFormGateway, QuartzTypist
from office_mcp.features.calendar.compose.desk import ComposeDeps
from office_mcp.features.calendar.compose.gateway import Typist
from office_mcp.features.calendar.compose.service import EventWriter
from office_mcp.features.calendar.entry import calendar_scope
from office_mcp.features.calendar.factory import build_calendar_gateway
from office_mcp.features.calendar.locations import EventLocations
from office_mcp.features.teams.driver import TeamsDriver
from office_mcp.shared.drafts import TextGuard
from office_mcp.shared.runtime import Runtime


@dataclass(frozen=True)
class CalendarCompose:
    writer: EventWriter
    availability: AvailabilityReader
    zone: tzinfo


def build_calendar_compose(
    runtime: Runtime,
    teams: TeamsDriver,
    guard: TextGuard,
    typist: Typist | None = None,
) -> CalendarCompose:
    form = AxFormGateway(
        app=teams.app,
        teams=teams.gateway,
        text=teams.text,
        events=runtime.teams_events,
        typist=typist or QuartzTypist.load(),
        pasteboard=runtime.pasteboard,
        waiter=teams.waiter,
    )
    deps = ComposeDeps(
        form=form,
        calendar=build_calendar_gateway(teams),
        scope=calendar_scope(teams),
        waiter=teams.waiter,
        today=runtime.today,
        zone=teams.zone,
        recipients=runtime.recipients,
        guard=guard,
        locations=EventLocations(),
    )
    return CalendarCompose(EventWriter(deps), AvailabilityReader(deps), teams.zone)
