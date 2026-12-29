from __future__ import annotations

from office_mcp.features.calendar.ax import AxCalendar, CalendarAreaReader
from office_mcp.features.calendar.entry import calendar_scope
from office_mcp.features.calendar.layout import AxWindowNudge, QuartzSizes, SizeCodec
from office_mcp.features.calendar.nudge import KeystrokeNudge, QuartzTypist, TextNudge
from office_mcp.features.calendar.recent import RecentWeeks
from office_mcp.features.calendar.service import CalendarDeps, CalendarService
from office_mcp.features.teams.driver import TeamsDriver
from office_mcp.shared.drafts import TextGuard
from office_mcp.shared.runtime import Runtime


def build_calendar_gateway(
    teams: TeamsDriver, sizes: SizeCodec | None = None, nudge: TextNudge | None = None
) -> AxCalendar:
    return AxCalendar(
        teams.gateway,
        teams.text,
        teams.waiter,
        CalendarAreaReader(teams.app),
        AxWindowNudge(teams.app, teams.waiter, sizes or QuartzSizes()),
        nudge,
    )


def build_calendar(
    runtime: Runtime,
    teams: TeamsDriver,
    guard: TextGuard,
    recent: RecentWeeks | None = None,
) -> CalendarService:
    deps = CalendarDeps(
        gateway=build_calendar_gateway(
            teams, nudge=KeystrokeNudge(teams.app, teams.text, QuartzTypist.load)
        ),
        scope=calendar_scope(teams),
        waiter=teams.waiter,
        today=runtime.today,
        zone=teams.zone,
        recipients=runtime.recipients,
        guard=guard,
        recent=recent,
    )
    return CalendarService(deps)
