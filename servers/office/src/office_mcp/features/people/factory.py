from __future__ import annotations

from dataclasses import replace

from office_mcp.features.outlook.driver import OutlookDriver
from office_mcp.features.people.ax import AxPeople
from office_mcp.features.people.cache import ChartCache
from office_mcp.features.people.chart import ChartReader, Explorer
from office_mcp.features.people.finder import PeopleFinder
from office_mcp.features.people.service import PeopleDeps, PeopleService
from office_mcp.shared.runtime import Runtime

POLL_SECONDS = 0.2


def build_people(runtime: Runtime, outlook: OutlookDriver) -> PeopleService:
    waiter = replace(outlook.waiter, poll=POLL_SECONDS)
    gateway = AxPeople(outlook)
    explorer = Explorer(gateway, waiter)
    return PeopleService(
        PeopleDeps(
            gateway=gateway,
            finder=PeopleFinder(gateway, waiter),
            explorer=explorer,
            charts=ChartReader(gateway, explorer, waiter),
            cache=ChartCache(waiter.clock),
            scopes=outlook.scope,
            recipients=runtime.recipients,
            notices=outlook.notices,
            owner_email=runtime.settings.owner_email,
            now=runtime.now,
        )
    )
