from __future__ import annotations

import time
from collections.abc import Callable
from dataclasses import dataclass
from functools import partial

from office_mcp.features.calendar.compose.factory import CalendarCompose, build_calendar_compose
from office_mcp.features.calendar.compose.tools import CalendarComposeTools
from office_mcp.features.calendar.factory import build_calendar
from office_mcp.features.calendar.forms import refuse_typed_work
from office_mcp.features.calendar.local.service import LocalCalendar
from office_mcp.features.calendar.recent import RecentWeeks
from office_mcp.features.calendar.service import CalendarService
from office_mcp.features.calendar.tools import CalendarTools
from office_mcp.features.outlook.actions.factory import build_actions
from office_mcp.features.outlook.actions.service import ActionsService
from office_mcp.features.outlook.actions.tools import ActionsTools
from office_mcp.features.outlook.compose.factory import build_compose
from office_mcp.features.outlook.compose.service import ComposeService
from office_mcp.features.outlook.compose.tools import ComposeTools
from office_mcp.features.outlook.drafts.factory import Drafts, build_drafts
from office_mcp.features.outlook.drafts.tools import DraftTools
from office_mcp.features.outlook.driver import OutlookDriver, build_outlook_driver
from office_mcp.features.outlook.mail.factory import build_mail
from office_mcp.features.outlook.mail.service import MailService
from office_mcp.features.outlook.mail.tools import MailTools
from office_mcp.features.outlook.owner_address import owner_address
from office_mcp.features.outlook.rows import RefRegistry
from office_mcp.features.outlook.settings.factory import OutlookSettings, build_outlook_settings
from office_mcp.features.outlook.settings.tools import OutlookSettingsTools
from office_mcp.features.people.factory import build_people
from office_mcp.features.people.service import PeopleService
from office_mcp.features.people.tools import PeopleTools
from office_mcp.features.persona.factory import build_persona, build_persona_guard
from office_mcp.features.persona.guard import PersonaGuard
from office_mcp.features.persona.render import send_rules_text
from office_mcp.features.persona.store import PersonaStore
from office_mcp.features.persona.tools import PersonaTools
from office_mcp.features.teams.driver import TeamsDriver, build_teams_driver
from office_mcp.features.teams.reading.factory import build_teams_reading
from office_mcp.features.teams.reading.service import TeamsReadingService
from office_mcp.features.teams.reading.tools import TeamsReadingTools
from office_mcp.features.teams.writing.factory import build_teams_writing
from office_mcp.features.teams.writing.service import TeamsWritingService
from office_mcp.features.teams.writing.tools import TeamsWritingTools
from office_mcp.local_reading import (
    ChangeStamps,
    LocalReading,
    build_local_reading,
    change_stamps,
)
from office_mcp.shared.errors import SettingsError
from office_mcp.shared.owner import Owner
from office_mcp.shared.registry import ToolSpec, enabled_specs, unknown_names
from office_mcp.shared.runner import Lazy, ProcessUiLock, Runner
from office_mcp.shared.runtime import Runtime, build_runtime
from office_mcp.shared.settings import Settings
from office_mcp.tools import OfficeTools

CONDITIONAL_TOOLS = frozenset({"outlook_save_attachment"})


@dataclass(frozen=True)
class Container:
    settings: Settings
    owner: Owner
    runner: Runner
    runtime: Lazy[Runtime]
    registry: RefRegistry
    outlook: Lazy[OutlookDriver]
    teams: Lazy[TeamsDriver]
    persona: PersonaStore
    persona_guard: PersonaGuard
    mail: Lazy[MailService]
    actions: Lazy[ActionsService]
    compose: Lazy[ComposeService]
    drafts: Lazy[Drafts]
    outlook_settings: Lazy[OutlookSettings]
    recent_weeks: RecentWeeks
    calendar: Lazy[CalendarService]
    calendar_compose: Lazy[CalendarCompose]
    people: Lazy[PeopleService]
    teams_reading: Lazy[TeamsReadingService]
    teams_writing: Lazy[TeamsWritingService]
    local: Lazy[LocalReading | None]

    def local_calendar(self) -> LocalCalendar | None:
        local = self.local.get()
        return local.calendar if local is not None else None

    def local_record(self) -> dict[str, object]:
        local = self.local.get()
        if local is None:
            return {"local_store": False}
        return {"local_store": True, **local.store.to_record()}

    def warm_up(self) -> None:
        if self.settings.local_store is None:
            return
        local = self.local.get()
        if local is not None:
            local.store.start()


def build_runner(settings: Settings, on_write: Callable[[], None]) -> Runner:
    lock = ProcessUiLock(settings.lock_file, time.monotonic, time.sleep)
    return Runner(
        lock,
        time.monotonic,
        settings.lock_timeout,
        settings.stale_after,
        on_write=on_write,
    )


def build_guarded_runtime(settings: Settings, outlook: Callable[[], OutlookDriver]) -> Runtime:
    runtime = build_runtime(settings)
    runtime.recipients.bind_own_address(
        lambda: owner_address(settings.owner_email, outlook().gateway)()
    )
    return runtime


def build_mail_with_drafts(
    runtime: Runtime,
    outlook: OutlookDriver,
    drafts: Lazy[Drafts],
    local: LocalReading | None,
) -> MailService:
    mail = build_mail(runtime, outlook, local.mail if local is not None else None)
    mail.bind_drafts(lambda: drafts.get().reader)
    return mail


def build_local(
    settings: Settings, runtime: Lazy[Runtime], outlook: Lazy[OutlookDriver], stamps: ChangeStamps
) -> LocalReading | None:
    if settings.local_store is None:
        return None
    return build_local_reading(settings.local_store, runtime.get(), outlook.get(), stamps)


def build_container(settings: Settings) -> Container:
    registry = RefRegistry()
    stamps = change_stamps(settings)
    runner = build_runner(settings, stamps.apps.mark)
    recent_weeks = RecentWeeks(
        time.monotonic, on_clear=stamps.calendar.mark, changed_ago=stamps.calendar.age
    )
    runtime = Lazy(lambda: build_guarded_runtime(settings, lambda: outlook.get()))
    outlook = Lazy(lambda: build_outlook_driver(runtime.get(), registry))
    teams = Lazy(lambda: build_teams_driver(runtime.get(), refuse_typed_work))
    local = Lazy(lambda: build_local(settings, runtime, outlook, stamps))
    persona = build_persona(settings)
    persona_guard = build_persona_guard(persona)
    drafts: Lazy[Drafts] = Lazy(lambda: build_drafts(compose.get(), outlook.get().gateway))
    mail = Lazy(lambda: build_mail_with_drafts(runtime.get(), outlook.get(), drafts, local.get()))
    compose = Lazy(lambda: build_compose(runtime.get(), outlook.get(), mail.get(), persona_guard))
    return Container(
        settings=settings,
        owner=Owner(settings.owner_name, settings.owner_email),
        runner=runner,
        runtime=runtime,
        registry=registry,
        outlook=outlook,
        teams=teams,
        persona=persona,
        persona_guard=persona_guard,
        mail=mail,
        actions=Lazy(lambda: build_actions(runtime.get(), outlook.get())),
        compose=compose,
        drafts=drafts,
        outlook_settings=Lazy(
            lambda: build_outlook_settings(
                runtime.get(),
                outlook.get(),
                persona_guard,
                owner_address(settings.owner_email, outlook.get().gateway),
            )
        ),
        recent_weeks=recent_weeks,
        calendar=Lazy(
            lambda: build_calendar(runtime.get(), teams.get(), persona_guard, recent_weeks)
        ),
        calendar_compose=Lazy(
            lambda: build_calendar_compose(runtime.get(), teams.get(), persona_guard)
        ),
        people=Lazy(lambda: build_people(runtime.get(), outlook.get())),
        teams_reading=Lazy(lambda: build_teams_reading(runtime.get(), teams.get(), runner.later)),
        teams_writing=Lazy(lambda: build_teams_writing(runtime.get(), teams.get(), persona_guard)),
        local=local,
    )


def all_specs(container: Container) -> list[ToolSpec]:
    runner = container.runner
    owner = container.owner
    rules = partial(send_rules_text, container.persona)
    return [
        *OfficeTools(container).specs(),
        *PersonaTools(runner, container.persona, container.persona_guard, owner).specs(),
        *MailTools(runner, container.mail, owner, container.settings).specs(),
        *ActionsTools(runner, container.actions, owner).specs(),
        *ComposeTools(runner, container.compose, owner, rules).specs(),
        *DraftTools(runner, container.drafts, owner, rules).specs(),
        *OutlookSettingsTools(runner, container.outlook_settings, owner).specs(),
        *PeopleTools(runner, container.people, owner).specs(),
        *CalendarTools(runner, container.calendar, owner, rules, container.local_calendar).specs(),
        *CalendarComposeTools(
            runner,
            container.calendar_compose,
            owner,
            rules,
            container.settings.tool_policy.opted_in("calendar_create"),
            container.recent_weeks.clear,
        ).specs(),
        *TeamsReadingTools(runner, container.teams_reading, owner).specs(),
        *TeamsWritingTools(runner, container.teams_writing, owner, rules).specs(),
    ]


def require_known_names(specs: list[ToolSpec], container: Container) -> None:
    unknown = [
        name
        for name in unknown_names(specs, container.settings.tool_policy)
        if name not in CONDITIONAL_TOOLS
    ]
    if unknown:
        raise SettingsError(
            "OFFICE_MCP_DISABLED_TOOLS, OFFICE_MCP_EXPERIMENTAL or OFFICE_MCP_UPFRONT_TOOLS "
            "names unknown tools: " + ", ".join(unknown)
        )


def exposed_specs(container: Container) -> list[ToolSpec]:
    specs = all_specs(container)
    require_known_names(specs, container)
    return enabled_specs(specs, container.settings.tool_policy)
