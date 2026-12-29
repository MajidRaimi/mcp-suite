from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass
from datetime import tzinfo
from functools import partial

from office_mcp.features.teams.ax import TEAMS_APP_NAME, TEAMS_BUNDLE, AxTeams
from office_mcp.features.teams.chats.opener import ChatOpener
from office_mcp.features.teams.chats.service import ChatService
from office_mcp.features.teams.gateway import TeamsGateway
from office_mcp.features.teams.looks import ActionLog, LoggedBackend, LoggedEvents, SharedLooks
from office_mcp.features.teams.ready import RENEWAL_GRACE, renew_tree
from office_mcp.features.teams.scope import TeamsScope
from office_mcp.features.teams.whole_tree import WholeTrees, system_copier
from office_mcp.shared.ax import ENHANCED_INTERFACE, AccessMode, AxApp, as_bool
from office_mcp.shared.focus import FocusPolicy, Workspace
from office_mcp.shared.node import Node
from office_mcp.shared.runtime import Runtime
from office_mcp.shared.scope import ScopeOptions
from office_mcp.shared.text_input import TextWriter
from office_mcp.shared.waiting import Waiter


def nothing_unfinished(_root: Node) -> None:
    return None


def presses_unknown() -> int | None:
    return None


@dataclass(frozen=True)
class TeamsDriver:
    app: AxApp
    gateway: TeamsGateway
    chats: ChatService
    opener: ChatOpener
    text: TextWriter
    workspace: Workspace
    waiter: Waiter
    zone: tzinfo
    focus: FocusPolicy
    refuse_unfinished: Callable[[Node], None] = nothing_unfinished
    presses: Callable[[], int | None] = presses_unknown

    def scope(self, options: ScopeOptions) -> TeamsScope:
        return TeamsScope(self, options)

    def renew(self) -> None:
        renew_tree(self.app, self.waiter)

    def renew_and_wait(self) -> None:
        self.renew()
        self.waiter.sleep(RENEWAL_GRACE)


def reset_stale_enhanced(app: AxApp) -> bool:
    if not app.trusted() or not app.running():
        return False
    if as_bool(app.attribute(app.application(), ENHANCED_INTERFACE)) is not True:
        return False
    app.set_enhanced(False)
    return True


def build_teams_driver(
    runtime: Runtime, refuse_unfinished: Callable[[Node], None] | None = None
) -> TeamsDriver:
    waiter = runtime.waiter
    log = ActionLog()
    events = LoggedEvents(runtime.teams_events, log)
    app = AxApp(
        LoggedBackend(runtime.backend, log),
        runtime.processes,
        TEAMS_BUNDLE,
        TEAMS_APP_NAME,
        waiter,
        AccessMode.WEB,
    )
    trees = WholeTrees(app, system_copier(runtime.backend))
    screen = AxTeams(app, events, waiter, trees)
    gateway = SharedLooks(screen, log, waiter.clock)
    chats = ChatService(gateway, runtime.today, waiter)
    settings = runtime.settings
    reset_stale_enhanced(app)
    return TeamsDriver(
        app=app,
        gateway=gateway,
        chats=chats,
        opener=ChatOpener(
            gateway, chats, waiter, partial(renew_tree, app, waiter), screen.child_count
        ),
        text=TextWriter(app, events, runtime.pasteboard, waiter),
        workspace=runtime.workspace,
        waiter=waiter,
        zone=settings.zone.info,
        focus=FocusPolicy(settings.restore_frontmost, settings.idle_seconds),
        refuse_unfinished=refuse_unfinished or nothing_unfinished,
        presses=lambda: log.presses,
    )
