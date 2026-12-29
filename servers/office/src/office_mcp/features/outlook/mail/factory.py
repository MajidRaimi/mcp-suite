from __future__ import annotations

from collections.abc import Callable
from pathlib import Path

from office_mcp.features.outlook.actions.reactions import AxReactionPicker, ReactionService
from office_mcp.features.outlook.driver import OutlookDriver
from office_mcp.features.outlook.gateway import OutlookGateway
from office_mcp.features.outlook.keyboard import MailWindowMenus
from office_mcp.features.outlook.local.service import LocalMail
from office_mcp.features.outlook.mail.attachments import AttachmentService
from office_mcp.features.outlook.mail.downloads import PathDownloadsWatcher
from office_mcp.features.outlook.mail.message_files import MessageSaver
from office_mcp.features.outlook.mail.print_sheet import AxPrintSheet
from office_mcp.features.outlook.mail.reader import MailReader
from office_mcp.features.outlook.mail.refresh import Refresher
from office_mcp.features.outlook.mail.save_panel import AxSavePanel
from office_mcp.features.outlook.mail.search import AxSearchScope, SearchService
from office_mcp.features.outlook.mail.service import MailService
from office_mcp.features.outlook.message_facts import AxFactSource
from office_mcp.features.outlook.owner_address import owner_address
from office_mcp.features.outlook.people.factory import build_contacts
from office_mcp.features.outlook.people.service import AxSuggestions, PeopleService
from office_mcp.features.outlook.service import MenuUnreadMarker, OutlookService
from office_mcp.features.outlook.sorting import ListFilters, MenuFilterControl
from office_mcp.shared.menus import MenuBar
from office_mcp.shared.runtime import Runtime

DOWNLOADS = Path.home() / "Downloads"


def main_window(gateway: OutlookGateway) -> Callable[[], object]:
    def window() -> object:
        return gateway.main_probe().handle

    return window


def build_attachments(
    core: OutlookService, outlook: OutlookDriver, directory: Path | None
) -> AttachmentService | None:
    if directory is None:
        return None
    waiter = outlook.waiter
    watcher = PathDownloadsWatcher(DOWNLOADS, waiter.clock, waiter.sleep)
    panel = AxSavePanel(outlook.app, outlook.popups, waiter)
    return AttachmentService(
        core, outlook.gateway, outlook.popups, panel, watcher, directory, waiter
    )


def build_messages(
    core: OutlookService, outlook: OutlookDriver, menus: MenuBar, directory: Path | None
) -> MessageSaver | None:
    if directory is None:
        return None
    app, popups, waiter = outlook.app, outlook.popups, outlook.waiter
    return MessageSaver(
        core,
        menus,
        AxSavePanel(app, popups, waiter),
        AxPrintSheet(app, menus, popups, waiter),
        PathDownloadsWatcher(DOWNLOADS, waiter.clock, waiter.sleep),
        directory,
    )


def build_mail(
    runtime: Runtime, outlook: OutlookDriver, local: LocalMail | None = None
) -> MailService:
    gateway = outlook.gateway
    waiter = outlook.waiter
    window = main_window(gateway)
    menus = MailWindowMenus(outlook.app, window)
    core = OutlookService(
        gateway,
        outlook.rows,
        outlook.scope,
        waiter,
        runtime.today,
        runtime.now,
        MenuUnreadMarker(menus),
        outlook.notices,
        ListFilters(MenuFilterControl(outlook.app, window, menus), waiter),
    )
    search = SearchService(
        core, outlook.rows, gateway, AxSearchScope(outlook.app, window, outlook.popups, waiter)
    )
    people = PeopleService(
        AxSuggestions(outlook.app, window, outlook.events, waiter), outlook.scope, waiter
    )
    return MailService(
        core,
        search,
        people,
        MailReader(core, AxFactSource(outlook.app, window, menus)),
        build_attachments(core, outlook, runtime.settings.download_dir),
        owner_address(runtime.settings.owner_email, gateway),
        runtime.today,
        Refresher(core, gateway, outlook.rows.open_folder, menus, waiter),
        build_messages(core, outlook, menus, runtime.settings.download_dir),
        build_contacts(outlook),
        ReactionService(
            core,
            gateway,
            AxReactionPicker(outlook.app, gateway, waiter),
            runtime.recipients,
            waiter,
        ),
        local,
    )
