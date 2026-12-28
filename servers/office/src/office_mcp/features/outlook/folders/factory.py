from __future__ import annotations

from office_mcp.features.outlook.actions.ax import AxActions
from office_mcp.features.outlook.actions.move import Mover
from office_mcp.features.outlook.driver import OutlookDriver
from office_mcp.features.outlook.folders.gateway import AxFolderPane
from office_mcp.features.outlook.folders.service import FolderService


def build_folders(outlook: OutlookDriver) -> FolderService:
    gateway = outlook.gateway
    sheets = AxActions(
        outlook.app,
        outlook.windows,
        outlook.menus,
        outlook.popups,
        outlook.events,
        outlook.waiter,
    )
    pane = AxFolderPane(outlook.app, gateway, outlook.popups, lambda: gateway.main_probe().handle)
    mover = Mover(sheets, outlook.waiter, gateway.account, sheets)
    return FolderService(pane, mover, outlook.rows, outlook.scope, outlook.waiter)
