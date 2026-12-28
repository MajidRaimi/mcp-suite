from __future__ import annotations

from office_mcp.features.outlook.compose.gateway import ComposeSurface
from office_mcp.features.outlook.compose.surface import SurfaceFinder
from office_mcp.features.outlook.keyboard import make_main, take_keyboard
from office_mcp.shared.ax import AxApp

NOT_ACTIVE = (
    "another Outlook window keeps the menus, so nothing was pressed in this mail; close it or try "
    "again"
)


def activate(app: AxApp, finder: SurfaceFinder, surface: ComposeSurface) -> None:
    if surface.inline:
        take_keyboard(app, surface.window, finder.body_area(surface), NOT_ACTIVE)
        return
    make_main(app, surface.window, NOT_ACTIVE)
