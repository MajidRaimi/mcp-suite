from __future__ import annotations

from dataclasses import dataclass

import pytest
from fakes.ax_backend import FakeElement, element
from fakes.drivers import OutlookRig, outlook_rig
from fakes.trees import menu_bar, menu_item

from office_mcp.features.outlook.settings.ax import AxSettingsWindow
from office_mcp.features.outlook.settings.errors import (
    PageNotLoadedError,
    SettingsWindowOpenError,
)
from office_mcp.features.outlook.settings.pages import Page
from office_mcp.shared.errors import CleanupError


@dataclass
class Rig:
    outlook: OutlookRig
    gateway: AxSettingsWindow
    shown: FakeElement
    closes: bool = True

    def windows(self) -> list[object]:
        found = self.outlook.app.root.attributes["AXWindows"]
        assert isinstance(found, list)
        return found


def settings_rig(first_page: str = "General", picks: bool = True) -> Rig:
    outlook = outlook_rig()
    shown = element("AXWindow", AXTitle=first_page, AXIdentifier="SettingsIdentifier")
    rig = Rig(outlook, AxSettingsWindow(outlook.driver), shown)

    def close() -> None:
        if rig.closes:
            rig.windows().remove(shown)
            shown.alive = False

    def show(page: str) -> None:
        if picks:
            shown.attributes["AXTitle"] = page

    def side_row(page: str) -> FakeElement:
        row = element("AXRow", element("AXCell", element("AXStaticText", AXValue=page)))
        row.on_set["AXSelected"] = lambda _value: show(page)
        return row

    close_button = element("AXButton", AXSubrole="AXCloseButton")
    close_button.actions["AXPress"] = close
    sidebar = element(
        "AXOutline", *(side_row(page.value) for page in Page), AXDescription="Sidebar"
    )
    shown.add(
        close_button,
        element(
            "AXSplitGroup",
            element("AXScrollArea", sidebar),
            element("AXSplitter"),
            element("AXGroup", element("AXStaticText", AXValue="page body")),
        ),
    )
    items = {"Tools": ["Rules...", "Automatic Replies..."], "Outlook": ["Settings\u2026"]}
    menus: list[tuple[str, list[FakeElement]]] = []
    for title, names in items.items():
        entries = [menu_item(name) for name in names]
        for entry in entries:
            entry.actions["AXPress"] = lambda: rig.windows().append(shown)
        menus.append((title, entries))
    bar = menu_bar(*menus)
    outlook.app.root.add(bar, shown)
    outlook.app.root.attributes["AXMenuBar"] = bar
    return rig


def test_a_page_without_its_own_menu_is_picked_in_the_sidebar() -> None:
    rig = settings_rig()

    rig.gateway.open(Page.READING)
    content = rig.gateway.content(Page.READING)

    assert content is not None
    assert content.text() == "page body"
    assert rig.gateway.content(Page.JUNK) is None


def test_the_direct_menu_page_needs_no_sidebar() -> None:
    rig = settings_rig(first_page="Rules")

    rig.gateway.open(Page.RULES)

    assert rig.outlook.app.backend.sets_of("AXSelected") == []


def test_another_page_in_front_is_an_error() -> None:
    rig = settings_rig(picks=False)

    with pytest.raises(PageNotLoadedError, match="Reading"):
        rig.gateway.open(Page.READING)


def test_closing_is_checked() -> None:
    rig = settings_rig()
    rig.gateway.open(Page.READING)

    with pytest.raises(SettingsWindowOpenError):
        rig.gateway.require_closed()
    rig.gateway.close()
    rig.gateway.require_closed()


def test_a_window_that_stays_open_is_reported() -> None:
    rig = settings_rig()
    rig.gateway.open(Page.READING)
    rig.closes = False

    with pytest.raises(CleanupError, match="stayed open"):
        rig.gateway.close()
