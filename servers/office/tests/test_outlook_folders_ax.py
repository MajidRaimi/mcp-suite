from __future__ import annotations

import pytest
from fakes.ax_backend import FakeElement, element
from fakes.drivers import outlook_rig
from fakes.trees import menu_item

from office_mcp.features.outlook.folders.gateway import AxFolderPane
from office_mcp.shared.errors import ActionNotVerifiedError, OfficeError


def name_field(value: str, focused: bool) -> FakeElement:
    return element("AXTextField", AXValue=value, AXFocused=focused)


def folder_pane(*fields: FakeElement) -> tuple[AxFolderPane, FakeElement, list[str]]:
    rig = outlook_rig()
    main = rig.app.root.children[0]
    outline = element("AXOutline", *(element("AXRow", element("AXCell", kid)) for kid in fields))
    main.add(element("AXSplitGroup", element("AXScrollArea", outline)))
    pressed: list[str] = []
    items = [menu_item("Rename Folder"), menu_item("Move Folder...", enabled=False)]
    items.append(menu_item("Delete Folder"))
    menu = element("AXMenu", *items)

    def rename() -> None:
        pressed.append("Rename Folder")
        close()

    def close() -> None:
        menu.remove()

    items[0].actions["AXPress"] = rename
    items[2].actions["AXPress"] = lambda: pressed.append("Delete Folder")
    menu.actions["AXCancel"] = close

    def show() -> None:
        menu.alive = True
        outline.add(menu)

    outline.actions["AXShowMenu"] = show
    driver = rig.driver
    return AxFolderPane(driver.app, driver.gateway, driver.popups, lambda: main), main, pressed


def test_the_menu_tells_what_is_offered_and_is_closed_again() -> None:
    pane, main, pressed = folder_pane()

    assert pane.menu() == {"Rename Folder": True, "Move Folder...": False, "Delete Folder": True}
    pane.choose("Rename Folder")

    assert pressed == ["Rename Folder"]
    assert main.attributes["AXMain"] is True


def test_deleting_a_folder_is_never_pressed() -> None:
    pane, _, pressed = folder_pane()

    with pytest.raises(OfficeError):
        pane.choose("Delete Folder")
    assert pressed == []


def test_only_the_name_that_is_being_edited_is_changed() -> None:
    other, edited = name_field("Projects", False), name_field("Travel", True)
    confirmed: list[object] = []
    edited.actions["AXConfirm"] = lambda: confirmed.append(edited.attributes["AXValue"])
    pane, _, _ = folder_pane(other, edited)

    assert pane.edited_name() == "Travel"
    pane.enter_name("Trips")

    assert confirmed == ["Trips"]
    assert other.attributes["AXValue"] == "Projects"


def test_no_name_is_typed_when_none_is_open() -> None:
    pane, _, _ = folder_pane(name_field("Projects", False))

    with pytest.raises(ActionNotVerifiedError, match="did not open the name"):
        pane.enter_name("Trips")
