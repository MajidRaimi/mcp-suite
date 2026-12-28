from __future__ import annotations

from collections.abc import Callable

import pytest
from fakes.ax_backend import FakeElement, element
from fakes.events import RecordingEvents
from fakes.trees import AppRig, app_rig, popup_menu, window

from office_mcp.features.outlook.popups import OutlookPopupMenus


def popups(rig: AppRig) -> OutlookPopupMenus:
    return OutlookPopupMenus(rig.app, RecordingEvents(), rig.app.waiter)


def adds(parent: FakeElement, child: FakeElement) -> Callable[[], int]:
    def act() -> int:
        parent.add(child)
        return 0

    return act


def mail_list(count: int) -> FakeElement:
    rows = [element("AXRow", element("AXCell", element("AXGroup"))) for _ in range(count)]
    return element("AXTable", *rows, AXDescription="Message List")


def test_looking_for_menus_never_goes_inside_the_mail_rows(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    table = mail_list(200)
    rig = app_rig(window("Inbox", table))
    menu = popup_menu("Flag")
    table.actions["AXShowMenu"] = adds(table, menu)
    current = popups(rig)
    inner = [cell for row in table.children for cell in row.children]
    asked: list[object] = []
    copy = rig.backend.copy

    def watched(target: object, name: str) -> tuple[int, object]:
        asked.append(target)
        return copy(target, name)

    monkeypatch.setattr(rig.backend, "copy", watched)
    current.close()
    opened = current.open(table)

    assert opened.handle is menu
    assert not any(cell is target for cell in inner for target in asked)


def test_a_menu_opened_on_a_row_is_found_inside_that_row() -> None:
    table = mail_list(3)
    row = table.children[1]
    menu = popup_menu("Flag")
    row.actions["AXShowMenu"] = adds(row.children[0], menu)
    rig = app_rig(window("Inbox", table))

    assert popups(rig).open(row).handle is menu


def test_a_menu_in_another_window_is_still_found() -> None:
    table = mail_list(3)
    holder = window("")
    menu = popup_menu("Flag")
    table.actions["AXShowMenu"] = adds(holder, menu)
    rig = app_rig(window("Inbox", table), holder)

    assert popups(rig).open(table).handle is menu
