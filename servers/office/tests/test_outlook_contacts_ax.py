from __future__ import annotations

import pytest
from fakes.ax_backend import FakeElement, element
from fakes.drivers import outlook_rig
from fakes.trees import window

from office_mcp.features.outlook.people.contact_book import (
    FIELD_NAMES,
    AxContactBook,
    ContactRow,
)
from office_mcp.shared.errors import ActionNotVerifiedError


def table_row(name: str, email: str, phone: str, company: str) -> FakeElement:
    values = (f"{name} shown", email, phone, "", company)
    cells = [element("AXCell", AXDescription=value) for value in values]
    cells[0].add(element("AXImage", AXDescription=name))
    return element("AXRow", *cells)


def contact_window(log: list[str], windows: list[FakeElement]) -> FakeElement:
    save = element("AXButton", AXHelp="Save this contact")
    discard = element("AXButton", AXHelp="Discard the changes to this contact")
    fields = [
        element("AXTextArea" if name == "Notes" else "AXTextField", AXDescription=name, AXValue="")
        for name in FIELD_NAMES.values()
    ]
    form = window("New Contact", element("AXGroup", save, discard), element("AXGroup", *fields))

    def close(name: str) -> None:
        log.append(name)
        windows.remove(form)

    save.actions["AXPress"] = lambda: close("save")
    discard.actions["AXPress"] = lambda: close("discard")
    return form


def book(
    failure: int | None = None, follows: bool = True
) -> tuple[AxContactBook, list[str], list[FakeElement]]:
    rig = outlook_rig()
    root = rig.app.root
    windows = root.attributes["AXWindows"]
    assert isinstance(windows, list)
    main = windows[0]
    log: list[str] = []
    row = table_row("Alice Example", "alice@example.com", "+1 555 0100", "Contoso")
    edit = element("AXButton", AXHelp="Edit contact")
    table = element("AXTable", row, AXDescription="Contact List", AXRows=[row])
    if follows:
        row.on_set["AXSelected"] = lambda value: table.attributes.update(
            AXSelectedRows=[row] if value else []
        )
    main.add(element("AXGroup", edit), element("AXSplitGroup", element("AXScrollArea", table)))

    def show() -> int | None:
        windows.append(contact_window(log, windows))
        return failure

    new = element("AXButton", AXHelp="Create new contact")
    edit.actions["AXPress"] = show
    new.actions["AXPress"] = show
    main.add(new)
    driver = rig.driver
    return AxContactBook(driver.app, driver.gateway, lambda: main), log, windows


def test_the_list_gives_name_address_phone_and_company() -> None:
    contacts, _, _ = book()

    assert contacts.rows() == [
        ContactRow("Alice Example", "alice@example.com", "+1 555 0100", "Contoso")
    ]


def test_a_contact_is_opened_filled_and_discarded() -> None:
    contacts, log, windows = book()

    contacts.edit(contacts.rows()[0])
    contacts.fill("company", "Contoso")
    fields = contacts.fields()
    contacts.discard()

    assert (fields["company"], fields["notes"]) == ("Contoso", "")
    assert log == ["discard"]
    assert len(windows) == 1
    assert not contacts.form_open()


def test_a_contact_that_the_owner_has_open_is_left_alone() -> None:
    contacts, log, _ = book()
    contacts.create()

    with pytest.raises(ActionNotVerifiedError, match="already open"):
        contacts.open()
    assert log == []


def test_a_button_that_reports_a_failure_but_works_is_accepted() -> None:
    contacts, _, _ = book(failure=-25200)

    contacts.edit(contacts.rows()[0])

    assert contacts.form_open()


def test_edit_is_not_pressed_before_the_list_shows_the_selection() -> None:
    contacts, _, _ = book(follows=False)

    with pytest.raises(ActionNotVerifiedError, match="did not select"):
        contacts.edit(contacts.rows()[0])

    assert not contacts.form_open()
