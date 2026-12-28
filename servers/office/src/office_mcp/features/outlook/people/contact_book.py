from __future__ import annotations

from collections.abc import Callable, Mapping
from dataclasses import dataclass, field
from typing import Protocol

from office_mcp.features.outlook.gateway import OutlookGateway
from office_mcp.features.outlook.window import OutlookModule
from office_mcp.shared.ax import (
    AX_CANNOT_COMPLETE,
    AX_FAILURE,
    AxApp,
    as_bool,
    as_sequence,
)
from office_mcp.shared.errors import (
    ActionNotVerifiedError,
    ElementNotFoundError,
    UiTimeoutError,
)
from office_mcp.shared.node import Node
from office_mcp.shared.tree import find

FIELD_NAMES: Mapping[str, str] = {
    "first_name": "First Name",
    "last_name": "Last Name",
    "personal_email": "Personal Email",
    "work_email": "Work Email",
    "mobile_phone": "Mobile Phone",
    "business_phone": "Business Phone",
    "company": "Company",
    "notes": "Notes",
}
UNCERTAIN_PRESS = frozenset({AX_FAILURE, AX_CANNOT_COMPLETE})
NEW_HELP = "Create new contact"
CONTACT_LIST = "Contact List"
EDIT_HELP = "Edit contact"
SAVE_HELP = "Save this contact"
DISCARD_HELP = "Discard the changes to this contact"
FIELD_ROLES = frozenset({"AXTextField", "AXTextArea"})
NAME_COLUMN, EMAIL_COLUMN, PHONE_COLUMN, COMPANY_COLUMN = 0, 1, 2, 4
LIST_DEPTH = 14
FORM_DEPTH = 6
LIST_SECONDS = 4.0
FORM_SECONDS = 5.0
NOT_SELECTED = "Outlook did not select the chosen contact, so it was not opened"
FORM_OPEN = (
    "a contact is already open for editing in Outlook; save or discard it there, then try again"
)


@dataclass(frozen=True)
class ContactRow:
    name: str
    email: str
    phone: str
    company: str
    handle: object = field(default=None, repr=False, compare=False)


class ContactBook(Protocol):
    def open(self) -> None: ...

    def leave(self) -> None: ...

    def rows(self) -> list[ContactRow]: ...

    def edit(self, row: ContactRow) -> None: ...

    def create(self) -> None: ...

    def fields(self) -> dict[str, str]: ...

    def fill(self, name: str, value: str) -> None: ...

    def save(self) -> None: ...

    def discard(self) -> None: ...

    def form_open(self) -> bool: ...


class AxContactBook:
    def __init__(
        self,
        app: AxApp,
        gateway: OutlookGateway,
        window: Callable[[], object],
    ) -> None:
        self._app = app
        self._gateway = gateway
        self._window = window

    def open(self) -> None:
        if self._form() is not None:
            raise ActionNotVerifiedError(FORM_OPEN)
        self._gateway.show_module(OutlookModule.PEOPLE)
        self._app.waiter.require(
            self._list,
            lambda: UiTimeoutError("the contact list of Outlook did not open"),
            LIST_SECONDS,
        )
        self._app.waiter.settle(lambda: len(self._list_rows()))

    def leave(self) -> None:
        self._gateway.show_module(OutlookModule.MAIL)

    def rows(self) -> list[ContactRow]:
        return [contact_row(self._app.snapshot(row), row) for row in self._list_rows()]

    def edit(self, row: ContactRow) -> None:
        for other in as_sequence(self._app.attribute(self._list(), "AXSelectedRows")):
            self._app.set_attribute(other, "AXSelected", False)
        self._app.set_attribute(row.handle, "AXSelected", True)
        self._app.waiter.require(
            lambda: self._only_selected(row.handle) or None,
            lambda: ActionNotVerifiedError(NOT_SELECTED),
            LIST_SECONDS,
        )
        self._press(self._window(), EDIT_HELP, "Outlook does not offer Edit for this contact")
        self._wait_form()

    def _only_selected(self, handle: object) -> bool:
        selected = list(as_sequence(self._app.attribute(self._list(), "AXSelectedRows")))
        return len(selected) == 1 and self._app.same(selected[0], handle)

    def _press(self, window: object, text: str, failure: str) -> None:
        button = self._app.waiter.require(
            lambda: self._enabled_button(window, text),
            lambda: ElementNotFoundError(failure),
            LIST_SECONDS,
        )
        self._app.perform(button, "AXPress", text, tolerate=UNCERTAIN_PRESS)

    def _enabled_button(self, window: object, text: str) -> object | None:
        button = self._button(window, text)
        if button is None or as_bool(self._app.attribute(button, "AXEnabled")) is False:
            return None
        return button

    def create(self) -> None:
        self._press(self._window(), NEW_HELP, "Outlook does not offer a new contact")
        self._wait_form()

    def fields(self) -> dict[str, str]:
        form = self._require_form()
        found: dict[str, str] = {}
        for name in FIELD_NAMES:
            element = self._field(form, name)
            found[name] = self._app.text(element, "AXValue").strip() if element is not None else ""
        return found

    def fill(self, name: str, value: str) -> None:
        label = FIELD_NAMES[name]
        element = self._field(self._require_form(), name)
        if element is None:
            raise ElementNotFoundError(f"the contact window has no field {label!r}")
        self._app.set_attribute(element, "AXFocused", True)
        self._app.set_attribute(element, "AXValue", value)
        if self._app.text(element, "AXValue").strip() != value.strip():
            raise ActionNotVerifiedError(f"Outlook did not take the new {label}")

    def save(self) -> None:
        self._press(self._require_form(), SAVE_HELP, "the contact window offers no Save")

    def discard(self) -> None:
        form = self._form()
        if form is None:
            return
        button = self._button(form, DISCARD_HELP)
        if button is not None:
            self._app.perform(button, "AXPress", DISCARD_HELP, tolerate=UNCERTAIN_PRESS)
        self._app.waiter.require(
            lambda: self._form() is None,
            lambda: UiTimeoutError(
                "a contact window stayed open in Outlook; discard it on the Mac"
            ),
            FORM_SECONDS,
        )

    def form_open(self) -> bool:
        return self._form() is not None

    def _wait_form(self) -> None:
        self._app.waiter.require(
            self._form,
            lambda: UiTimeoutError("the contact did not open for editing"),
            FORM_SECONDS,
        )

    def _form(self) -> object | None:
        return next(
            (
                window
                for window in self._app.windows()
                if self._button(window, SAVE_HELP) is not None
                and self._button(window, DISCARD_HELP) is not None
            ),
            None,
        )

    def _require_form(self) -> object:
        form = self._form()
        if form is None:
            raise ElementNotFoundError("no contact is open for editing in Outlook")
        return form

    def _field(self, form: object, name: str) -> object | None:
        label = FIELD_NAMES[name]
        return find(
            self._app,
            form,
            lambda element: (
                self._app.text(element, "AXRole") in FIELD_ROLES
                and self._app.text(element, "AXDescription") == label
            ),
            FORM_DEPTH,
        )

    def _button(self, window: object, text: str) -> object | None:
        return find(
            self._app,
            window,
            lambda element: (
                self._app.text(element, "AXRole") == "AXButton"
                and self._app.text(element, "AXHelp") == text
            ),
            FORM_DEPTH,
            prune=lambda element: self._app.text(element, "AXRole") in ("AXTable", "AXOutline"),
        )

    def _list(self) -> object | None:
        return find(
            self._app,
            self._window(),
            lambda element: (
                self._app.text(element, "AXRole") == "AXTable"
                and self._app.text(element, "AXDescription") == CONTACT_LIST
            ),
            LIST_DEPTH,
        )

    def _list_rows(self) -> list[object]:
        table = self._list()
        return list(as_sequence(self._app.attribute(table, "AXRows"))) if table is not None else []


def contact_row(row: Node, handle: object) -> ContactRow:
    cells = [cell.label() for cell in row.children if cell.role == "AXCell"]
    texts = [*cells, *([""] * (COMPANY_COLUMN + 1 - len(cells)))]
    names = [node.label() for node in row.walk() if node.role == "AXImage"]
    return ContactRow(
        name=names[0] if names else texts[NAME_COLUMN],
        email=texts[EMAIL_COLUMN],
        phone=texts[PHONE_COLUMN],
        company=texts[COMPANY_COLUMN],
        handle=handle,
    )
