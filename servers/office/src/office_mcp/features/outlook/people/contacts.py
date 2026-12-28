from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass, replace
from typing import Any

from office_mcp.features.outlook.people.contact_book import FIELD_NAMES, ContactBook, ContactRow
from office_mcp.features.outlook.people.parse import EMAIL
from office_mcp.shared.errors import (
    ActionNotVerifiedError,
    AmbiguousTargetError,
    OfficeError,
    TargetError,
    TargetNotFoundError,
    error_text,
)
from office_mcp.shared.focus import FocusOutcome
from office_mcp.shared.results import ChangeResult, ChangeStatus
from office_mcp.shared.runner import Deadline
from office_mcp.shared.scope import ScopeFactory, ScopeOptions, UiScope
from office_mcp.shared.text import normalize
from office_mcp.shared.waiting import Waiter

SOURCE = "saved_contact"
EMAIL_FIELDS = ("personal_email", "work_email")
SAVE_SECONDS = 5.0
FOREGROUND = ScopeOptions(foreground=True)
LEAVE = "go back to Mail"
DISCARD = "discard the open contact"
UNSURE = "The contact may have been saved. Look it up with outlook_people before trying again."
NO_UNDO = "this server cannot remove a new contact; delete it in Outlook if it is not wanted"
OTHER_FORM = (
    "Outlook opened another contact than the chosen one, so it was discarded and nothing was saved"
)
NOTHING_GIVEN = "pass at least one field to save"


@dataclass(frozen=True)
class SavedContact:
    row: ContactRow
    fields: Mapping[str, str] | None = None

    def to_record(self) -> dict[str, Any]:
        details = self.fields or {}
        emails = [details[name] for name in EMAIL_FIELDS if details.get(name)]
        return {
            "name": self.row.name,
            "email": self.row.email or (emails[0] if emails else ""),
            "source": SOURCE,
            "phone": self.row.phone,
            "company": details.get("company") or self.row.company,
            "details": None if self.fields is None else dict(self.fields),
        }


class ContactService:
    def __init__(self, book: ContactBook, scopes: ScopeFactory, waiter: Waiter) -> None:
        self._book = book
        self._scopes = scopes
        self._waiter = waiter

    def lookup(self, query: str, limit: int, deadline: Deadline) -> list[SavedContact]:
        with self._scopes(FOREGROUND) as scope:
            scope.cleanup.push(LEAVE, self._book.leave)
            self._book.open()
            found = [row for row in self._book.rows() if matches(row, query)][: max(limit, 0)]
            scope.cleanup.push(DISCARD, self._book.discard)
            return [self._detailed(row, deadline) for row in found]

    def save(self, fields: Mapping[str, str], contact: str | None) -> ChangeResult:
        require_valid(fields, contact)
        with self._scopes(FOREGROUND) as scope:
            change = self._saved(scope, fields, contact)
        return replace(change, focus=scope.focus)

    def _saved(
        self, scope: UiScope, fields: Mapping[str, str], contact: str | None
    ) -> ChangeResult:
        scope.cleanup.push(LEAVE, self._book.leave)
        self._book.open()
        rows = self._book.rows()
        if contact is None:
            require_new(fields, rows)
        row = pick_contact(contact, rows) if contact is not None else None
        scope.cleanup.push(DISCARD, self._book.discard)
        if row is None:
            self._book.create()
        else:
            self._book.edit(row)
        before = self._book.fields() if row is not None else None
        if row is not None and before is not None and not shows_contact(row, before):
            raise ActionNotVerifiedError(OTHER_FORM)
        if before is not None and holds(before, fields):
            return result(row, before, before, ChangeStatus.UNCHANGED, scope.focus)
        for name, value in fields.items():
            self._book.fill(name, value)
        self._book.save()
        wanted = {**(before or {}), **fields}
        after, problem = self._checked(wanted)
        status = ChangeStatus.CHANGED if after is not None else ChangeStatus.UNCONFIRMED
        change = result(row, before, after, status, scope.focus, shown_name(wanted))
        return replace(change, notes=(*change.notes, *problem))

    def _checked(
        self, wanted: Mapping[str, str]
    ) -> tuple[Mapping[str, str] | None, tuple[str, ...]]:
        try:
            return self._read_back(wanted), ()
        except OfficeError as error:
            return None, (error_text(error),)

    def _detailed(self, row: ContactRow, deadline: Deadline) -> SavedContact:
        if deadline.expired():
            return SavedContact(row)
        self._book.edit(row)
        fields = self._book.fields()
        self._book.discard()
        return SavedContact(row, fields if shows_contact(row, fields) else None)

    def _read_back(self, wanted: Mapping[str, str]) -> Mapping[str, str] | None:
        self._waiter.until(lambda: not self._book.form_open(), SAVE_SECONDS)
        self._book.discard()
        name = shown_name(wanted)
        row = self._waiter.until(lambda: self._saved_row(name, wanted), SAVE_SECONDS)
        if row is None:
            return None
        self._book.edit(row)
        fields = self._book.fields()
        self._book.discard()
        return fields if holds(fields, wanted) else None

    def _saved_row(self, name: str, wanted: Mapping[str, str]) -> ContactRow | None:
        addresses = {wanted.get(field, "").casefold() for field in EMAIL_FIELDS} - {""}
        rows = [row for row in self._book.rows() if normalize(row.name) == normalize(name)]
        exact = [row for row in rows if row.email.casefold() in addresses]
        if len(exact) == 1:
            return exact[0]
        return rows[0] if len(rows) == 1 else None


def result(
    row: ContactRow | None,
    before: Mapping[str, str] | None,
    after: Mapping[str, str] | None,
    status: ChangeStatus,
    focus: FocusOutcome,
    name: str = "",
) -> ChangeResult:
    created = (NO_UNDO,) if row is None else ()
    unsure = (UNSURE,) if status is ChangeStatus.UNCONFIRMED else ()
    return ChangeResult(
        action="edit" if row is not None else "create",
        target=row.name if row is not None else name,
        before=before,
        after=after,
        status=status,
        notes=(*created, *unsure),
        focus=focus,
    )


def require_valid(fields: Mapping[str, str], contact: str | None) -> None:
    unknown = [name for name in fields if name not in FIELD_NAMES]
    if unknown or not fields:
        raise TargetError(NOTHING_GIVEN)
    if contact is None and not fields.get("first_name", "").strip():
        raise TargetError("a new contact needs first_name")
    for name in EMAIL_FIELDS:
        address = fields.get(name, "")
        if address and EMAIL.fullmatch(address) is None:
            raise TargetError(f"{name} is not a valid email address")


def require_new(fields: Mapping[str, str], rows: list[ContactRow]) -> None:
    addresses = {fields.get(name, "").casefold() for name in EMAIL_FIELDS} - {""}
    name = normalize(shown_name(fields))
    known = [
        row for row in rows if row.email.casefold() in addresses or normalize(row.name) == name
    ]
    if known:
        shown = known[0].email or known[0].name
        raise TargetError(f"{shown} is already saved as {known[0].name!r}; pass contact to edit it")


def pick_contact(wanted: str, rows: list[ContactRow]) -> ContactRow:
    target = normalize(wanted)
    found = [row for row in rows if target in (normalize(row.name), normalize(row.email))]
    if not found:
        raise TargetNotFoundError(f"no saved contact has the exact name or address {wanted!r}")
    if len(found) > 1:
        raise AmbiguousTargetError(
            f"{wanted!r} matches several saved contacts, so none was changed; pass the address",
            [row.email or row.name for row in found],
        )
    return found[0]


def matches(row: ContactRow, query: str) -> bool:
    wanted = normalize(query)
    return any(wanted in normalize(text) for text in (row.name, row.email, row.phone, row.company))


def holds(fields: Mapping[str, str], wanted: Mapping[str, str]) -> bool:
    return all(fields.get(name, "").strip() == value.strip() for name, value in wanted.items())


def shows_contact(row: ContactRow, fields: Mapping[str, str]) -> bool:
    addresses = {fields.get(name, "").casefold() for name in EMAIL_FIELDS} - {""}
    if row.email and not any(address in row.email.casefold() for address in addresses):
        return False
    listed = set(normalize(row.name).split())
    name = set(normalize(shown_name(fields)).split())
    if not name:
        company = normalize(fields.get("company", ""))
        return bool(row.email) or (bool(company) and company == normalize(row.name))
    return name <= listed or (bool(row.email) and not listed.isdisjoint(name))


def shown_name(fields: Mapping[str, str]) -> str:
    return " ".join(
        part for name in ("first_name", "last_name") if (part := fields.get(name, "").strip())
    )
