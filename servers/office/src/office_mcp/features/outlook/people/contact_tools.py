from __future__ import annotations

from typing import Annotated, Any

from pydantic import Field

from office_mcp.features.outlook.people.contacts import ContactService
from office_mcp.shared.owner import Owner
from office_mcp.shared.registry import (
    EXPERIMENTAL_PREFIX,
    Effect,
    Stability,
    ToolGroup,
    ToolSpec,
)
from office_mcp.shared.runner import Lazy, Runner

CONTACT_BUDGET = 60.0
Text = Annotated[str | None, Field(max_length=256)]
Notes = Annotated[str | None, Field(max_length=4000)]


class ContactTools:
    def __init__(self, runner: Runner, contacts: Lazy[ContactService], owner: Owner) -> None:
        self._runner = runner
        self._contacts = contacts
        self._owner = owner

    def specs(self) -> list[ToolSpec]:
        return [
            ToolSpec(
                "outlook_contact_save",
                self.outlook_contact_save,
                EXPERIMENTAL_PREFIX + outlook_contact_save(self._owner),
                ToolGroup.ORGANIZE,
                Effect.WRITES_LOCAL,
                Stability.EXPERIMENTAL,
            )
        ]

    def outlook_contact_save(
        self,
        first_name: Text = None,
        last_name: Text = None,
        personal_email: Text = None,
        work_email: Text = None,
        mobile_phone: Text = None,
        business_phone: Text = None,
        company: Text = None,
        notes: Notes = None,
        contact: Text = None,
    ) -> dict[str, Any]:
        given = {
            "first_name": first_name,
            "last_name": last_name,
            "personal_email": personal_email,
            "work_email": work_email,
            "mobile_phone": mobile_phone,
            "business_phone": business_phone,
            "company": company,
            "notes": notes,
        }
        fields = {name: value for name, value in given.items() if value is not None}
        return self._runner.write(
            lambda _: self._contacts.get().save(fields, contact).to_record(), CONTACT_BUDGET
        )


def outlook_contact_save(owner: Owner) -> str:
    return (
        f"Save one contact in {owner.possessive} Outlook contacts, only on their explicit "
        "request. Without `contact` it creates one, which needs `first_name`. With `contact`, an "
        "exact saved name or address, it changes only the fields that are given; an empty text "
        "clears a field. A new contact whose address or name is already saved is refused, "
        "and so is a name that matches two contacts. The contact is opened again to compare the "
        "fields. "
        "Returns `status`, `before` and `after` with all fields; saving the values from `before` "
        "undoes an edit. Contacts are never deleted here. If the status is unconfirmed, look the "
        "contact up with outlook_people and source contacts before trying again. Colleagues are in "
        "the company directory already, see people_search."
    )
