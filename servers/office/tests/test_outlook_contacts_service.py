from __future__ import annotations

import pytest
from fakes.clock import FakeClock
from fakes.p13_contacts import contact_rig, saved

from office_mcp.features.outlook.people.contact_book import ContactRow
from office_mcp.features.outlook.people.contacts import UNSURE, shows_contact
from office_mcp.shared.errors import ActionNotVerifiedError, OfficeError
from office_mcp.shared.runner import Deadline

ALICE = saved("Alice", "Example", work_email="alice@example.com", mobile_phone="+1 555 0100")
BOB = saved("Bob", "Sample", personal_email="bob@example.com", company="Contoso", notes="Pier 4")


def test_saved_contacts_are_found_with_all_details() -> None:
    rig = contact_rig(ALICE, BOB)

    found = rig.service.lookup("contoso", 8, Deadline.after(FakeClock(), 60))

    assert [contact.to_record() for contact in found] == [
        {
            "name": "Bob Sample",
            "email": "bob@example.com",
            "source": "saved_contact",
            "phone": "",
            "company": "Contoso",
            "details": BOB,
        }
    ]
    assert rig.book.calls == ["open", "edit:Bob Sample", "discard", "leave"]


def test_without_time_the_list_values_are_returned_alone() -> None:
    rig = contact_rig(ALICE)

    found = rig.service.lookup("alice", 8, Deadline.after(FakeClock(), 0))

    assert found[0].to_record()["details"] is None
    assert found[0].to_record()["phone"] == "+1 555 0100"
    assert rig.book.calls == ["open", "leave"]


def test_an_edit_changes_only_the_given_fields_and_can_be_undone() -> None:
    rig = contact_rig(ALICE, BOB)

    record = rig.service.save({"mobile_phone": "+1 555 0199"}, "ALICE@example.com").to_record()

    assert (record["status"], record["action"]) == ("changed", "edit")
    assert record["before"] == ALICE
    assert record["after"] == {**ALICE, "mobile_phone": "+1 555 0199"}
    assert rig.book.people[1] == BOB
    assert rig.book.calls[-1] == "leave"
    rig.service.save({"mobile_phone": record["before"]["mobile_phone"]}, "Alice Example")
    assert rig.book.people[0] == ALICE


def test_a_new_contact_is_read_back_and_cannot_be_undone_here() -> None:
    rig = contact_rig(ALICE)

    record = rig.service.save({"first_name": "Cara", "work_email": "cara@example.com"}, None)

    found = record.to_record()
    assert (found["status"], found["action"], found["target"]) == ("changed", "create", "Cara")
    assert found["before"] is None
    assert found["after"]["work_email"] == "cara@example.com"
    assert "cannot remove a new contact" in " ".join(found["notes"])


def test_the_same_values_are_not_saved_again() -> None:
    rig = contact_rig(ALICE)

    record = rig.service.save({"last_name": "Example"}, "Alice Example").to_record()

    assert record["status"] == "unchanged"
    assert "save" not in rig.book.calls


def test_a_save_that_is_not_seen_is_unconfirmed() -> None:
    rig = contact_rig(ALICE)
    rig.book.saves = False

    record = rig.service.save({"company": "Contoso"}, "Alice Example").to_record()

    assert (record["ok"], record["after"]) == (False, None)
    assert UNSURE in record["notes"]


def test_a_field_that_is_not_taken_discards_the_window() -> None:
    rig = contact_rig(ALICE)
    rig.book.takes = False

    with pytest.raises(ActionNotVerifiedError):
        rig.service.save({"company": "Contoso"}, "Alice Example")
    assert rig.book.calls[-2:] == ["discard", "leave"]
    assert rig.book.people == [ALICE]


@pytest.mark.parametrize(
    ("fields", "contact", "message"),
    [
        ({}, None, "at least one field"),
        ({"last_name": "Example"}, None, "needs first_name"),
        ({"first_name": "Al", "work_email": "not an address"}, None, "valid email"),
        ({"first_name": "Al", "work_email": "Alice@Example.com"}, None, "already saved"),
        ({"company": "Contoso"}, "Alice", "exact name or address"),
        ({"company": "Contoso"}, "Bob Sample", "several saved contacts"),
    ],
)
def test_unsafe_saves_are_refused(
    fields: dict[str, str], contact: str | None, message: str
) -> None:
    rig = contact_rig(ALICE, BOB, saved("Bob", "Sample", work_email="b2@example.com"))

    with pytest.raises(OfficeError, match=message):
        rig.service.save(fields, contact)
    assert "save" not in rig.book.calls


@pytest.mark.parametrize("contact", ["Alice Example", None])
def test_an_error_while_reading_back_leaves_the_save_unconfirmed(contact: str | None) -> None:
    rig = contact_rig(ALICE)
    rig.book.fails_after_save = True
    fields = {"company": "Contoso"} if contact else {"first_name": "Cara", "company": "Contoso"}

    record = rig.service.save(fields, contact).to_record()

    assert (record["ok"], record["status"], record["after"]) == (False, "unconfirmed", None)
    assert UNSURE in record["notes"]
    assert any("did not open" in note for note in record["notes"])
    assert record["target"] == ("Alice Example" if contact else "Cara")


def test_a_new_contact_never_repeats_an_exact_name() -> None:
    rig = contact_rig(ALICE)

    with pytest.raises(OfficeError, match="already saved"):
        rig.service.save({"first_name": "alice", "last_name": "Example"}, None)

    assert "create" not in rig.book.calls


@pytest.mark.parametrize("other", [BOB, {**ALICE, "work_email": "other@example.com"}])
def test_a_form_of_another_contact_is_discarded_untouched(other: dict[str, str]) -> None:
    rig = contact_rig(ALICE, other)
    rig.book.opens = 1

    with pytest.raises(ActionNotVerifiedError, match="another contact"):
        rig.service.save({"company": "Fabrikam"}, "alice@example.com")

    assert "save" not in rig.book.calls
    assert rig.book.people == [ALICE, other]
    assert rig.book.calls[-2:] == ["discard", "leave"]


def test_a_lookup_never_shows_the_details_of_another_contact() -> None:
    rig = contact_rig(ALICE, BOB)
    rig.book.opens = 1

    found = rig.service.lookup("alice", 8, Deadline.after(FakeClock(), 60))

    assert found[0].to_record()["details"] is None


def test_a_contact_that_only_has_a_company_is_still_its_own_form() -> None:
    firm = saved("", "", company="Contoso")

    assert shows_contact(ContactRow("Contoso", "", "", "Contoso"), firm)
    assert not shows_contact(ContactRow("Fabrikam", "", "", "Fabrikam"), firm)
