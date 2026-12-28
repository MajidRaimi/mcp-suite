from __future__ import annotations

from dataclasses import dataclass, field

from fakes.drivers import OutlookRig, outlook_rig
from office_mcp.features.outlook.people.contact_book import FIELD_NAMES, ContactRow
from office_mcp.features.outlook.people.contacts import ContactService
from office_mcp.shared.errors import ActionNotVerifiedError

BLANK = dict.fromkeys(FIELD_NAMES, "")


def saved(first: str, last: str, **fields: str) -> dict[str, str]:
    return {**BLANK, "first_name": first, "last_name": last, **fields}


@dataclass
class FakeContactBook:
    people: list[dict[str, str]] = field(default_factory=list)
    calls: list[str] = field(default_factory=list)
    saves: bool = True
    takes: bool = True
    draft: dict[str, str] | None = None
    position: int | None = None
    opens: int | None = None
    fails_after_save: bool = False
    saved_once: bool = False

    def open(self) -> None:
        self.calls.append("open")

    def leave(self) -> None:
        self.calls.append("leave")

    def rows(self) -> list[ContactRow]:
        return [
            ContactRow(
                f"{person['first_name']} {person['last_name']}".strip(),
                person["work_email"] or person["personal_email"],
                person["mobile_phone"],
                person["company"],
                index,
            )
            for index, person in enumerate(self.people)
        ]

    def edit(self, row: ContactRow) -> None:
        self.calls.append(f"edit:{row.name}")
        if self.fails_after_save and self.saved_once:
            raise ActionNotVerifiedError("the contact did not open")
        assert isinstance(row.handle, int)
        position = row.handle if self.opens is None else self.opens
        self.position, self.draft = position, dict(self.people[position])

    def create(self) -> None:
        self.calls.append("create")
        self.position, self.draft = None, dict(BLANK)

    def fields(self) -> dict[str, str]:
        assert self.draft is not None
        return dict(self.draft)

    def fill(self, name: str, value: str) -> None:
        assert self.draft is not None
        if not self.takes:
            raise ActionNotVerifiedError("Outlook did not take it")
        self.draft[name] = value

    def save(self) -> None:
        self.calls.append("save")
        self.saved_once = True
        assert self.draft is not None
        if self.saves and self.position is None:
            self.people.append(self.draft)
        elif self.saves and self.position is not None:
            self.people[self.position] = self.draft
        self.draft = None

    def discard(self) -> None:
        if self.draft is not None:
            self.calls.append("discard")
        self.draft = None

    def form_open(self) -> bool:
        return self.draft is not None


@dataclass
class ContactRig:
    service: ContactService
    book: FakeContactBook
    outlook: OutlookRig


def contact_rig(*people: dict[str, str]) -> ContactRig:
    rig = outlook_rig()
    book = FakeContactBook(list(people))
    return ContactRig(ContactService(book, rig.driver.scope, rig.driver.waiter), book, rig)
