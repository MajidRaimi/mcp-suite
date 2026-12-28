from __future__ import annotations

from dataclasses import asdict, dataclass, replace
from enum import StrEnum
from typing import Any

from office_mcp.shared.recipients import normalize_email


class Section(StrEnum):
    MANAGERS = "managers"
    DIRECT_REPORTS = "direct_reports"
    PEERS = "peers"
    WORKS_WITH = "works_with"


@dataclass(frozen=True)
class DirectoryHit:
    name: str
    email: str
    title: str | None = None
    department: str | None = None

    @property
    def address(self) -> str:
        return normalize_email(self.email)

    def describe(self) -> str:
        return f"{self.name} <{self.email}>"

    def to_record(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(frozen=True)
class Resolved:
    hit: DirectoryHit
    notes: tuple[str, ...] = ()


@dataclass(frozen=True)
class SearchOutcome:
    query: str
    people: tuple[DirectoryHit, ...]
    may_have_more: bool
    notes: tuple[str, ...] = ()

    def to_record(self) -> dict[str, Any]:
        return {
            "query": self.query,
            "count": len(self.people),
            "people": [person.to_record() for person in self.people],
            "may_have_more": self.may_have_more,
            "notes": list(self.notes),
        }


@dataclass(frozen=True)
class OrgPerson:
    name: str
    title: str | None = None
    department: str | None = None
    reports: int | None = None
    direct_reports: int | None = None
    reports_to: str | None = None
    presence: str | None = None
    location: str | None = None
    shown: str | None = None

    @property
    def detailed(self) -> bool:
        return self.shown is None

    def to_record(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(frozen=True)
class OrgRequest:
    peers: bool = True
    reports: bool = True


@dataclass(frozen=True)
class OrgChart:
    person: OrgPerson
    email: str | None
    managers: tuple[OrgPerson, ...]
    direct_reports: tuple[OrgPerson, ...] | None
    peers: tuple[OrgPerson, ...] | None
    works_with: tuple[OrgPerson, ...]
    truncated: tuple[Section, ...]
    read_at: str
    cached: bool = False
    notes: tuple[str, ...] = ()

    def from_cache(self) -> OrgChart:
        return replace(self, cached=True)

    def to_record(self) -> dict[str, Any]:
        return {
            "person": {**self.person.to_record(), "email": self.email},
            Section.MANAGERS.value: people_records(self.managers),
            Section.DIRECT_REPORTS.value: people_records(self.direct_reports),
            Section.PEERS.value: people_records(self.peers),
            Section.WORKS_WITH.value: people_records(self.works_with),
            "truncated": [section.value for section in self.truncated],
            "read_at": self.read_at,
            "cached": self.cached,
            "notes": list(self.notes),
        }


@dataclass(frozen=True)
class Phone:
    label: str
    number: str

    def to_record(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(frozen=True)
class ContactCard:
    name: str
    email: str | None = None
    phones: tuple[Phone, ...] = ()
    company: str | None = None
    title: str | None = None
    department: str | None = None
    office: str | None = None
    manager: str | None = None
    presence: str | None = None
    availability: str | None = None
    working_from: str | None = None
    work_hours: str | None = None
    local_time: str | None = None
    time_zone: str | None = None

    @property
    def looks_like_a_person(self) -> bool:
        return any((self.title, self.department, self.company, self.manager))

    def to_record(self) -> dict[str, Any]:
        return {**asdict(self), "phones": [phone.to_record() for phone in self.phones]}


@dataclass(frozen=True)
class Profile:
    card: ContactCard
    notes: tuple[str, ...] = ()

    def to_record(self) -> dict[str, Any]:
        return {**self.card.to_record(), "notes": list(self.notes)}


def people_records(people: tuple[OrgPerson, ...] | None) -> list[dict[str, Any]] | None:
    return None if people is None else [person.to_record() for person in people]
