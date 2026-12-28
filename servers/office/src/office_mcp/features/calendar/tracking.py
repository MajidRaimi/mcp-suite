from __future__ import annotations

import re
from collections.abc import Iterator
from dataclasses import dataclass, field

from office_mcp.features.calendar.models import Attendee, AttendeeList, MyResponse, Responses
from office_mcp.features.calendar.parse import clean
from office_mcp.features.calendar.peek import CURLY_QUOTES
from office_mcp.shared.node import Node
from office_mcp.shared.text import normalize

TRACKING_PANE = "tracking pane"
OUTLINE_ROW = "AXRow"
GROUP_ROW = re.compile(r"(?P<kind>[^\d:]+): (?P<count>\d+)")
PERSON_ROW = re.compile(r"Open Profile Card for (?P<name>.*?), Status: ?(?P<kind>[^,]*)")
REQUIRED: dict[str, bool] = {"required": True, "optional": False}
GROUP_STATES: dict[str, MyResponse] = {
    "accepted": MyResponse.ACCEPTED,
    "tentative": MyResponse.TENTATIVE,
    "declined": MyResponse.DECLINED,
    "didn't respond": MyResponse.NOT_RESPONDED,
    "no response": MyResponse.NOT_RESPONDED,
}


@dataclass(frozen=True)
class TrackedPerson:
    name: str
    required: bool | None


@dataclass
class Tracker:
    counts: dict[MyResponse, int] = field(default_factory=dict)
    people: dict[TrackedPerson, MyResponse] = field(default_factory=dict)

    def read(self, page: Node) -> int:
        before = len(self.people) + len(self.counts)
        group: MyResponse | None = None
        for row in tracked_rows(page):
            label = row_label(row)
            header = GROUP_ROW.fullmatch(label)
            state = GROUP_STATES.get(normalize(header["kind"])) if header is not None else None
            if header is not None and state is not None:
                self.counts[state] = int(header["count"])
                group = state
                continue
            person = tracked_person(label)
            if person is None:
                continue
            group = self.people.get(person, group)
            if group is not None:
                self.people.setdefault(person, group)
        return len(self.people) + len(self.counts) - before

    @property
    def expected(self) -> int:
        return sum(self.counts.values())

    def attendees(self) -> AttendeeList:
        people = tuple(
            Attendee(person.name, state, person.required) for person, state in self.people.items()
        )
        if not self.counts:
            return AttendeeList(people)
        return AttendeeList(
            people,
            Responses(
                accepted=self.counts.get(MyResponse.ACCEPTED, 0),
                tentative=self.counts.get(MyResponse.TENTATIVE, 0),
                declined=self.counts.get(MyResponse.DECLINED, 0),
                not_responded=self.counts.get(MyResponse.NOT_RESPONDED, 0),
                invited=self.expected,
            ),
        )


def tracking_pane(page: Node) -> Node | None:
    return page.find(lambda node: normalize(node.title or node.description) == TRACKING_PANE)


def tracked_rows(page: Node) -> Iterator[Node]:
    pane = tracking_pane(page)
    if pane is None:
        return
    yield from (node for node in pane.walk() if node.role == OUTLINE_ROW)


def last_row(page: Node) -> Node | None:
    rows = list(tracked_rows(page))
    return rows[-1] if rows else None


def row_label(row: Node) -> str:
    return clean(row.label()).translate(CURLY_QUOTES)


def tracked_person(label: str) -> TrackedPerson | None:
    match = PERSON_ROW.fullmatch(label)
    if match is None or not match["name"].strip():
        return None
    return TrackedPerson(match["name"].strip(), REQUIRED.get(normalize(match["kind"])))
