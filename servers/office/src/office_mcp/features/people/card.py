from __future__ import annotations

import re
from collections.abc import Iterable, Iterator, Mapping

from office_mcp.features.people.labels import tidy
from office_mcp.features.people.models import ContactCard, Phone
from office_mcp.shared.node import Node

NAME_ID = "header_primary_text"
AVAILABILITY_AREA = "Availability area"
TEXT_AREA = "AXTextArea"
BUTTON = "AXButton"
ROW_ROLES = frozenset({BUTTON, "AXUnknown"})
COPY = "Copy "
LABEL_MARK = ": "
CURRENTLY = "currently: "
WORK_HOURS = "Work hours: "
DOT = " • "
LOCAL_TIME = re.compile(
    r"^(?:Local time for .+ is|It is) (?P<time>\d{1,2}:\d{2}(?:\s*[AP]M)?)\.\s*(?P<zone>.+?)\.?$",
    re.IGNORECASE,
)
PHONE_NUMBER = re.compile(r"^\+?\(?\d[\d\s().\-/]{4,}(?:\s*(?:x|ext\.?|#)\s*\d+)?$", re.IGNORECASE)
EMAIL_LABEL = "Email"
COMPANY_LABELS = ("Company",)
TITLE_LABELS = ("Job title",)
DEPARTMENT_LABELS = ("Department",)
OFFICE_LABELS = ("Work location", "Office", "Office location")
MANAGER_LABELS = ("Manager",)
TEXT_LABELS = frozenset(
    (*COMPANY_LABELS, *TITLE_LABELS, *DEPARTMENT_LABELS, *OFFICE_LABELS, *MANAGER_LABELS)
)


def parse_contact_card(window: Node) -> ContactCard | None:
    heading = window.find(lambda node: node.dom_id == NAME_ID)
    if heading is None:
        return None
    rows = list(contact_rows(window))
    fields = dict(reversed(rows))
    area = window.find(lambda node: node.description == AVAILABILITY_AREA)
    lines = availability_lines(area) if area is not None else []
    presence, availability = presence_of(lines)
    local_time, time_zone = clock_of(lines)
    return ContactCard(
        name=tidy(heading.value or heading.description),
        email=fields.get(EMAIL_LABEL),
        phones=tuple(phones_of(rows)),
        company=first_field(fields, COMPANY_LABELS),
        title=first_field(fields, TITLE_LABELS),
        department=first_field(fields, DEPARTMENT_LABELS),
        office=first_field(fields, OFFICE_LABELS),
        manager=first_field(fields, MANAGER_LABELS),
        presence=presence,
        availability=availability,
        working_from=working_from(lines),
        work_hours=work_hours_of(lines),
        local_time=local_time,
        time_zone=time_zone,
    )


def contact_rows(window: Node) -> Iterator[tuple[str, str]]:
    copies = {
        node.label().removeprefix(COPY)
        for node in window.walk()
        if node.role == BUTTON and node.label().startswith(COPY)
    }
    for node in window.walk():
        label, mark, value = tidy(node.description).partition(LABEL_MARK)
        if node.role in ROW_ROLES and mark and value and label in copies:
            yield label, value


def phones_of(rows: Iterable[tuple[str, str]]) -> list[Phone]:
    found = (
        Phone(label, value)
        for label, value in rows
        if label not in TEXT_LABELS and PHONE_NUMBER.fullmatch(value)
    )
    return list(dict.fromkeys(found))


def first_field(fields: Mapping[str, str], labels: Iterable[str]) -> str | None:
    return next((fields[label] for label in labels if fields.get(label)), None)


def availability_lines(area: Node) -> list[str]:
    lines = (tidy(node.description or node.value) for node in area.walk() if node.role == TEXT_AREA)
    return [line for line in lines if line]


def presence_of(lines: Iterable[str]) -> tuple[str | None, str | None]:
    current = next((line for line in lines if line.startswith(CURRENTLY)), None)
    if current is None:
        return None, None
    presence, _, availability = current.removeprefix(CURRENTLY).partition(DOT)
    return presence.strip() or None, availability.strip() or None


def work_hours_of(lines: Iterable[str]) -> str | None:
    found = (line.removeprefix(WORK_HOURS) for line in lines if line.startswith(WORK_HOURS))
    return next(found, None)


def clock_of(lines: Iterable[str]) -> tuple[str | None, str | None]:
    found = next((match for line in lines if (match := LOCAL_TIME.match(line))), None)
    return (found["time"], found["zone"]) if found is not None else (None, None)


def working_from(lines: Iterable[str]) -> str | None:
    known = (CURRENTLY, WORK_HOURS)
    others = (
        line for line in lines if not line.startswith(known) and LOCAL_TIME.match(line) is None
    )
    return next(others, None)
