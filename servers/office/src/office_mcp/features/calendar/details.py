from __future__ import annotations

import re
from collections.abc import Iterable
from dataclasses import replace

from office_mcp.features.calendar.body import event_notes
from office_mcp.features.calendar.forms import form_field
from office_mcp.features.calendar.links import meeting_url
from office_mcp.features.calendar.models import (
    Attendee,
    AttendeeList,
    EventPage,
    MyResponse,
)
from office_mcp.features.calendar.parse import clean
from office_mcp.features.calendar.peek import CURLY_QUOTES, statics, texts
from office_mcp.features.calendar.tracking import PERSON_ROW, tracking_pane
from office_mcp.shared.node import Node
from office_mcp.shared.text import normalize

SERIES_START = "occurs "
LINK = "AXLink"
NAME_SEPARATOR = ", "
ANSWERED = re.compile(r'You responded "(?P<answer>[^"]+)"', re.IGNORECASE)
NOT_ANSWERED = "you didn't respond"
ANSWERS: dict[str, MyResponse] = {
    "accept": MyResponse.ACCEPTED,
    "accepted": MyResponse.ACCEPTED,
    "tentative": MyResponse.TENTATIVE,
    "tentatively accepted": MyResponse.TENTATIVE,
    "decline": MyResponse.DECLINED,
    "declined": MyResponse.DECLINED,
}
PICKED_LOCATION = re.compile(r"\d+ locations? selected: (?P<places>.+)")
LOCATION_PROMPTS = frozenset({"no location added", "add a room", "add a room or location"})
ONLINE_SWITCH = "microsoft teams meeting"
CHECKED = "1"


def field_lines(page: Node, name: str) -> list[str]:
    found = form_field(page, name)
    return texts(found) if found is not None else []


def page_subject(page: Node) -> str:
    found = form_field(page, "SUBJECT")
    if found is None:
        return ""
    typed = found.find(lambda node: node.role == "AXTextField" and bool(node.value.strip()))
    return clean(typed.value) if typed is not None else next(iter(texts(found)), "")


def page_time(page: Node) -> str:
    return next(iter(field_lines(page, "DATETIME")), "")


def series_pattern(page: Node) -> str:
    text = page_time(page)
    return text if text.casefold().startswith(SERIES_START) else ""


def page_location(page: Node) -> str:
    found = form_field(page, "LOCATION")
    if found is None:
        return ""
    for node in found.walk():
        picked = PICKED_LOCATION.search(clean(node.title or node.description))
        if picked is not None:
            return picked["places"]
    lines = [line for line in texts(found) if normalize(line) not in LOCATION_PROMPTS]
    return ", ".join(dict.fromkeys(lines))


def page_organizer(page: Node) -> str:
    found = form_field(page, "ORGANIZER")
    if found is None:
        return ""
    for node in found.walk():
        match = PERSON_ROW.fullmatch(clean(node.label()))
        if match is not None:
            return match["name"].strip()
    return ""


def page_response(page: Node) -> MyResponse:
    for line in statics(tracking_pane(page) or page):
        text = line.translate(CURLY_QUOTES)
        match = ANSWERED.fullmatch(text)
        if match is not None:
            return ANSWERS.get(normalize(match["answer"]), MyResponse.UNKNOWN)
        if text.casefold() == NOT_ANSWERED:
            return MyResponse.NOT_RESPONDED
    return MyResponse.UNKNOWN


def is_online(page: Node) -> bool:
    switch = page.find(
        lambda node: node.role == "AXCheckBox" and normalize(node.label()).endswith(ONLINE_SWITCH)
    )
    return switch is not None and switch.value == CHECKED


def links(page: Node) -> list[Node]:
    return [node for node in page.walk() if node.role == LINK]


def page_join_url(page: Node) -> str:
    shown = [text for link in links(page) for text in (link.title, link.description, link.help)]
    return meeting_url([*shown, event_notes(page)])


def listed_names(page: Node, known: Iterable[str]) -> list[str]:
    found = form_field(page, "ATTENDEES")
    group = found.find(lambda node: bool(node.title.strip())) if found is not None else None
    remaining = clean(group.title) if group is not None else ""
    for name in sorted(filter(None, known), key=len, reverse=True):
        remaining = re.sub(rf"(?:^|, ){re.escape(name)}(?=, |$)", "", remaining, count=1)
    return [name for name in remaining.split(NAME_SEPARATOR) if name.strip(" ,")]


def with_listed_names(tracked: AttendeeList, page: Node, organizer: str) -> AttendeeList:
    known = [person.name for person in tracked.people]
    names = listed_names(page, [*known, organizer])
    counted = tracked.responses.invited or 0
    if len(known) >= counted and not names:
        return tracked
    responses = replace(tracked.responses, invited=max(counted, len(known) + len(names)))
    if len(known) + len(names) != responses.invited:
        return AttendeeList(tracked.people, responses)
    added = tuple(Attendee(name, MyResponse.UNKNOWN, None) for name in names)
    return AttendeeList((*tracked.people, *added), responses)


def read_event_page(page: Node, attendees: AttendeeList) -> EventPage:
    organizer = page_organizer(page)
    return EventPage(
        subject=page_subject(page),
        time_text=page_time(page),
        location=page_location(page),
        organizer=organizer,
        my_response=page_response(page),
        online_meeting=is_online(page),
        notes=event_notes(page),
        attendees=with_listed_names(attendees, page, organizer),
        join_url=page_join_url(page),
        recurrence=series_pattern(page),
    )
