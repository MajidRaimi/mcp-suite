from __future__ import annotations

import re
from collections.abc import Callable, Iterator
from dataclasses import dataclass
from datetime import date, timedelta
from enum import StrEnum

from office_mcp.features.calendar.compose.dates import long_date
from office_mcp.features.calendar.links import meeting_url
from office_mcp.features.calendar.peek import CURLY_QUOTES
from office_mcp.shared.errors import ElementNotFoundError
from office_mcp.shared.node import STATIC_TEXT, Node
from office_mcp.shared.recipients import normalize_email
from office_mcp.shared.text import normalize

PAGE_TITLE = re.compile(r"^Calendar - (?P<owner>.+) - Outlook$")
SECTION_ID = re.compile(r"^EVENT_\w+?_(?P<section>[A-Z]+)$")
WEB_AREA = "AXWebArea"
DIALOG = "AXApplicationDialog"
REGION = "AXLandmarkRegion"
MENU = "AXMenu"
MENU_ITEM = "AXMenuItem"
BUTTON = "AXButton"
POPUP = "AXPopUpButton"
CHECKBOX = "AXCheckBox"
COMBO = "AXComboBox"
TEXT_FIELD = "AXTextField"
TEXT_AREA = "AXTextArea"
TOOLBAR = "AXToolbar"
LIST = "AXList"
LINK = "AXLink"
FORM_COMMANDS = "event form commands"
NEW_EVENT = "create a new event"
CLOSE = "close"
BACK = "back"
NEXT_DAY = "go to next day"
OPEN_SCHEDULER = frozenset({"open scheduler", "open scheduling assistant"})
SCHEDULING_GRID = "scheduling grid"
EVENT_BODY = "event body"
TEAMS_SWITCH = "microsoft teams meeting"
START_DATE = "start date"
START_TIME = "start time"
END_DATE = "end date"
END_TIME = "end time"
START_ZONE = "start time zone"
END_ZONE = "end time zone"
TIME_ZONE = "time zone"
ALL_DAY = "all day"
PILL_CLASS = "personaPill"
PRIMARY_ACTION = "__primaryActionButton"
CHECKED = "1"
JOIN_LINK = "action.join_link"
SUGGESTION = re.compile(r"^(?P<name>.*?) - (?P<address>\S+@\S+) (?P<index>\d+) of (?P<total>\d+)$")
LOCATION_SELECTED = re.compile(r"\d+ locations? selected: (?P<value>.+)$")
RSVP_COMMANDS = frozenset({"accept", "decline", "rsvp with note", "propose new time"})
SERIES_COMMANDS = frozenset({"view series", "edit series"})
OCCURRENCE_HEADING = re.compile(r" - (?:event|meeting) instance(?: - |$)")
PROMPT_PREFIX = "discard"
PROMPT_BUTTONS = frozenset({"ok", "discard"})


class Section(StrEnum):
    SUBJECT = "SUBJECT"
    REQUIRED = "REQUIRED"
    OPTIONAL = "OPTIONAL"
    ATTENDEES = "ATTENDEES"
    DATETIME = "DATETIME"
    LOCATION = "LOCATION"


class Stage(StrEnum):
    GRID = "grid"
    FORM = "form"
    TIME_EDITOR = "time_editor"
    SCHEDULER = "scheduler"
    PROMPT = "prompt"
    OTHER = "other"


@dataclass(frozen=True)
class Suggestion:
    name: str
    address: str
    index: int
    total: int

    def only(self, address: str) -> bool:
        exact = normalize_email(self.address) == normalize_email(address)
        return exact and self.index == 1 and self.total == 1


def folded(node: Node) -> str:
    return normalize(node.label().translate(CURLY_QUOTES))


def find_page(root: Node) -> Node | None:
    return root.find(
        lambda node: node.role == WEB_AREA and PAGE_TITLE.match(node.title) is not None
    )


def page_owner(page: Node) -> str:
    match = PAGE_TITLE.match(page.title)
    return match["owner"].strip() if match is not None else ""


def dialogs(page: Node) -> list[Node]:
    return [node for node in page.walk() if DIALOG in (node.subrole, node.role)]


def section(root: Node, name: Section) -> Node | None:
    def matches(node: Node) -> bool:
        found = SECTION_ID.match(node.dom_id)
        return found is not None and found["section"] == name.value

    return root.find(matches)


def combo(root: Node, label: str) -> Node | None:
    return root.find(lambda node: node.role == COMBO and folded(node) == label)


def labelled(root: Node, role: str, labels: frozenset[str]) -> Node | None:
    return root.find(lambda node: node.role == role and folded(node) in labels)


def form_dialog(page: Node) -> Node | None:
    return next((node for node in dialogs(page) if section(node, Section.SUBJECT)), None)


def time_editor(page: Node) -> Node | None:
    return next((node for node in dialogs(page) if is_time_editor(node)), None)


def is_time_editor(node: Node) -> bool:
    if command_bar(node) is not None or section(node, Section.SUBJECT) is not None:
        return False
    return combo(node, START_DATE) is not None


def scheduler_dialog(page: Node) -> Node | None:
    return next((node for node in dialogs(page) if is_scheduler(node)), None)


def is_scheduler(node: Node) -> bool:
    return command_bar(node) is not None and scheduling_grid(node) is not None


def scheduling_grid(root: Node) -> Node | None:
    return root.find(lambda node: node.role == "AXGroup" and folded(node) == SCHEDULING_GRID)


def command_bar(root: Node) -> Node | None:
    return root.find(lambda node: node.role == TOOLBAR and folded(node) == FORM_COMMANDS)


def discard_prompt(page: Node) -> Node | None:
    return next((node for node in dialogs(page) if folded(node).startswith(PROMPT_PREFIX)), None)


def prompt_button(prompt: Node) -> Node | None:
    return labelled(prompt, BUTTON, PROMPT_BUTTONS)


def new_event_button(page: Node) -> Node | None:
    return page.find(lambda node: node.role == BUTTON and folded(node).startswith(NEW_EVENT))


def stage_of(page: Node) -> Stage:
    found: tuple[tuple[Callable[[Node], Node | None], Stage], ...] = (
        (discard_prompt, Stage.PROMPT),
        (form_dialog, Stage.FORM),
        (time_editor, Stage.TIME_EDITOR),
        (scheduler_dialog, Stage.SCHEDULER),
    )
    for find, stage in found:
        if find(page) is not None:
            return stage
    if dialogs(page):
        return Stage.OTHER
    return Stage.GRID if new_event_button(page) is not None else Stage.OTHER


def outside_regions(node: Node) -> Iterator[Node]:
    if node.subrole == REGION:
        return
    yield node
    for child in node.children:
        yield from outside_regions(child)


def close_button(dialog: Node) -> Node | None:
    return next(
        (node for node in outside_regions(dialog) if node.role == BUTTON and folded(node) == CLOSE),
        None,
    )


def heading(dialog: Node) -> str:
    for node in dialog.walk():
        if node.role == TOOLBAR:
            break
        if node.role == STATIC_TEXT and node.value.strip():
            return " ".join(node.value.split())
    return ""


def title_field(form: Node) -> Node | None:
    found = section(form, Section.SUBJECT)
    return found.find(lambda node: node.role == TEXT_FIELD) if found is not None else None


def attendee_field(form: Node, name: Section) -> Node | None:
    found = section(form, name)
    return found.find(lambda node: node.role == TEXT_AREA) if found is not None else None


def pills(form: Node, name: Section) -> list[Node]:
    found = section(form, name)
    if found is None:
        return []
    return [node for node in found.walk() if PILL_CLASS in node.classes]


def suggestion(form: Node, name: Section) -> Suggestion | None:
    found = section(form, name)
    if found is None:
        return None
    for node in found.walk():
        if node.role != STATIC_TEXT:
            continue
        match = SUGGESTION.match(" ".join(node.value.split()))
        if match is not None:
            return Suggestion(
                match["name"], match["address"], int(match["index"]), int(match["total"])
            )
    return None


def when_button(form: Node) -> Node | None:
    found = section(form, Section.DATETIME)
    if found is None:
        return None
    return found.find(lambda node: node.role == BUTTON and any(map(str.isdigit, node.label())))


def pane_day(form: Node) -> date | None:
    button = form.find(lambda node: node.role == BUTTON and folded(node).startswith(NEXT_DAY))
    following = long_date(button.label()) if button is not None else None
    return None if following is None else following - timedelta(days=1)


def body_field(form: Node) -> Node | None:
    return form.find(lambda node: node.role == TEXT_AREA and folded(node) == EVENT_BODY)


def has_join_block(form: Node) -> bool:
    body = body_field(form)
    return body is not None and body.find(lambda node: JOIN_LINK in node.dom_id) is not None


def join_link(form: Node) -> str:
    body = body_field(form)
    if body is None:
        return ""
    links = [node for node in body.walk() if node.role == LINK and JOIN_LINK in node.dom_id]
    return meeting_url(text for node in links for text in (node.title, node.description, node.help))


def teams_switch(form: Node) -> Node | None:
    return form.find(lambda node: node.role == CHECKBOX and folded(node).endswith(TEAMS_SWITCH))


def location_field(form: Node) -> Node | None:
    found = section(form, Section.LOCATION)
    return found.find(lambda node: node.role == COMBO) if found is not None else None


def location_tags(form: Node) -> list[Node]:
    found = section(form, Section.LOCATION)
    if found is None:
        return []
    return [
        item
        for holder in found.walk()
        if holder.role == LIST
        for item in holder.walk()
        if item.role == BUTTON and item.label()
    ]


def location_text(form: Node) -> str:
    tags = location_tags(form)
    if tags:
        return "; ".join(tag.label() for tag in tags)
    field = location_field(form)
    match = LOCATION_SELECTED.search(field.label()) if field is not None else None
    if match is None:
        return field.value.strip() if field is not None else ""
    shown = match["value"].strip()
    return "" if normalize(shown) == TEAMS_SWITCH else shown


def command_buttons(dialog: Node, labels: frozenset[str]) -> list[Node]:
    bar = command_bar(dialog)
    if bar is None:
        return []
    return [node for node in bar.walk() if node.role == BUTTON and folded(node) in labels]


def action_button(form: Node, labels: frozenset[str]) -> Node | None:
    found = command_buttons(form, labels)
    primary = [node for node in found if node.dom_id.endswith(PRIMARY_ACTION)]
    if len(primary) == 1:
        return primary[0]
    return found[0] if len(found) == 1 else None


def answers_invitation(form: Node) -> bool:
    return bool(command_buttons(form, RSVP_COMMANDS))


def series_button(form: Node) -> Node | None:
    return labelled(form, BUTTON, SERIES_COMMANDS)


def is_occurrence(form: Node) -> bool:
    return (
        series_button(form) is not None
        or OCCURRENCE_HEADING.search(normalize(heading(form))) is not None
    )


def toolbar_popup(form: Node, matches: Callable[[str], bool]) -> Node | None:
    bar = command_bar(form)
    if bar is None:
        return None
    return bar.find(lambda node: node.role == POPUP and matches(folded(node)))


def is_complete(form: Node) -> bool:
    parts = (
        title_field(form),
        attendee_field(form, Section.REQUIRED),
        when_button(form),
        location_field(form),
        body_field(form),
        teams_switch(form),
        toolbar_popup(form, bool),
    )
    return all(part is not None for part in parts)


def menu_item(page: Node, label: str) -> Node | None:
    for menu in (node for node in page.walk() if node.role == MENU):
        found = menu.find(lambda node: node.role == MENU_ITEM and folded(node) == label)
        if found is not None:
            return found
    return None


def checked(node: Node) -> bool:
    return node.value == CHECKED


def visible_labels(page: Node, limit: int = 12) -> str:
    shown: list[str] = []
    for dialog in dialogs(page):
        for node in dialog.walk():
            text = node.value if node.role == STATIC_TEXT else node.label()
            if node.role in (STATIC_TEXT, BUTTON) and text.strip() and text not in shown:
                shown.append(" ".join(text.split())[:80])
    return "; ".join(shown[:limit])


def required[T](found: T | None, what: str) -> T:
    if found is None:
        raise ElementNotFoundError(f"the Teams event form has no {what}")
    return found
