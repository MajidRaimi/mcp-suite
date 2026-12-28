from __future__ import annotations

import re
from collections import Counter
from dataclasses import dataclass
from datetime import date, tzinfo

from office_mcp.features.calendar.models import CalendarEvent, DateRange
from office_mcp.features.calendar.parse import (
    JUMP_SUFFIX,
    MONTH_NAMES,
    build_event,
    clean,
    month_range,
    parse_event_title,
    parse_range_label,
    parse_shown_label,
    parse_view_label,
)
from office_mcp.shared.node import STATIC_TEXT, Node
from office_mcp.shared.text import normalize

WEB_AREA = "AXWebArea"
TITLE_BOX = "AXTextField"
CALENDAR_AREA = re.compile(r"Calendar - (?P<owner>.+) - Outlook")
LANDMARK_MAIN = "AXLandmarkMain"
LANDMARK_NAVIGATION = "AXLandmarkNavigation"
CALENDAR_VIEW_PREFIX = "calendar view"
VIEW_PICKER_PREFIX = "change the view of your calendar"
PREVIOUS_WEEK_PREFIX = "go to previous week"
NEXT_WEEK_PREFIX = "go to next week"
PREVIOUS_MONTH_PREFIX = "go to previous month"
NEXT_MONTH_PREFIX = "go to next month"
TODAY_PREFIX = "go to today"
TOOLBAR_OVERFLOW = "CalendarSurfaceToolbar_OverflowMenu"
DATE_PICKER_PREFIX = "date selection"
PICKER_MONTH = re.compile(
    r"(?P<month>[A-Za-z]{3,9}) (?P<year>\d{4}), select to change the month", re.IGNORECASE
)
LOADED = re.compile(r"Loaded (?P<count>\d+) events? in \d+ selected calendars? (?P<range>.+)")
WEEK_VIEW = "week"
BUTTON_ROLES = frozenset({"AXButton", "AXPopUpButton", "AXMenuButton"})
OPTION_ROLES = frozenset(
    {
        "AXMenuItem",
        "AXMenuItemRadio",
        "AXRadioButton",
        "AXButton",
        "AXCheckBox",
        "AXCell",
        "AXRow",
        "AXStaticText",
    }
)
MENU_ROLES = frozenset({"AXMenu", "AXList", "AXListBox"})


@dataclass(frozen=True)
class LoadedStatus:
    count: int
    range: DateRange


def folded_label(node: Node) -> str:
    return normalize(node.label())


def area_owner(title: str) -> str | None:
    match = CALENDAR_AREA.fullmatch(clean(title))
    return match["owner"] if match is not None else None


def calendar_area(root: Node) -> Node | None:
    return root.find(
        lambda node: node.role == WEB_AREA and area_owner(node.title or node.label()) is not None
    )


def calendar_owner(root: Node) -> str:
    area = calendar_area(root)
    return area_owner(area.title or area.label()) or "" if area is not None else ""


def calendar_view(root: Node) -> Node | None:
    return root.find(
        lambda node: (
            LANDMARK_MAIN in (node.role, node.subrole)
            and folded_label(node).startswith(CALENDAR_VIEW_PREFIX)
        )
    )


def title_box(root: Node) -> Node | None:
    grid = calendar_view(root)
    return grid.find(lambda node: node.role == TITLE_BOX) if grid is not None else None


def starts_with_words(node: Node, words: str) -> bool:
    label = folded_label(node)
    return label == words or label.startswith((f"{words} ", f"{words},"))


def toolbar_button(root: Node, prefix: str) -> Node | None:
    return root.find(
        lambda node: (
            node.role in BUTTON_ROLES
            and starts_with_words(node, prefix)
            and parse_event_title(node.label()) is None
        )
    )


def view_picker(root: Node) -> Node | None:
    return toolbar_button(root, VIEW_PICKER_PREFIX)


def shown_view(root: Node) -> str | None:
    picker = view_picker(root)
    return parse_view_label(picker.label()) if picker is not None else None


def range_button(root: Node) -> Node | None:
    return root.find(lambda node: node.role in BUTTON_ROLES and JUMP_SUFFIX in clean(node.label()))


def shown_text(root: Node) -> str:
    button = range_button(root)
    return clean(button.label()).split(JUMP_SUFFIX)[0] if button is not None else ""


def shown_range(root: Node) -> DateRange | None:
    button = range_button(root)
    return parse_shown_label(button.label()) if button is not None else None


def is_toolbar_folded(root: Node) -> bool:
    overflow = root.find(lambda node: node.dom_id == TOOLBAR_OVERFLOW)
    return overflow is not None and (shown_range(root) is None or shown_view(root) is None)


def loaded_status(root: Node) -> LoadedStatus | None:
    for node in root.walk():
        if node.role != STATIC_TEXT:
            continue
        match = LOADED.match(clean(node.value))
        shown = parse_range_label(match["range"]) if match is not None else None
        if match is not None and shown is not None:
            return LoadedStatus(int(match["count"]), shown)
    return None


def date_picker(root: Node) -> Node | None:
    return root.find(
        lambda node: (
            LANDMARK_NAVIGATION in (node.role, node.subrole)
            and folded_label(node).startswith(DATE_PICKER_PREFIX)
        )
    )


def picker_month(picker: Node) -> date | None:
    for node in picker.walk():
        match = PICKER_MONTH.match(clean(node.label())) if node.role in BUTTON_ROLES else None
        shown = month_range(int(match["year"]), match["month"]) if match is not None else None
        if shown is not None:
            return shown.first
    return None


def day_button(picker: Node, day: date) -> Node | None:
    wanted = f"{day.day}, {MONTH_NAMES[day.month - 1]}, {day.year}"
    return picker.find(lambda node: node.role in BUTTON_ROLES and folded_label(node) == wanted)


def view_option(root: Node, view: str) -> Node | None:
    wanted = normalize(view)
    for menu in (node for node in root.walk() if node.role in MENU_ROLES):
        found = menu.find(lambda node: is_option(node, wanted))
        if found is not None:
            return found
    return None


def is_option(node: Node, wanted: str) -> bool:
    return node.role in OPTION_ROLES and starts_with_words(node, wanted)


def event_buttons(root: Node, zone: tzinfo) -> list[tuple[CalendarEvent, Node]]:
    found: list[tuple[CalendarEvent, Node]] = []
    for node in (calendar_view(root) or root).walk():
        if node.role != "AXButton":
            continue
        event = build_event(node.title or node.label(), zone)
        if event is not None:
            found.append((event, node))
    return without_segments(root, found)


def without_segments(
    root: Node, buttons: list[tuple[CalendarEvent, Node]]
) -> list[tuple[CalendarEvent, Node]]:
    copies = Counter(event.id for event, _node in buttons)
    status = loaded_status(root)
    if status is None or status.range != shown_range(root) or status.count < len(copies):
        return buttons
    surplus = len(buttons) - status.count
    kept: list[tuple[CalendarEvent, Node]] = []
    seen: set[str] = set()
    for event, node in buttons:
        repeats = copies[event.id] - 1
        if event.id in seen and event.day != event.last_day and repeats <= surplus:
            continue
        seen.add(event.id)
        kept.append((event, node))
    return kept


def buttons_for(root: Node, zone: tzinfo, event_id: str) -> list[tuple[CalendarEvent, Node]]:
    return [pair for pair in event_buttons(root, zone) if pair[0].id == event_id]
