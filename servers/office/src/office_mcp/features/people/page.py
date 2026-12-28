from __future__ import annotations

import re
from collections.abc import Callable, Iterator
from dataclasses import dataclass, field

from office_mcp.features.people.labels import (
    LONE_DIRECT_COUNT,
    LONE_REPORT_COUNT,
    PART_SEPARATOR,
    CardLabel,
    lone_count,
    parse_card_label,
    tidy,
)
from office_mcp.features.people.models import OrgPerson, Section
from office_mcp.shared.node import STATIC_TEXT, Node

BUTTON = "AXButton"
HEADING = "AXHeading"
SWITCH = "AXSwitch"
REGION = "AXLandmarkRegion"
CARD_LIST = "AXApplicationGroup"
FOCUS_REGION = "Person in focus"
REGION_NAMES: dict[Section, str] = {
    Section.MANAGERS: "Managers",
    Section.PEERS: "Peers",
    Section.DIRECT_REPORTS: "Direct reports",
    Section.WORKS_WITH: "Works with",
}
HOME = "Home"
BACK = "Back to previous profile"
VIEW_MORE = "View more "
VIEW_PROFILE = "View profile of "
COUNT_NOTE = "Reports count information"
HIDDEN_MANAGERS = re.compile(r"^Show \d+ more hidden managers? of ")
PEOPLE_REPORTING_TO = "People reporting to "


@dataclass(frozen=True)
class Card:
    person: OrgPerson
    node: Node
    has_reports: bool = False

    @property
    def name(self) -> str:
        return self.person.name


@dataclass(frozen=True)
class OrgPage:
    focus: OrgPerson
    profile: Node | None
    cards: dict[Section, tuple[Card, ...]]
    more: dict[Section, Node] = field(default_factory=dict)
    hidden_managers: Node | None = None
    peers_report_to: str | None = None
    home: Node | None = None
    back: Node | None = None
    team_expanded: bool = False

    @property
    def at_home(self) -> bool:
        return self.home is not None and self.home.enabled is not True

    def of(self, section: Section) -> tuple[Card, ...]:
        return self.cards.get(section, ())

    def names(self) -> tuple[str, ...]:
        return tuple(card.name for section in Section for card in self.of(section))


def parse_page(web: Node) -> OrgPage | None:
    regions = {node.label(): node for node in web.walk() if node.subrole == REGION}
    focus_region = regions.get(FOCUS_REGION)
    if focus_region is None:
        return None
    focus = parse_focus(focus_region)
    if focus is None:
        return None
    found = {section: regions.get(name) for section, name in REGION_NAMES.items()}
    present = {section: region for section, region in found.items() if region is not None}
    return OrgPage(
        focus=focus,
        profile=focus_region.find(is_profile_button),
        cards={
            section: section_cards(section, region, focus.reports_to)
            for section, region in present.items()
        },
        more={
            section: button
            for section, region in present.items()
            if (button := control(region, lambda text: text.startswith(VIEW_MORE))) is not None
        },
        hidden_managers=hidden_managers_button(present.get(Section.MANAGERS)),
        peers_report_to=reporting_heading(present.get(Section.PEERS)),
        home=button_named(web, HOME),
        back=button_named(web, BACK),
        team_expanded=team_switch_on(present.get(Section.DIRECT_REPORTS)),
    )


def parse_focus(region: Node) -> OrgPerson | None:
    summary = next((node for node in region.walk() if holds_heading(node)), None)
    if summary is None:
        return None
    heading = next(node for node in summary.children if node.role == HEADING)
    name = heading.label()
    button = region.find(is_profile_button)
    label = parse_card_label(button.label()) if button is not None else CardLabel(name)
    texts = summary_texts(summary)
    details = label.details(name)
    title, department, used = split_by_texts(details, texts)
    region_texts = [node.value for node in region.walk() if node.role == STATIC_TEXT]
    return OrgPerson(
        name=name,
        title=title,
        department=department,
        reports=first_known(label.reports, lone_count(region_texts, LONE_REPORT_COUNT)),
        direct_reports=first_known(
            label.direct_reports, lone_count(region_texts, LONE_DIRECT_COUNT)
        ),
        reports_to=label.reports_to,
        presence=label.presence,
        location=PART_SEPARATOR.join(texts[used:]) or None if used is not None else None,
        shown=None if used is not None else details or None,
    )


def split_by_texts(details: str, texts: list[str]) -> tuple[str | None, str | None, int | None]:
    for used in (2, 1, 0):
        if len(texts) >= used and PART_SEPARATOR.join(texts[:used]) == details:
            title = texts[0] if used else None
            return title, texts[1] if used == 2 else None, used
    return None, None, None


def summary_texts(summary: Node) -> list[str]:
    texts = (
        tidy(node.value)
        for child in summary.children
        if child.role != HEADING
        for node in child.walk()
        if node.role == STATIC_TEXT
    )
    return [text for text in texts if text]


def holds_heading(node: Node) -> bool:
    return any(child.role == HEADING for child in node.children)


def section_cards(section: Section, region: Node, boss: str | None) -> tuple[Card, ...]:
    if section is Section.DIRECT_REPORTS:
        return tuple(report_cards(region))
    buttons = list(card_buttons(region))
    if section is Section.MANAGERS:
        return manager_cards(buttons, boss)
    if section is Section.PEERS:
        return tuple(peer_card(node) for node in buttons)
    return tuple(coworker_card(node) for node in buttons)


def card_buttons(region: Node) -> Iterator[Node]:
    for cards in region.walk():
        if cards.subrole == CARD_LIST:
            yield from (node for node in cards.walk() if node.role == BUTTON and node.label())
            return


def manager_cards(buttons: list[Node], boss: str | None) -> tuple[Card, ...]:
    labels = [parse_card_label(node.label()) for node in buttons]
    named_below = [*(label.reports_to for label in labels[1:]), boss][: len(labels)]
    names = [named or label.leading_name for label, named in zip(labels, named_below, strict=True)]
    return tuple(
        Card(manager_person(label, name), node, has_reports=True)
        for node, label, name in zip(buttons, labels, names, strict=True)
    )


def manager_person(label: CardLabel, name: str) -> OrgPerson:
    known = name if label.body.startswith(name) else label.leading_name
    return OrgPerson(
        name=known,
        reports=label.reports,
        reports_to=label.reports_to,
        presence=label.presence,
        shown=label.details(known) or None,
    )


def peer_card(node: Node) -> Card:
    label = parse_card_label(node.label())
    person = OrgPerson(name=label.body, reports=label.reports, presence=label.presence)
    return Card(person, node, has_reports=bool(label.reports))


def coworker_card(node: Node) -> Card:
    label = parse_card_label(node.label())
    name = label.leading_name
    person = OrgPerson(name=name, title=label.details(name) or None, presence=label.presence)
    return Card(person, node)


def report_cards(region: Node) -> Iterator[Card]:
    for holder in region.walk():
        button = next((child for child in holder.children if is_profile_button(child)), None)
        if button is None:
            continue
        label = parse_card_label(holder.label())
        shown, has_reports = report_details(button.label(), label.body)
        person = OrgPerson(name=label.body, presence=label.presence, shown=shown or None)
        yield Card(person, button, has_reports)


def report_details(text: str, name: str) -> tuple[str, bool]:
    quoted = re.escape(name)
    match = re.match(
        rf"^{quoted}\s+(?:.*?\s)?{quoted}\s*(?P<shown>.*?)\s*{VIEW_PROFILE}{quoted}(?P<rest>.*)$",
        tidy(text),
    )
    if match is None:
        return "", COUNT_NOTE in text
    return match["shown"], COUNT_NOTE in match["rest"]


def is_profile_button(node: Node) -> bool:
    return node.role == BUTTON and VIEW_PROFILE in node.label()


def control(region: Node, matches: Callable[[str], bool]) -> Node | None:
    return next(
        (child for child in region.children if child.role == BUTTON and matches(child.label())),
        None,
    )


def hidden_managers_button(region: Node | None) -> Node | None:
    if region is None:
        return None
    return control(region, lambda text: HIDDEN_MANAGERS.match(text) is not None)


def reporting_heading(region: Node | None) -> str | None:
    if region is None:
        return None
    heading = region.find(
        lambda node: node.role == HEADING and node.label().startswith(PEOPLE_REPORTING_TO)
    )
    return heading.label().removeprefix(PEOPLE_REPORTING_TO) if heading is not None else None


def button_named(root: Node, name: str) -> Node | None:
    return root.find(lambda node: node.role == BUTTON and node.label() == name)


def team_switch_on(region: Node | None) -> bool:
    if region is None:
        return False
    switch = region.find(lambda node: node.subrole == SWITCH)
    return switch is not None and switch.value == "1"


def first_known(*counts: int | None) -> int | None:
    return next((count for count in counts if count is not None), None)
