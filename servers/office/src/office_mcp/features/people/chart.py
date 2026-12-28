from __future__ import annotations

from collections.abc import Callable, Iterable
from dataclasses import dataclass, field, replace

from office_mcp.features.people.gateway import PeopleGateway
from office_mcp.features.people.labels import split_by_department
from office_mcp.features.people.models import OrgPerson, OrgRequest, Section
from office_mcp.features.people.page import Card, OrgPage, parse_page
from office_mcp.shared.errors import OfficeError, UiTimeoutError, error_text
from office_mcp.shared.node import Node
from office_mcp.shared.runner import Deadline
from office_mcp.shared.text import normalize
from office_mcp.shared.waiting import Waiter

OPEN_SECONDS = 15.0
ARRIVE_SECONDS = 5.0
FILL_SECONDS = 4.0
EXPAND_SECONDS = 3.0
CARD_SECONDS = 2.0
SETTLE_POLL = 0.3
TITLE_POLL = 0.05
SETTLED_ROUNDS = 2
MAX_PAGES = 6
MAX_REPORT_VISITS = 10
VISIT_BUDGET = 20.0
SAFETY_SECONDS = 15.0
NOT_DETAILED = (
    "Some people were listed without opening their own page: their title is null and `shown` "
    "holds the text Outlook put on the card."
)
VISIT_FAILED = "Reading the details of some people stopped early."
TEAM_EXPANDED = (
    "Expand team is switched on in Org Explorer, so direct_reports can also list people who "
    "report further down."
)

type Choices = Callable[[OrgPage], tuple[Card, ...]]


@dataclass
class Reading:
    origin: OrgPage
    people: dict[Section, tuple[Card, ...]]
    truncated: set[Section] = field(default_factory=set)
    exact: dict[tuple[Section, str], OrgPerson] = field(default_factory=dict)
    boss_team: tuple[Card, ...] = ()
    notes: list[str] = field(default_factory=list)

    def departments(self) -> set[str]:
        known = (self.origin.focus, *self.exact.values())
        return {person.department for person in known if person.department}


@dataclass(frozen=True)
class ChartLists:
    managers: tuple[OrgPerson, ...]
    direct_reports: tuple[OrgPerson, ...]
    peers: tuple[OrgPerson, ...]
    works_with: tuple[OrgPerson, ...]
    truncated: tuple[Section, ...]
    notes: tuple[str, ...]


class Explorer:
    def __init__(self, gateway: PeopleGateway, waiter: Waiter) -> None:
        self._gateway = gateway
        self._waiter = waiter

    def home(self) -> OrgPage:
        page = self.arrive(lambda _: True, OPEN_SECONDS)
        if page.at_home or page.home is None:
            return page
        self._gateway.press_on_page(page.home)
        return self.arrive(lambda shown: shown.at_home)

    def arrive(
        self,
        reached: Callable[[OrgPage], bool],
        timeout: float = ARRIVE_SECONDS,
        name: str | None = None,
    ) -> OrgPage:
        self.land(reached, timeout, name)
        return self._filled(reached)

    def land(
        self,
        reached: Callable[[OrgPage], bool],
        timeout: float = ARRIVE_SECONDS,
        name: str | None = None,
    ) -> OrgPage:
        waiter = self._waiter if name is None else replace(self._waiter, poll=TITLE_POLL)
        return waiter.require(
            lambda: self._reached(reached) if self._titled(name) else None,
            lambda: UiTimeoutError("Outlook's Org Explorer did not show the person in time"),
            timeout,
        )

    def page(self) -> OrgPage | None:
        web = self._gateway.org_page()
        return parse_page(web) if web is not None else None

    def press(self, node: Node) -> None:
        self._gateway.press_on_page(node)

    def _titled(self, name: str | None) -> bool:
        return name is None or normalize(self._gateway.page_title()) == normalize(name)

    def _reached(self, reached: Callable[[OrgPage], bool]) -> OrgPage | None:
        page = self.page()
        return page if page is not None and reached(page) else None

    def _filled(self, reached: Callable[[OrgPage], bool]) -> OrgPage:
        deadline = self._waiter.clock() + FILL_SECONDS
        previous: OrgPage | None = None
        rounds = 0
        while True:
            page = self._reached(reached)
            same = page is not None and previous is not None and page.names() == previous.names()
            rounds = rounds + 1 if same else 1
            previous = page or previous
            late = self._waiter.clock() >= deadline
            if page is not None and (late or (rounds >= SETTLED_ROUNDS and is_complete(page))):
                return page
            if late:
                raise UiTimeoutError("Outlook's Org Explorer changed while it was read")
            self._waiter.sleep(SETTLE_POLL)


class ChartReader:
    def __init__(self, gateway: PeopleGateway, explorer: Explorer, waiter: Waiter) -> None:
        self._gateway = gateway
        self._explorer = explorer
        self._waiter = waiter

    def read(self, page: OrgPage, request: OrgRequest, deadline: Deadline | None) -> ChartLists:
        origin = self._expand_managers(page)
        reading = Reading(origin, {section: origin.of(section) for section in Section})
        for section in wanted_sections(request):
            self._read_pages(reading, section)
        self._check_managers(reading)
        self._check_reports(reading)
        stop = self._stop_at(deadline)
        try:
            self._visit(reading, request, stop)
        except OfficeError as error:
            reading.notes.append(f"{VISIT_FAILED} ({error_text(error)})")
        return finish(reading, request)

    def _expand_managers(self, page: OrgPage) -> OrgPage:
        if page.hidden_managers is None:
            return page
        self._explorer.press(page.hidden_managers)
        shown = self._waiter.until(self._expanded, EXPAND_SECONDS)
        return shown or page

    def _expanded(self) -> OrgPage | None:
        page = self._explorer.page()
        return page if page is not None and page.hidden_managers is None else None

    def _read_pages(self, reading: Reading, section: Section) -> None:
        more = reading.origin.more.get(section)
        for _ in range(MAX_PAGES):
            if more is None:
                return
            self._explorer.press(more)
            self._waiter.sleep(SETTLE_POLL)
            page = self._explorer.page()
            if page is None:
                break
            reading.people[section] = merged(reading.people[section], page.of(section))
            more = page.more.get(section)
        if more is not None:
            reading.truncated.add(section)

    def _check_managers(self, reading: Reading) -> None:
        cards = reading.people[Section.MANAGERS]
        top = cards[0].person if cards else reading.origin.focus
        if reading.origin.hidden_managers is not None or top.reports_to is not None:
            reading.truncated.add(Section.MANAGERS)

    def _check_reports(self, reading: Reading) -> None:
        listed = len(reading.people[Section.DIRECT_REPORTS])
        direct = reading.origin.focus.direct_reports
        if direct is not None and listed < direct:
            reading.truncated.add(Section.DIRECT_REPORTS)
        if reading.origin.team_expanded:
            reading.notes.append(TEAM_EXPANDED)

    def _stop_at(self, deadline: Deadline | None) -> float:
        budget = VISIT_BUDGET
        if deadline is not None:
            budget = min(budget, deadline.remaining() - SAFETY_SECONDS)
        return self._waiter.clock() + budget

    def _visit(self, reading: Reading, request: OrgRequest, stop: float) -> None:
        if request.reports:
            self._visit_reports(reading, stop)
        self._visit_managers(reading, request.peers, stop)

    def _visit_reports(self, reading: Reading, stop: float) -> None:
        origin = reading.origin.focus.name
        shown: OrgPage | None = None
        for card in reading.people[Section.DIRECT_REPORTS][:MAX_REPORT_VISITS]:
            if self._waiter.clock() >= stop:
                return
            page = self._go(card.name, team_of(origin), shown)
            shown = page
            if page is not None and page.focus.reports_to == origin:
                reading.exact[Section.DIRECT_REPORTS, card.name] = page.focus

    def _visit_managers(self, reading: Reading, peers: bool, stop: float) -> None:
        managers = reading.people[Section.MANAGERS]
        shown: OrgPage | None = None
        for card in reversed(managers):
            boss = card is managers[-1]
            certain = split_by_department(card.person.shown or "", reading.departments())
            if certain and not (boss and peers):
                continue
            if self._waiter.clock() >= stop:
                return
            page = self._go(card.name, managers_of, shown)
            shown = page
            if page is None:
                continue
            reading.exact[Section.MANAGERS, card.name] = page.focus
            if boss and peers:
                shown = self._explorer.arrive(shows(card.name), name=card.name)
                self._check_peers(reading, shown)

    def _check_peers(self, reading: Reading, boss: OrgPage) -> None:
        reading.boss_team = boss.of(Section.DIRECT_REPORTS)
        direct = boss.focus.direct_reports
        listed = reading.people[Section.PEERS]
        if direct is not None and listed and len(listed) < direct:
            reading.truncated.add(Section.PEERS)

    def _go(self, name: str, choices: Choices, shown: OrgPage | None) -> OrgPage | None:
        known = only(choices(shown), name) if shown is not None else None
        card = known or self._waiter.until(lambda: self._card(name, choices), CARD_SECONDS)
        if card is None:
            return None
        self._explorer.press(card.node)
        return self._explorer.land(shows(name), name=name)

    def _card(self, name: str, choices: Choices) -> Card | None:
        page = self._explorer.page()
        if page is None:
            return None
        card = only(choices(page), name)
        if card is None and page.hidden_managers is not None:
            return only(choices(self._expand_managers(page)), name)
        return card


def shows(name: str) -> Callable[[OrgPage], bool]:
    return lambda page: normalize(page.focus.name) == normalize(name)


def wanted_sections(request: OrgRequest) -> tuple[Section, ...]:
    return (
        *((Section.PEERS,) if request.peers else ()),
        *((Section.DIRECT_REPORTS,) if request.reports else ()),
        Section.WORKS_WITH,
    )


def is_complete(page: OrgPage) -> bool:
    if page.focus.reports_to and not page.of(Section.MANAGERS):
        return False
    return not page.focus.direct_reports or bool(page.of(Section.DIRECT_REPORTS))


def managers_of(page: OrgPage) -> tuple[Card, ...]:
    return page.of(Section.MANAGERS)


def team_of(boss: str) -> Choices:
    def choices(page: OrgPage) -> tuple[Card, ...]:
        if page.focus.name == boss:
            return page.of(Section.DIRECT_REPORTS)
        return page.of(Section.PEERS) if page.peers_report_to == boss else ()

    return choices


def only(cards: Iterable[Card], name: str) -> Card | None:
    found = [card for card in cards if card.name == name]
    return found[0] if len(found) == 1 else None


def merged(known: tuple[Card, ...], shown: tuple[Card, ...]) -> tuple[Card, ...]:
    labels = {card.node.label() for card in known}
    return (*known, *(card for card in shown if card.node.label() not in labels))


def finish(reading: Reading, request: OrgRequest) -> ChartLists:
    coworkers = reading.people[Section.WORKS_WITH]
    managers = tuple(finish_manager(card, reading) for card in reading.people[Section.MANAGERS])
    reports = tuple(
        finish_report(card, reading, coworkers) for card in reading.people[Section.DIRECT_REPORTS]
    )
    peers = tuple(finish_peer(card, reading, coworkers) for card in peers_of(reading))
    listed = (*managers, *(reports if request.reports else ()), *(peers if request.peers else ()))
    if any(not person.detailed for person in listed):
        reading.notes.append(NOT_DETAILED)
    return ChartLists(
        managers=managers,
        direct_reports=reports,
        peers=peers,
        works_with=tuple(card.person for card in coworkers),
        truncated=tuple(section for section in Section if section in reading.truncated),
        notes=tuple(reading.notes),
    )


def finish_manager(card: Card, reading: Reading) -> OrgPerson:
    visited = reading.exact.get((Section.MANAGERS, card.name))
    if visited is not None and visited.detailed:
        return visited
    split = split_by_department(card.person.shown or "", reading.departments())
    if split is None:
        return card.person
    return replace(card.person, title=split[0], department=split[1], shown=None)


def finish_report(card: Card, reading: Reading, coworkers: tuple[Card, ...]) -> OrgPerson:
    visited = reading.exact.get((Section.DIRECT_REPORTS, card.name))
    if visited is not None and visited.detailed:
        return visited
    return replace(confirmed_title(card.person, coworkers), reports_to=reading.origin.focus.name)


def finish_peer(card: Card, reading: Reading, coworkers: tuple[Card, ...]) -> OrgPerson:
    boss = reading.origin.peers_report_to
    team_card = only(reading.boss_team, card.name)
    if team_card is None:
        return replace(card.person, reports_to=boss)
    known = confirmed_title(team_card.person, coworkers)
    return replace(
        card.person,
        title=known.title,
        presence=known.presence,
        reports_to=boss,
        shown=known.shown,
    )


def confirmed_title(person: OrgPerson, coworkers: tuple[Card, ...]) -> OrgPerson:
    coworker = only(coworkers, person.name)
    title = coworker.person.title if coworker is not None else None
    shown = person.shown or ""
    if title is None or not (shown == title or shown.startswith(f"{title} ")):
        return person
    return replace(person, title=title, shown=None)


def peers_of(reading: Reading) -> tuple[Card, ...]:
    origin = normalize(reading.origin.focus.name)
    return tuple(card for card in reading.people[Section.PEERS] if normalize(card.name) != origin)
