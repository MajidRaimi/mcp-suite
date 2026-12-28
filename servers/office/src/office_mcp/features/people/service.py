from __future__ import annotations

from collections.abc import Callable, Iterator
from contextlib import contextmanager
from dataclasses import dataclass, replace
from datetime import datetime

from office_mcp.features.outlook.notices import Notices
from office_mcp.features.people.cache import ChartCache
from office_mcp.features.people.chart import ChartReader, Explorer, shows
from office_mcp.features.people.finder import PeopleFinder
from office_mcp.features.people.gateway import PeopleGateway
from office_mcp.features.people.matching import may_have_more
from office_mcp.features.people.models import (
    ContactCard,
    DirectoryHit,
    OrgChart,
    OrgPerson,
    OrgRequest,
    Profile,
    SearchOutcome,
)
from office_mcp.features.people.page import OrgPage
from office_mcp.shared.errors import (
    ElementNotFoundError,
    OfficeError,
    TargetError,
    TargetNotFoundError,
    UiTimeoutError,
    error_text,
)
from office_mcp.shared.recipients import RecipientGuard, normalize_email
from office_mcp.shared.runner import Deadline
from office_mcp.shared.scope import ScopeFactory, ScopeOptions
from office_mcp.shared.text import normalize

PEOPLE_SCOPE = ScopeOptions(foreground=False)
LEAVE = "go back from Org Explorer"
CLEAR = "clear the Outlook search field"
CLOSE_CARDS = "close the contact window"
NOT_A_PERSON = (
    "Outlook shows no job title, department, company or manager for this address, so it may be a "
    "group, a shared mailbox or someone outside the directory."
)
NO_ORG_PAGE = "Org Explorer has no page for this person, so the manager is unknown."
MORE_PEOPLE = (
    "Outlook suggests only its best few matches. Search a fuller name to find someone who is "
    "not listed."
)


@dataclass(frozen=True)
class PeopleDeps:
    gateway: PeopleGateway
    finder: PeopleFinder
    explorer: Explorer
    charts: ChartReader
    cache: ChartCache
    scopes: ScopeFactory
    recipients: RecipientGuard
    notices: Notices
    owner_email: str | None
    now: Callable[[], datetime]


@dataclass(frozen=True)
class Session:
    home: OrgPage
    owner_email: str | None

    def is_owner(self, hit: DirectoryHit) -> bool:
        if self.owner_email is not None:
            return hit.address == normalize_email(self.owner_email)
        return self.same_name(hit)

    def same_name(self, hit: DirectoryHit) -> bool:
        return normalize(hit.name) == normalize(self.home.focus.name)


@dataclass(frozen=True)
class Target:
    hit: DirectoryHit | None
    notes: tuple[str, ...] = ()


class PeopleService:
    def __init__(self, deps: PeopleDeps) -> None:
        self._deps = deps

    def search(self, query: str, limit: int) -> SearchOutcome:
        return self._reported(lambda: self._read_people(query, limit))

    def profile(self, person: str) -> Profile:
        return self._reported(lambda: self._read_profile(person))

    def org(
        self, person: str | None, request: OrgRequest, deadline: Deadline | None = None
    ) -> OrgChart:
        cached = self._deps.cache.get(person, request)
        if cached is not None:
            return cached
        return self._reported(lambda: self._read_and_keep(person, request, deadline))

    def _reported[T: (SearchOutcome, Profile, OrgChart)](self, read: Callable[[], T]) -> T:
        self._deps.notices.take()
        found: T = read()
        return replace(found, notes=(*found.notes, *self._deps.notices.take()))

    def _read_people(self, query: str, limit: int) -> SearchOutcome:
        with self._explorer_open():
            found = self._deps.finder.search(query)
            detailed = [self._detailed(hit) for hit in found[: max(limit, 0)]]
        problems = tuple(dict.fromkeys(note for _, note in detailed if note))
        more = may_have_more(found)
        return SearchOutcome(
            query=query,
            people=tuple(hit for hit, _ in detailed),
            may_have_more=more,
            notes=(*((MORE_PEOPLE,) if more else ()), *problems),
        )

    def _read_profile(self, person: str) -> Profile:
        with self._explorer_open() as session:
            target = self._target(session, person)
            hit = target.hit
            page = self._page_or_none(session, hit)
            card = self._card(session, hit, page)
            if page is None and hit is not None and card.looks_like_a_person:
                self._deps.gateway.close_cards()
                page = self._second_look(session, hit)
        manager = card.manager or (page.focus.reports_to if page is not None else None)
        name = page.focus.name if page is not None else card.name
        complete = replace(card, name=name, manager=manager)
        if not complete.looks_like_a_person:
            self._require_allowed(complete.email)
            return Profile(complete, (*target.notes, NOT_A_PERSON))
        return Profile(complete, (*target.notes, *(() if page is not None else (NO_ORG_PAGE,))))

    def _read_and_keep(
        self, person: str | None, request: OrgRequest, deadline: Deadline | None
    ) -> OrgChart:
        chart = self._read_chart(person, request, deadline)
        self._deps.cache.put(person, request, chart)
        return chart

    def _read_chart(
        self, person: str | None, request: OrgRequest, deadline: Deadline | None
    ) -> OrgChart:
        with self._explorer_open() as session:
            target = self._target(session, person)
            hit = target.hit
            page = self._page_of(session, hit)
            email = hit.email if hit is not None else session.owner_email
            note = () if is_known(page.focus) else (NOT_A_PERSON,)
            if note:
                self._require_allowed(email)
            lists = self._deps.charts.read(page, request, deadline)
        return OrgChart(
            person=page.focus,
            email=email,
            managers=lists.managers,
            direct_reports=lists.direct_reports if request.reports else None,
            peers=lists.peers if request.peers else None,
            works_with=lists.works_with,
            truncated=lists.truncated,
            read_at=self._deps.now().isoformat(timespec="seconds"),
            notes=(*target.notes, *note, *lists.notes),
        )

    @contextmanager
    def _explorer_open(self) -> Iterator[Session]:
        gateway = self._deps.gateway
        with self._deps.scopes(PEOPLE_SCOPE) as ui:
            owner_email = self._deps.owner_email or gateway.account()
            ui.cleanup.push(LEAVE, gateway.leave_explorer)
            ui.cleanup.push(CLEAR, gateway.clear_search)
            ui.cleanup.push(CLOSE_CARDS, gateway.close_cards)
            gateway.open_explorer()
            yield Session(self._deps.explorer.home(), owner_email)

    def _target(self, session: Session, person: str | None) -> Target:
        if person is None or is_owner_address(person, session.owner_email):
            return Target(None)
        found = self._deps.finder.resolve(person)
        if not session.is_owner(found.hit):
            return Target(found.hit, found.notes)
        self._deps.gateway.clear_search()
        return Target(None, found.notes)

    def _page_of(self, session: Session, hit: DirectoryHit | None) -> OrgPage:
        page = self._page_or_none(session, hit)
        if page is not None or hit is None:
            return page or session.home
        page = self._second_look(session, hit)
        if page is None:
            raise TargetNotFoundError(
                f"Outlook's Org Explorer did not show {hit.describe()}. It may be a group, a "
                "shared mailbox or someone outside the organization."
            )
        return page

    def _second_look(self, session: Session, hit: DirectoryHit) -> OrgPage | None:
        self._deps.finder.search(hit.email)
        return self._page_or_none(session, hit)

    def _page_or_none(self, session: Session, hit: DirectoryHit | None) -> OrgPage | None:
        if hit is None:
            return session.home
        try:
            return self._go(session, hit)
        except UiTimeoutError:
            return None

    def _go(self, session: Session, hit: DirectoryHit) -> OrgPage:
        namesake = session.same_name(hit)
        reached = shows(hit.name)
        self._deps.gateway.choose(hit)
        return self._deps.explorer.arrive(
            lambda page: reached(page) and not (namesake and page.at_home), name=hit.name
        )

    def _card(
        self, session: Session, hit: DirectoryHit | None, page: OrgPage | None
    ) -> ContactCard:
        finder = self._deps.finder
        address = hit.address if hit is not None else owner_address(session)
        if page is not None and page.profile is not None:
            self._deps.explorer.press(page.profile)
            return finder.read_card(address, has_hours)
        if hit is None:
            raise ElementNotFoundError("Org Explorer shows no profile button for the owner")
        finder.search(hit.email)
        self._deps.gateway.open_card(hit)
        return finder.read_card(address, has_hours)

    def _detailed(self, hit: DirectoryHit) -> tuple[DirectoryHit, str | None]:
        try:
            card = self._deps.finder.open_card(hit)
        except OfficeError as error:
            return hit, f"No details for {hit.email}: {error_text(error)}"
        finally:
            self._deps.gateway.close_cards()
        return replace(hit, title=card.title, department=card.department), None

    def _require_allowed(self, email: str | None) -> None:
        if not self._deps.recipients.active:
            return
        if email is None:
            raise TargetError("Outlook shows no exact address for this name, so it was refused.")
        self._deps.recipients.require_emails([email])


def is_owner_address(person: str, owner_email: str | None) -> bool:
    return owner_email is not None and normalize_email(person) == normalize_email(owner_email)


def owner_address(session: Session) -> str | None:
    return normalize_email(session.owner_email) if session.owner_email else None


def has_hours(card: ContactCard) -> bool:
    return card.work_hours is not None and card.local_time is not None


def is_known(person: OrgPerson) -> bool:
    return any((person.title, person.department, person.reports_to, person.reports))
