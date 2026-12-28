from __future__ import annotations

from collections.abc import Callable, Sequence
from dataclasses import dataclass, field, replace

from fakes.ax_backend import FakeBackend, FakeElement, FakeProcesses, element
from fakes.clock import FakeClock, fake_waiter
from fakes.drivers import fake_runtime, outlook_rig
from fakes.events import RecordingEvents
from fakes.outlook_gateway import FakeOutlookGateway
from fakes.pasteboard import FakePasteboard

from office_mcp.features.outlook.suggestions import close_suggestions
from office_mcp.features.outlook.window import OutlookMode
from office_mcp.features.people.factory import build_people
from office_mcp.features.people.service import PeopleService
from office_mcp.shared.ax import AxApp
from office_mcp.shared.events import Key
from office_mcp.shared.recipients import RecipientGuard, parse_allowlist
from office_mcp.shared.text_input import TextWriter
from office_mcp.shared.windows import WindowLocator, WindowProbe

BUNDLE = "com.example.outlook"
PID = 5150
ACCOUNT = "alice@example.com"
VISIBLE_MANAGERS = 2
LOGISTICS = "Research & Logistics"


@dataclass(frozen=True)
class Staff:
    name: str
    email: str
    title: str = ""
    department: str = ""
    office: str = ""
    today: str = ""
    boss: str = ""
    presence: str = "Away"
    phone: str = ""
    company: str = "Contoso"
    has_page: bool = True
    card_name: str = ""


STAFF: tuple[Staff, ...] = (
    Staff(
        "Rania Summit",
        "rania@example.com",
        "Managing Partner",
        "Board Office",
        "Fairview",
        presence="Offline",
    ),
    Staff(
        "Oscar Al-Peak",
        "oscar@example.com",
        "President, Harbor Unit",
        "Contoso Harbor",
        "Fairview",
        boss="Rania Summit",
    ),
    Staff(
        "Nadia Ridge",
        "nridge@example.com",
        "VP, Research & Logistics",
        LOGISTICS,
        "Fairview",
        boss="Oscar Al-Peak",
        presence="Offline",
        phone="0555010001",
    ),
    Staff(
        "Bob Example",
        "bob@example.com",
        "Director, Field Systems",
        LOGISTICS,
        "Lakeside",
        boss="Nadia Ridge",
        phone="+1 555 0100",
    ),
    Staff(
        "Alice Example",
        ACCOUNT,
        "Senior Engineer, Route Planning",
        LOGISTICS,
        today="In the office",
        boss="Bob Example",
        presence="Available",
    ),
    Staff(
        "Carol Example",
        "carol@example.com",
        "Engineer, Route Safety",
        LOGISTICS,
        "Lakeside",
        boss="Bob Example",
    ),
    Staff(
        "Dave Example",
        "dave@example.com",
        "Principal Planner, Routes",
        LOGISTICS,
        boss="Bob Example",
    ),
    Staff(
        "Erin Example",
        "erin@example.com",
        "Director, Delivery",
        "Delivery & Support",
        "Fairview",
        today="Working remotely",
        boss="Nadia Ridge",
    ),
    Staff(
        "Frank Example",
        "frank@example.com",
        "Lead Engineer, Networks",
        "Delivery & Support",
        boss="Erin Example",
    ),
    Staff("Sam Stone", "sam.stone@example.com", "Analyst", "Finance", boss="Rania Summit"),
    Staff("Sam Snow", "sam.snow@example.com", "Analyst", "Finance", boss="Rania Summit"),
    Staff("Alice Example", "alice2@example.com", "Buyer", "Finance", boss="Rania Summit"),
    Staff("Team-Notices", "team-notices@example.com", company="", has_page=False),
)
IDLE_EMAILS = ("carol@example.com", "sam.stone@example.com", "oscar@example.com")
COWORKERS: dict[str, tuple[str, ...]] = {
    ACCOUNT: ("Carol Example", "Dave Example", "Bob Example", "Erin Example"),
    "nridge@example.com": ("Bob Example", "Sam Stone"),
}


class WorldClock(FakeClock):
    def __init__(self) -> None:
        super().__init__()
        self._due: list[tuple[float, Callable[[], None]]] = []

    def later(self, seconds: float, work: Callable[[], None]) -> None:
        self._due.append((self.now + seconds, work))

    def tick(self) -> None:
        while ready := [item for item in self._due if item[0] <= self.now]:
            first = min(ready, key=lambda item: item[0])
            self._due.remove(first)
            first[1]()


class WorldBackend(FakeBackend):
    def __init__(self, clock: WorldClock) -> None:
        super().__init__()
        self._clock = clock

    def copy(self, element: object, name: str) -> tuple[int, object]:
        self._clock.tick()
        return super().copy(element, name)


class WorldGateway(FakeOutlookGateway):
    def __init__(self, world: OutlookWorld, app: AxApp) -> None:
        super().__init__()
        self._world = world
        self._app = app

    def main_probe(self) -> WindowProbe:
        return replace(super().main_probe(), handle=self._world.main)

    def account(self) -> str | None:
        return self._world.owner

    def mode(self) -> OutlookMode:
        return {"Mail": OutlookMode.MAIL, "Calendar": OutlookMode.CALENDAR}.get(
            self._world.module, OutlookMode.OTHER
        )

    def close_search_suggestions(self) -> int:
        return close_suggestions(self._app, self._world.events, self._app.waiter, self._world.main)


@dataclass
class OutlookWorld:
    staff: tuple[Staff, ...] = STAFF
    owner: str = ACCOUNT
    module: str = "Mail"
    modules: tuple[str, ...] = ("Mail", "Calendar", "People", "Org Explorer")
    page_size: int = 2
    ignored_returns: int = 0
    mail_press_failures: int = 0
    direct_note: int | None = None
    answer_seconds: float = 0.6
    explorer_scope: str = "Org Explorer"
    down_works: bool = True
    focus_stolen_by_down: bool = False
    wrong_cards: dict[str, str] = field(default_factory=dict)
    clock: WorldClock = field(default_factory=WorldClock)
    events: RecordingEvents = field(default_factory=RecordingEvents)
    opened_cards: list[str] = field(default_factory=list)
    visited: list[str] = field(default_factory=list)
    suggestions: FakeElement | None = None

    def __post_init__(self) -> None:
        self.backend = WorldBackend(self.clock)
        self.field = search_field("")
        self.scope = element(
            "AXPopUpButton", AXDescription="Search Scope", AXValue="Current Mailbox"
        )
        self.content = element("AXScrollArea")
        self.web = element("AXWebArea")
        self.buttons = {name: self._module_button(name) for name in self.modules}
        self.main = element(
            "AXWindow",
            element("AXGroup", self.field, self.scope, AXTitle="Title bar"),
            element("AXGroup", *self.buttons.values(), AXSubrole="AXHostingView"),
            element("AXSplitGroup", element("AXSplitGroup", element("AXGroup", self.content))),
            AXSubrole="AXStandardWindow",
            AXIdentifier="OutlookWindow",
            AXMain=True,
        )
        self.root = element("AXApplication", self.main)
        self.root.attributes |= {"AXWindows": [self.main], "AXFocusedWindow": self.main}
        self.backend.register(PID, self.root)
        self.field.on_set["AXValue"] = self._type
        self.field.on_set["AXFocused"] = self._focus_search
        self.field.extra_children.append(self.field)
        self.events.on_press = lambda _pid, shortcut: self._key(shortcut.key)
        self.focus_email = self.owner
        self.history: list[str] = []
        self.managers_expanded = False
        self.pages: dict[str, int] = {}
        self._show_module(self.module)

    @property
    def windows(self) -> list[FakeElement]:
        found = self.root.attributes["AXWindows"]
        assert isinstance(found, list)
        return found

    @property
    def query(self) -> str:
        return str(self.field.attributes["AXValue"])

    def person(self, name: str) -> Staff:
        return next(staff for staff in self.staff if name in (staff.name, staff.email))

    def chain(self, person: Staff) -> list[Staff]:
        found: list[Staff] = []
        current = person
        while current.boss:
            current = self.person(current.boss)
            found.insert(0, current)
        return found

    def team(self, boss: str) -> list[Staff]:
        return sorted(
            (staff for staff in self.staff if boss and staff.boss == boss),
            key=lambda staff: staff.name,
        )

    def count(self, person: Staff) -> int:
        team = self.team(person.name)
        return len(team) + sum(self.count(member) for member in team)

    def press_key_log(self) -> list[Key]:
        return [shortcut.key for shortcut in self.events.shortcuts()]

    def _module_button(self, name: str) -> FakeElement:
        button = element("AXButton", AXHelp=name, AXSelected=False)
        button.actions["AXPress"] = lambda: self._press_module(name)
        return button

    def _press_module(self, name: str) -> int | None:
        if name == "Mail" and self.mail_press_failures > 0:
            self.mail_press_failures -= 1
            return -25200
        self.clock.later(0.4, lambda: self._show_module(name))
        return None

    def _show_module(self, name: str) -> None:
        self.module = name
        for label, button in self.buttons.items():
            button.attributes["AXSelected"] = label == name
        self.scope.attributes["AXValue"] = (
            self.explorer_scope if name == "Org Explorer" else "Current Mailbox"
        )
        for shown in tuple(self.content.children):
            shown.remove()
        if name != "Org Explorer":
            return
        self.history = []
        self.web = element("AXWebArea", AXDescription="Org Explorer")
        self.content.add(self.web)
        self.clock.later(1.2, lambda: self._land(self.owner))

    def _navigate(self, email: str) -> None:
        self.history.append(self.focus_email)
        self.clock.later(1.0, lambda: self._land(email))

    def _land(self, email: str) -> None:
        if self.module != "Org Explorer":
            return
        self.focus_email = email
        self.managers_expanded = False
        self.pages = {}
        self.visited.append(self.person(email).name)
        self._render()

    def _render(self) -> None:
        fresh = org_web_area(self, self.person(self.focus_email))
        self.web.attributes["AXDescription"] = fresh.attributes["AXDescription"]
        self.web.children.clear()
        self.web.add(*fresh.children)

    def _focus_search(self, value: object) -> None:
        self.field.attributes["AXFocused"] = value
        self.root.attributes["AXFocusedUIElement"] = self.field
        if self.suggestions is None and not self.query:
            self.clock.later(0.5, self._show_idle)

    def _show_idle(self) -> None:
        if self.suggestions is None and not self.query:
            self._list([self.person(email) for email in IDLE_EMAILS], "Search Suggestion")

    def _type(self, value: object) -> None:
        text = str(value)
        self.field.attributes["AXValue"] = text
        if not text:
            return
        self.clock.later(self.answer_seconds, lambda: self._answer(text))

    def _answer(self, text: str) -> None:
        if self.query != text:
            return
        found = matching_staff(self.staff, text)[:3]
        if not found:
            self._close_list()
            return
        self._list(found, "Search Suggestion" if len(found) == 1 else "Best Match")

    def _list(self, people: Sequence[Staff], prefix: str) -> None:
        self._close_list()
        rows = [
            self._suggestion_row(staff, f"{prefix} people suggestion {index} of {len(people)}")
            for index, staff in enumerate(people, start=1)
        ]
        table = element("AXTable", *rows, element("AXColumn"))
        self.suggestions = element(
            "AXWindow",
            element("AXScrollArea", table),
            AXSubrole="AXUnknown",
            AXDescription="Search Suggestions",
        )
        self.root.add(self.suggestions)
        self.windows.insert(0, self.suggestions)

    def _suggestion_row(self, staff: Staff, prefix: str) -> FakeElement:
        label = f"{prefix} highlighted. {staff.name} {staff.email}"
        view = element("AXButton", AXDescription=f"View Contact for {staff.name}")
        view.actions["AXPress"] = lambda: self._open_card(staff)
        shown = element(
            "AXUnknown",
            element("AXStaticText", AXValue=staff.name),
            element("AXStaticText", AXValue=f'from:"{staff.email}"'),
            view,
            AXDescription=label,
        )
        cell = element("AXCell", shown, AXDescription=label)
        return element("AXRow", cell, AXSubrole="AXTableRow", AXSelected=False, staff=staff)

    def _close_list(self) -> None:
        if self.suggestions is not None:
            self.windows.remove(self.suggestions)
            self.suggestions.remove()
            self.suggestions = None

    def _rows(self) -> list[FakeElement]:
        if self.suggestions is None:
            return []
        table = self.suggestions.children[0].children[0]
        return [row for row in table.children if row.attributes["AXRole"] == "AXRow"]

    def _require_search_focus(self, key: Key) -> None:
        window = self.root.attributes.get("AXFocusedWindow")
        focused = self.root.attributes.get("AXFocusedUIElement")
        if window is not self.main or focused is not self.field:
            raise AssertionError(f"{key.name} was pressed outside the search field")

    def _key(self, key: Key) -> None:
        self._require_search_focus(key)
        rows = self._rows()
        chosen = next((i for i, row in enumerate(rows) if row.attributes["AXSelected"]), None)
        if key is Key.DOWN and rows and self.down_works:
            following = 0 if chosen is None else min(chosen + 1, len(rows) - 1)
            for index, row in enumerate(rows):
                row.attributes["AXSelected"] = index == following
        if key is Key.DOWN and self.focus_stolen_by_down:
            self._steal_focus()
        if key is Key.ESCAPE:
            self._close_list()
        if key is Key.RETURN:
            self._return(rows[chosen] if chosen is not None else None)

    def _steal_focus(self) -> None:
        body = element("AXTextArea", AXDescription="Message body", AXValue="")
        draft = element("AXWindow", body, AXSubrole="AXStandardWindow", AXTitle="Untitled")
        self.root.add(draft)
        self.windows.insert(0, draft)
        self.root.attributes |= {"AXFocusedWindow": draft, "AXFocusedUIElement": body}

    def _return(self, row: FakeElement | None) -> None:
        self.field.attributes["AXValue"] = ""
        self._close_list()
        if row is None:
            return
        if self.ignored_returns > 0:
            self.ignored_returns -= 1
            return
        staff = row.attributes["staff"]
        assert isinstance(staff, Staff)
        if staff.has_page:
            self._navigate(staff.email)

    def _open_card(self, chosen: Staff) -> None:
        staff = self.person(self.wrong_cards.get(chosen.email, chosen.email))
        self.opened_cards.append(staff.email)
        window = contact_window(staff, complete=False)
        close = window.children[-1]
        close.actions["AXPress"] = lambda: self._close_card(window)
        self.root.add(window)
        self.windows.append(window)
        self.root.attributes["AXFocusedWindow"] = window
        self.clock.later(1.5, lambda: self._complete_card(window, staff))

    def _complete_card(self, window: FakeElement, staff: Staff) -> None:
        full = contact_window(staff, complete=True)
        window.children[:-1] = full.children[:-1]

    def _close_card(self, window: FakeElement) -> None:
        self.windows.remove(window)
        window.remove()
        self.root.attributes["AXFocusedWindow"] = self.main

    def press_go(self, email: str) -> Callable[[], None]:
        return lambda: self._navigate(email)

    def press_home(self) -> None:
        self._navigate(self.owner)

    def press_expand(self) -> None:
        self.managers_expanded = True
        self.clock.later(0.3, self._render)

    def press_page(self, region: str) -> Callable[[], None]:
        def turn() -> None:
            self.pages[region] = self.pages.get(region, 0) + 1
            self._render()

        return turn

    def press_profile(self, staff: Staff) -> Callable[[], None]:
        return lambda: self._open_card(staff)


def matching_staff(staff: Sequence[Staff], text: str) -> list[Staff]:
    wanted = text.casefold()
    return [
        person
        for person in staff
        if wanted == person.email or wanted in f"{person.name} {person.title}".casefold()
    ]


def search_field(value: str) -> FakeElement:
    return element(
        "AXTextField",
        AXSubrole="AXSearchField",
        AXDescription="Search",
        AXIdentifier="Search Bar",
        AXValue=value,
    )


def web_button(label: str, press: Callable[[], None] | None = None, **more: object) -> FakeElement:
    button = element("AXButton", AXTitle=label, AXDescription=label, AXEnabled=True)
    button.attributes |= more
    if press is not None:
        button.actions["AXPress"] = press
    return button


def static(text: str) -> FakeElement:
    return element("AXStaticText", AXValue=text)


def empty(dom_id: str = "") -> FakeElement:
    return element("AXGroup", AXSubrole="AXEmptyGroup", AXDOMIdentifier=dom_id)


def region(name: str, *kids: FakeElement) -> FakeElement:
    return element("AXGroup", *kids, AXSubrole="AXLandmarkRegion", AXTitle=name, AXDescription=name)


def card_list(*kids: FakeElement) -> FakeElement:
    return element("AXGroup", *kids, AXSubrole="AXApplicationGroup")


def card_holder(button: FakeElement) -> FakeElement:
    return element("AXGroup", empty("id__12"), empty(":rg:"), button)


def team_heading(boss: str) -> FakeElement:
    return element(
        "AXHeading",
        static("People reporting to "),
        static(boss),
        AXTitle=f"People reporting to {boss}",
        AXValue="2",
    )


def plural(count: int) -> str:
    return f"{count} report" if count == 1 else f"{count} reports"


def org_web_area(world: OutlookWorld, person: Staff) -> FakeElement:
    regions = [
        managers_region(world, person),
        peers_region(world, person),
        empty("personInFocusDescription-1"),
        focus_region(world, person),
        reports_region(world, person),
        works_with_region(world, person),
    ]
    landmark = element(
        "AXGroup",
        navigation_bar(world, person),
        *(found for found in regions if found is not None),
        AXSubrole="AXLandmarkMain",
        AXTitle="Org Explorer",
    )
    return element("AXWebArea", landmark, AXDescription=f"{person.name} - Org Explorer")


def navigation_bar(world: OutlookWorld, person: Staff) -> FakeElement:
    away = person.email != world.owner
    return element(
        "AXGroup",
        web_button("Home", world.press_home, AXHelp="Home", AXEnabled=away),
        web_button("Back to previous profile", AXEnabled=bool(world.history)),
        web_button("Next profile", AXEnabled=False),
        web_button("Feedback"),
        AXTitle="Quick Navigation Bar",
    )


def managers_region(world: OutlookWorld, person: Staff) -> FakeElement | None:
    chain = world.chain(person)
    if not chain:
        return None
    hidden = max(0, len(chain) - VISIBLE_MANAGERS)
    shown = chain if world.managers_expanded else chain[hidden:]
    toggle: list[FakeElement] = []
    if hidden and world.managers_expanded:
        toggle = [web_button(f"Show less managers of {person.name}")]
    elif hidden:
        toggle = [
            web_button(f"Show {hidden} more hidden managers of {person.name}", world.press_expand)
        ]
    cards = [
        card_holder(
            web_button(
                manager_label(world, boss),
                world.press_go(boss.email),
                AXDOMIdentifier=f"org-explorer-manager-{index}",
            )
        )
        for index, boss in enumerate(shown)
    ]
    return region("Managers", *toggle, card_list(*cards))


def manager_label(world: OutlookWorld, person: Staff) -> str:
    boss = f", Reports to {person.boss}" if person.boss else ""
    return (
        f"{person.name}, {person.title}, {person.department}, {plural(world.count(person))}{boss}"
        f", currently: {person.presence}"
    )


def peers_region(world: OutlookWorld, person: Staff) -> FakeElement | None:
    team = world.team(person.boss)
    if not team:
        return None
    cards = [
        card_holder(web_button(peer_label(world, member), world.press_go(member.email)))
        for member in team
    ]
    return region(
        "Peers",
        team_heading(person.boss),
        card_list(*cards),
        *pager(world, "peers", f"peers of {person.name}", len(team)),
    )


def peer_label(world: OutlookWorld, person: Staff) -> str:
    count = world.count(person)
    return f"{person.name}, {plural(count)}" if count else person.name


def pager(world: OutlookWorld, name: str, label: str, size: int) -> list[FakeElement]:
    page = world.pages.get(name, 0)
    buttons = [web_button(f"Back to previous {label}")] if page else []
    if (page + 1) * world.page_size < size:
        buttons.append(web_button(f"View more {label}", world.press_page(name)))
    return buttons


def focus_region(world: OutlookWorld, person: Staff) -> FakeElement:
    count, team = world.count(person), world.team(person.name)
    direct = len(team) if world.direct_note is None else world.direct_note
    boss = f", Reports to {person.boss}" if person.boss else ""
    counts = f", {plural(count)}, {direct} direct" if count else ""
    label = (
        f"{person.name}, {person.title}, {person.department}{boss}{counts}, "
        f"currently: {person.presence} View profile of {person.name}"
    )
    places = [static(place) for place in (person.today, person.office) if place]
    summary = element(
        "AXGroup",
        element("AXImage", AXTitle=f"{person.name} away"),
        element("AXHeading", static(person.name), AXTitle=person.name, AXValue="1"),
        static(person.title),
        static(person.department),
        *([element("AXGroup", *places)] if places else []),
    )
    kids = [summary, web_button(label, world.press_profile(person))]
    if count:
        kids.append(
            element(
                "AXGroup",
                static(plural(count)),
                element("AXGroup", static(f"{direct} direct")),
                AXTitle="Reports count information",
            )
        )
    return region("Person in focus", *kids)


def reports_region(world: OutlookWorld, person: Staff) -> FakeElement | None:
    team = world.team(person.name)
    if not team:
        return None
    cards: list[FakeElement] = []
    for member in team:
        cards += [empty("id__75"), report_card(world, member)]
    return region(
        "Direct reports",
        element("AXGroup", element("AXGroup", team_heading(person.name))),
        element(
            "AXCheckBox",
            AXSubrole="AXSwitch",
            AXTitle=f"Expand team for {person.name}",
            AXValue=0,
        ),
        static("Expand team"),
        card_list(*cards),
    )


def report_card(world: OutlookWorld, person: Staff) -> FakeElement:
    note = " Reports count information" if world.count(person) else ""
    place = f" {person.today}{person.office}" if person.today or person.office else ""
    label = (
        f"{person.name} {person.presence.lower()} {person.name} {person.title}{place}"
        f"View profile of {person.name}{note}"
    )
    current = f"{person.name}, currently: {person.presence}"
    button = element("AXButton", AXTitle=label, AXEnabled=True)
    button.actions["AXPress"] = world.press_go(person.email)
    return element(
        "AXGroup",
        empty(":r7p:"),
        element("AXGroup", empty(":r7t:"), button, AXTitle=current, AXDescription=current),
        AXValue=current,
    )


def works_with_region(world: OutlookWorld, person: Staff) -> FakeElement | None:
    names = COWORKERS.get(person.email, ())
    if not names:
        return None
    staff = [world.person(name) for name in names]
    cards = [
        card_holder(
            web_button(
                f"{member.name}, {member.title}, currently: {member.presence}",
                world.press_go(member.email),
            )
        )
        for member in staff
    ]
    title = f"{person.name} also works with"
    return region(
        "Works with",
        element(
            "AXGroup",
            element("AXGroup", element("AXHeading", static(title), AXTitle=title, AXValue="2")),
            web_button(f"{title} information"),
            AXTitle=f"{title} {title} information",
        ),
        card_list(*cards),
        *pager(world, "works", f"people working with {person.name}", len(staff)),
    )


def contact_window(staff: Staff, complete: bool) -> FakeElement:
    close = element("AXButton", AXSubrole="AXCloseButton")
    toolbar = element(
        "AXGroup",
        *(
            element("AXButton", AXDescription=label)
            for label in ("Edit", "Delete", "Add to Contacts", "Add to Favorites")
        ),
        AXTitle="Toolbar",
    )
    header = element(
        "AXStaticText",
        AXDescription=staff.card_name or staff.name,
        AXValue=staff.card_name or staff.name,
        AXIdentifier="header_primary_text",
    )
    return element(
        "AXWindow",
        toolbar,
        element("AXButton", AXDescription=f"Profile picture of {staff.name}, status is "),
        header,
        element("AXTextArea", AXValue=staff.title),
        element("AXButton", AXDescription=f"Call {staff.phone}"),
        element("AXButton", AXDescription=f"Email to {staff.email}"),
        element("AXButton", AXDescription=f"Start chat with {staff.name}"),
        element("AXButton", AXDescription="Contact", AXSelected=True),
        element("AXButton", AXDescription="Organisation"),
        element("AXScrollArea", *contact_details(staff, complete)),
        close,
        AXTitle=f"{staff.name} • {ACCOUNT}",
        AXSubrole="AXStandardWindow",
        AXIdentifier="_NS:61",
    )


def contact_details(staff: Staff, complete: bool) -> list[FakeElement]:
    rows = [
        ("AXButton", "Email", staff.email),
        ("AXButton", "Chat", staff.email.lower()),
        ("AXButton", "Chat", staff.email.lower()),
        ("AXButton", "Mobile", staff.phone),
        ("AXUnknown", "Work location", staff.office),
        ("AXUnknown", "Company", staff.company),
        ("AXUnknown", "Job title", staff.title),
        ("AXUnknown", "Department", staff.department),
    ]
    heading = element(
        "AXStaticText", AXDescription="Contact information", AXValue="Contact information"
    )
    shown = [
        part for role, label, value in rows if value for part in contact_row(role, label, value)
    ]
    return [availability_area(staff, complete), heading, *shown]


def contact_row(role: str, label: str, value: str) -> list[FakeElement]:
    row = element(
        role,
        element("AXTextArea", AXValue=label),
        element("AXTextArea", AXValue=" \n"),
        element("AXTextArea", AXValue=value),
        AXDescription=f"{label}: {value}",
    )
    return [row, element("AXButton", AXDescription=f"Copy {label}")]


def availability_area(staff: Staff, complete: bool) -> FakeElement:
    status = f"{staff.presence} • Free all day" if staff.title else staff.presence
    current = element("AXTextArea", AXDescription=f"currently: {status}", AXValue=status)
    if not (complete and staff.title):
        return element(
            "AXUnknown", element("AXStaticText", current), AXDescription="Availability area"
        )
    hours = element("AXTextArea", AXValue="Work hours: 07:15 - 15:45")
    places = (
        [
            element(
                "AXStaticText",
                element("AXTextArea", AXDescription=staff.today, AXValue=staff.today),
            )
        ]
        if staff.today
        else []
    )
    clock = element(
        "AXTextArea",
        AXDescription=f"Local time for {staff.name} is 06:40. Your time zone is 3 hours ahead",
        AXValue="06:40 - Your time zone is 3 h ahead",
    )
    return element(
        "AXUnknown",
        element("AXStaticText", current, hours),
        *places,
        element("AXStaticText", clock),
        AXDescription="Availability area",
    )


def people_service(world: OutlookWorld, allow_only: str | None = None) -> PeopleService:
    waiter = fake_waiter(world.clock)
    app = AxApp(world.backend, FakeProcesses({BUNDLE: PID}), BUNDLE, "Microsoft Outlook", waiter)
    driver = replace(
        outlook_rig().driver,
        app=app,
        gateway=WorldGateway(world, app),
        windows=WindowLocator(app),
        text=TextWriter(app, world.events, FakePasteboard(), waiter),
        events=world.events,
        waiter=waiter,
    )
    guard = RecipientGuard(parse_allowlist(allow_only), "")
    return build_people(replace(fake_runtime(), recipients=guard), driver)
