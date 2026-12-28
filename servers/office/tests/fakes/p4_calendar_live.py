from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass, field, replace
from datetime import date, timedelta

from fakes.p4_calendar import (
    MONTH_NAMES,
    VIEWS,
    WEEK,
    WEEKDAY_NAMES,
    CalendarDesk,
    CalendarRig,
    DeskEvent,
    calendar_rig,
    group,
    long_date,
    menu,
    static,
    week_start,
)
from office_mcp.features.calendar.ax import AxCalendar
from office_mcp.features.calendar.entry import calendar_scope
from office_mcp.features.calendar.service import CalendarDeps, CalendarService
from office_mcp.shared.events import Key, Shortcut
from office_mcp.shared.node import Node
from office_mcp.shared.recipients import RecipientGuard

OWNER = "Alex Example"
TODAY = date(2026, 11, 15)
JUMP = "Jump to a specific date or date range."
FORM = "EVENT_CalendarCompose_7"
JOIN_LINK = "https://teams.microsoft.com/meet/1234567890?p=invented"
VISIBLE_ROWS = 2


def day_date(day: date) -> str:
    return f"{MONTH_NAMES[day.month - 1]} {day.day:02d}, {day.year}"


def live_range(first: date, last: date) -> str:
    start = f"{MONTH_NAMES[first.month - 1]} {first.day:02d}"
    if first.year != last.year:
        return f"{start}, {first.year} \u2013 {day_date(last)}"
    if first.month != last.month:
        return f"{start} \u2013 {day_date(last)}"
    return f"{start}\u2013{last.day:02d}, {last.year}"


def month_start(day: date) -> date:
    return day.replace(day=1)


def next_month(first: date) -> date:
    return month_start(first + timedelta(days=32))


def previous_month(first: date) -> date:
    return month_start(first - timedelta(days=1))


def button(title: str, handle: str = "", dom_id: str = "", role: str = "AXButton") -> Node:
    return Node(role=role, title=title, handle=handle or title, dom_id=dom_id)


@dataclass
class Invitee:
    name: str
    answer: str = "Didn't respond"
    required: bool = True


@dataclass
class LiveEvent(DeskEvent):
    label: str = ""
    last_day: date | None = None
    series: str = ""
    page_location: str = "No location added"
    answered: str = "You didn't respond"
    invitees: tuple[Invitee, ...] = ()
    body: tuple[Node, ...] = ()
    join_link: str = JOIN_LINK

    def title(self) -> str:
        return self.label or super().title()

    def days(self) -> tuple[date, date]:
        return self.day, self.last_day or self.day


@dataclass
class LiveDesk(CalendarDesk):
    view: str = WEEK
    picker_month: date = field(default_factory=lambda: month_start(TODAY))
    shows_picker: bool = True
    counts_events: bool = True
    announced_extra: int = 0
    ghost_slot: bool = False
    restless: bool = False
    renders_late: int = 0
    page_for: int | None = None
    page_shows_series: bool = False
    page_opens: bool = True
    scrolled: int = 0
    typed_subject: str | None = None
    invited_on_form: str = ""
    commit_label: str = ""
    close_calls: int = 0
    open_question: str = ""
    week_buttons_stuck: bool = False
    today_stuck: bool = False
    page_has_changes: bool = False
    rows_scroll: bool = True
    toolbar_folded: bool = False
    nudge_unfolds: bool = True
    nudges: int = 0

    def calendar(self) -> list[Node]:
        return [
            Node(
                role="AXWebArea",
                title=f"Calendar - {OWNER} - Outlook",
                handle="area",
                children=tuple(self.layers()),
            )
        ]

    def layers(self) -> list[Node]:
        if self.typed_subject is not None:
            return [self.new_event_form()]
        if self.open_question:
            return [dialog(Node(role="AXHeading", title=self.open_question))]
        if self.page_for is not None:
            return [self.event_page(self.live(self.page_for))]
        return self.grid_layers()

    def live(self, index: int) -> LiveEvent:
        event = self.events[index]
        assert isinstance(event, LiveEvent)
        return event

    def grid_layers(self) -> list[Node]:
        first, last = self.shown_days()
        shown = self.shown_events(first, last)
        if self.restless:
            label = f"Draft {self.snapshots}, 10:00 to 10:30, {long_date(first)}, Busy"
            shown = (*shown, button(label, "restless"))
        late = self.renders_late > 0
        self.renders_late -= 1
        layers = [self.month_picker()] if self.shows_picker else []
        layers.append(self.toolbar(first, last))
        if self.counts_events:
            layers.append(self.loaded(0 if late else len(shown) + self.announced_extra))
        layers.append(self.grid(() if late else shown))
        if self.view_menu:
            layers.append(menu("view", "Day", "More Day options", *VIEWS[1:], "Split view"))
        if self.peek_for is not None:
            layers.append(self.peek(self.events[self.peek_for]))
        return layers

    def shown_events(self, first: date, last: date) -> tuple[Node, ...]:
        return tuple(
            self.event_node(event, f"event:{index}")
            for index, event in enumerate(self.events)
            if isinstance(event, LiveEvent) and event.days()[0] <= last and event.days()[1] >= first
        )

    def grid(self, shown: tuple[Node, ...]) -> Node:
        slot = button(f"03:00 to 04:00, {long_date(TODAY)}", "slot", "selectedInterval_id__15")
        return Node(
            role="AXGroup",
            subrole="AXLandmarkMain",
            title="calendar view, current time: Sun 14:36",
            children=(*((slot,) if self.ghost_slot else ()), *shown),
        )

    def loaded(self, count: int) -> Node:
        first, last = self.shown_days()
        return static(f"Loaded {count} events in 1 selected calendars {live_range(first, last)}.")

    def month_picker(self) -> Node:
        shown = self.picker_month
        days = tuple(
            button(f"{day.day}, {MONTH_NAMES[day.month - 1]}, {day.year}", f"day:{day}")
            for day in (week_start(shown) + timedelta(days=step) for step in range(42))
        )
        before, after = previous_month(shown), next_month(shown)
        return Node(
            role="AXGroup",
            subrole="AXLandmarkNavigation",
            title="date selection, Jump to date selection",
            children=(
                button(
                    f"{MONTH_NAMES[shown.month - 1]} {shown.year}, select to change the month",
                    "month",
                ),
                button(f"Go to previous month {MONTH_NAMES[before.month - 1]}", "month-prev"),
                button(f"Go to next month {MONTH_NAMES[after.month - 1]}", "month-next"),
                Node(role="AXTable", children=(Node(role="AXRow", children=days),)),
            ),
        )

    def nudge(self, element: object) -> bool:
        assert element == "area"
        self.nudges += 1
        self.toolbar_folded = self.toolbar_folded and not self.nudge_unfolds
        return True

    def toolbar(self, first: date, last: date) -> Node:
        if self.toolbar_folded:
            overflow = Node(
                role="AXPopUpButton",
                dom_id="CalendarSurfaceToolbar_OverflowMenu",
                handle="overflow",
            )
            return Node(role="AXToolbar", title="Calendar toolbar", children=(overflow,))
        week = timedelta(days=7)
        return Node(
            role="AXToolbar",
            title="Calendar toolbar",
            children=(
                button(f"Go to today {day_date(TODAY)}", "today"),
                button(
                    f"Go to previous week {live_range(first - week, last - week)} (Week 46)", "prev"
                ),
                button(
                    f"Go to next week {live_range(first + week, last + week)} (Week 48)", "next"
                ),
                button(f"{live_range(first, last)}, {JUMP}", "range"),
                button(
                    f"Change the view of your calendar, button. {self.view} selected",
                    "picker",
                    role="AXPopUpButton",
                ),
                button("Meet now", "meet-now"),
                button("Join with an ID", "join-id"),
                button("Create a new event.", "new-event"),
            ),
        )

    def peek(self, event: DeskEvent) -> Node:
        assert isinstance(event, LiveEvent)
        own = event.organizer == OWNER
        accepted = sum(person.answer == "Accepted" for person in event.invitees)
        counted = f"{accepted} of {len(event.invitees)} accepted"
        shown = f"You're the organizer, {counted}" if own else counted
        kids = [
            Node(
                role="AXGroup",
                title="Title",
                help=event.subject,
                children=(static(f"{event.subject[:20]}..."),),
            ),
            button("View event", "view"),
            button("Join", "join"),
            button("Chat", "chat"),
            group("Time", event.card_time(), *(("Series",) if event.recurring else ())),
            group("Location", button(event.location, "location")) if event.location else group(""),
            button(f"Opens card for {event.organizer}", "organizer", role="AXPopUpButton"),
            *(static(piece) for piece in shown.partition(", ")),
        ]
        if not own and event.answered == "You didn't respond":
            kids.extend(self.rsvp_controls())
        return Node(role="AXGroup", classes=("ms-Callout", "ms-Callout-main"), children=tuple(kids))

    def rsvp_controls(self) -> tuple[Node, ...]:
        return (
            button("RSVP to this event", "rsvp", role="AXPopUpButton"),
            Node(role="AXCheckBox", title="Email organizer", value="1", handle="email"),
            Node(role="AXTextArea", value=self.message, handle="message"),
            button("Accept", "accept"),
            button("Decline", "decline"),
            button("Follow", "follow"),
            button("More options", "more", dom_id="menur12"),
        )

    def event_page(self, event: LiveEvent) -> Node:
        kind = "Event series" if self.page_shows_series else "Event instance"
        when = event.series if self.page_shows_series else event.card_time()
        names = ", ".join([*(person.name for person in event.invitees), event.organizer])
        body = Node(role="AXGroup", children=event.body)
        fields = Node(
            role="AXGroup",
            children=(
                form_group("SUBJECT", self.subject_field(event)),
                form_group("ATTENDEES", Node(role="AXGroup", title=names)),
                form_group("DATETIME", static(when)),
                form_group("LOCATION", static(event.page_location)),
                Node(
                    role="AXGroup",
                    children=(
                        Node(
                            role="AXCheckBox",
                            subrole="AXSwitch",
                            title=" Microsoft Teams meeting",
                            value="1" if event.join_link else "0",
                        ),
                    ),
                ),
                body,
                button("Agenda", dom_id="CollabSpaceCreator#CalendarCompose_7"),
                Node(role="AXLink", title=event.join_link, handle="join-link"),
            ),
        )
        return dialog(
            static(f"{event.subject} - {kind} - Calendar"),
            button("Open in new window", "new-window"),
            button("Close", "page-close"),
            button("Tracking", "tracking"),
            *((button(self.commit_label, "commit"),) if self.commit_label else ()),
            *((button("View series", "series"),) if event.recurring else ()),
            button("Accept", "page-accept"),
            fields,
            self.tracking(event),
        )

    def subject_field(self, event: LiveEvent) -> Node:
        if event.organizer == OWNER:
            return Node(role="AXTextField", value=event.subject)
        return static(event.subject)

    def tracking(self, event: LiveEvent) -> Node:
        rows = self.tracking_rows(event)
        window = rows[self.scrolled : self.scrolled + VISIBLE_ROWS + 2]
        return Node(
            role="AXGroup",
            title="Tracking pane",
            children=(
                Node(role="AXHeading", title="Organizer"),
                form_group(
                    "ORGANIZER",
                    button(
                        f"Open Profile Card for {event.organizer}, Status: ",
                        role="AXPopUpButton",
                    ),
                ),
                Node(role="AXHeading", title="Attendees"),
                static(event.answered),
                Node(role="AXOutline", children=tuple(window)),
                button("Close", "tracking-close"),
            ),
        )

    def tracking_rows(self, event: LiveEvent) -> list[Node]:
        rows: list[Node] = []
        for answer in ("Accepted", "Tentative", "Declined", "Didn't respond"):
            people = [person for person in event.invitees if person.answer == answer]
            if people:
                rows.append(outline_row(f"{answer}: {len(people)}"))
            for person in people:
                kind = "Required" if person.required else "Optional"
                rows.append(outline_row(f"Open Profile Card for {person.name}, Status: {kind}"))
        return rows

    def new_event_form(self) -> Node:
        subject = self.typed_subject or ""
        prompt = "Invite required attendees"
        chips = f"\u200b\n{self.invited_on_form}\nUnavailable\n\u200b"
        return dialog(
            static(f"{subject} - Meeting" if subject else "New event"),
            button("Close", "page-close"),
            button("Send" if self.invited_on_form else "Save", "commit"),
            form_group("SUBJECT", Node(role="AXTextField", value=subject)),
            form_group(
                "REQUIRED",
                Node(
                    role="AXTextArea",
                    title=prompt,
                    value=chips if self.invited_on_form else prompt,
                ),
            ),
            form_group("DATETIME", button("Mon 11/16/2026 03:00 - 04:00")),
            Node(role="AXTextArea", title="Event body", value="\n"),
        )

    def press_control(self, handle: str) -> None:
        moves: dict[str, Callable[[], None]] = {
            "month-next": lambda: self.turn_picker(next_month(self.picker_month)),
            "month-prev": lambda: self.turn_picker(previous_month(self.picker_month)),
            "view": self.open_page,
            "series": self.open_series,
        }
        if handle.startswith("day:"):
            self.show_day(date.fromisoformat(handle.removeprefix("day:")))
        elif handle in moves:
            moves[handle]()
        elif (handle == "today" and self.today_stuck) or (
            handle in ("next", "prev") and self.week_buttons_stuck
        ):
            return
        else:
            super().press_control(handle)

    def close_popups(self) -> int:
        self.close_calls += 1
        return super().close_popups()

    def turn_picker(self, month: date) -> None:
        self.picker_month = month

    def show_day(self, day: date) -> None:
        self.week_first = week_start(day)

    def open_page(self) -> None:
        if self.page_opens:
            self.page_for, self.peek_for = self.peek_for, None

    def open_series(self) -> None:
        self.page_shows_series = True

    def scroll_into_view(self, node: Node) -> None:
        super().scroll_into_view(node)
        if self.rows_scroll:
            self.scrolled += VISIBLE_ROWS

    def press_key(self, shortcut: Shortcut) -> None:
        self.keys.append(shortcut)
        if shortcut.key is not Key.ESCAPE:
            return
        self.leave_title_box()
        if self.open_question:
            self.open_question = ""
        elif self.page_for is not None and self.page_has_changes:
            self.open_question = "Discard changes?"
        elif self.page_for is not None:
            self.page_for, self.page_shows_series, self.scrolled = None, False, 0
        elif self.typed_subject == "":
            self.typed_subject = None
        elif self.typed_subject is not None:
            self.open_question = "Discard event"
        else:
            self.peek_for = None


def dialog(*children: Node) -> Node:
    return Node(
        role="AXGroup",
        subrole="AXApplicationDialog",
        children=(Node(role="AXDocument", children=children),),
    )


def form_group(name: str, *children: Node) -> Node:
    return Node(role="AXGroup", dom_id=f"{FORM}_{name}", children=children)


def outline_row(title: str) -> Node:
    return Node(role="AXRow", subrole="AXOutlineRow", title=title, handle=title)


def paragraph(*pieces: str) -> Node:
    return Node(role="AXGroup", children=tuple(static(piece) for piece in pieces))


def invitation(subject: str, day: date, hours: str = "10:00 to 10:30") -> LiveEvent:
    return LiveEvent(
        subject,
        day,
        label=(
            f"{subject}, {hours}, {WEEKDAY_NAMES[day.weekday()]}, {day_date(day)}, "
            "Microsoft Teams Meeting, By Jane Doe, Tentative"
        ),
        invitees=(Invitee("Alex Example"), Invitee("Bob Sample", "Accepted")),
    )


def own_appointment(subject: str, day: date) -> LiveEvent:
    return LiveEvent(
        subject,
        day,
        organizer=OWNER,
        label=f"{subject}, 12:00 to 13:00, {WEEKDAY_NAMES[day.weekday()]}, {day_date(day)}, Busy",
        join_link="",
    )


def live_rig(desk: LiveDesk) -> CalendarRig:
    rig = calendar_rig(desk)
    waiter = rig.driver.waiter
    deps = CalendarDeps(
        gateway=AxCalendar(desk, rig.text, waiter, window=desk),
        scope=calendar_scope(rig.driver),
        waiter=waiter,
        today=lambda: TODAY,
        zone=rig.driver.zone,
        recipients=RecipientGuard(None, "48:notes"),
        guard=rig.guard,
    )
    return replace(rig, service=CalendarService(deps, rig.locations))
