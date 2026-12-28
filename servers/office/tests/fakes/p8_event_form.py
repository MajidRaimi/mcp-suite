from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass, field, replace
from datetime import UTC, date, datetime, timedelta

from fakes.guard import RecordingGuard
from fakes.p4_calendar import calendar_rig, long_date, menu, static, week_start
from fakes.p4_calendar_live import OWNER, TODAY, LiveDesk, LiveEvent, button, day_date
from fakes.p8_repeat import FakeRepeat
from office_mcp.features.calendar.ax import AxCalendar
from office_mcp.features.calendar.compose.availability import AvailabilityReader
from office_mcp.features.calendar.compose.desk import ComposeDeps
from office_mcp.features.calendar.compose.factory import CalendarCompose
from office_mcp.features.calendar.compose.page import find_page
from office_mcp.features.calendar.compose.service import EventWriter
from office_mcp.features.calendar.entry import calendar_scope
from office_mcp.features.calendar.locations import EventLocations
from office_mcp.shared.errors import AxActionError, ElementNotFoundError, TextEntryError
from office_mcp.shared.events import Key, Shortcut
from office_mcp.shared.node import Node
from office_mcp.shared.recipients import RecipientGuard, parse_allowlist

ZERO = "\u200b"
FORM_ID = "EVENT_CalendarCompose_48"
FORMATS = {"month_first": "%m/%d/%Y", "day_first": "%d/%m/%Y"}
WEEKDAYS = ("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")
SHOW_AS_ITEMS = ("Free", "Working elsewhere", "Tentative", "Busy", "Out of office")
REMINDER_ITEMS = (
    "Don\u2019t remind me",
    "At time of event",
    "5 minutes before",
    "15 minutes before",
    "30 minutes before",
    "1 hour before",
    "2 hours before",
    "12 hours before",
    "1 day before",
    "1 week before",
    "Add email reminder",
)
DIRECTORY: dict[str, tuple[str, str]] = {
    "alice@example.com": ("Alice Example", "Alice@example.com"),
    "bob@example.com": ("Bob Example", "bob@example.com"),
    "carol@contoso.com": ("Carol Contoso", "Carol@contoso.com"),
    "alex@example.com": (OWNER, "alex@example.com"),
}
JOIN_BLOCK = "Microsoft Teams meeting\nJoin: https://teams.microsoft.com/meet/1234567890"


@dataclass
class Person:
    name: str
    address: str

    def copied(self) -> str:
        return f'"{self.name}" <{self.address}>'


@dataclass
class FormState:
    title: str = ""
    body: str = "\n"
    start: datetime = datetime(2026, 11, 16, 9, 0, tzinfo=UTC)
    end: datetime = datetime(2026, 11, 16, 9, 30, tzinfo=UTC)
    all_day: bool = False
    required: list[Person] = field(default_factory=list)
    optional: list[Person] = field(default_factory=list)
    shows_optional: bool = False
    typed: dict[str, str] = field(default_factory=dict)
    location: list[str] = field(default_factory=list)
    location_typed: str = ""
    last_suggestion: bool = False
    teams: bool = False
    show_as: str = "Busy"
    reminder: str = "At time of event"
    private: bool = False
    existing: LiveEvent | None = None
    series: bool = False
    changed: bool = False
    repeat: FakeRepeat = field(default_factory=FakeRepeat)

    @property
    def invites(self) -> bool:
        return bool(self.required or self.optional)

    def people(self, section: str) -> list[Person]:
        return self.required if section == "REQUIRED" else self.optional


@dataclass
class FormDesk(LiveDesk):
    form: FormState | None = None
    stage: str = "grid"
    open_menu_name: str = ""
    editor_open: bool = False
    zones_open: bool = False
    pending_date: tuple[str, str] | None = None
    focus_at: str = ""
    late_fields: int = 0
    late_after_editor: int = 2
    opens_late: int = 2
    order: str = "month_first"
    twelve_hour: bool = False
    zone_label: str = "(UTC) Coordinated Universal Time"
    directory: dict[str, tuple[str, str]] = field(default_factory=lambda: dict(DIRECTORY))
    matches: dict[str, int] = field(default_factory=dict)
    title_typo: str = ""
    copied_text: str | None = None
    focus_lost: bool = False
    busy: dict[tuple[str, str], str] = field(default_factory=dict)
    loading: set[str] = field(default_factory=set)
    loads_at: float | None = None
    clock: Callable[[], float] = lambda: 0.0
    opens_on: datetime | None = None
    final_label: str = ""
    sends_close: bool = True
    saves_event: bool = True
    reopened_title: str = ""
    committed: list[str] = field(default_factory=list)
    sent_forms: list[FormState] = field(default_factory=list)
    mistakes: list[str] = field(default_factory=list)
    discards: int = 0
    cancel_dialog: tuple[str, ...] = ("Send", "Close")
    cancel_box: bool = True
    delete_dialog: tuple[str, ...] = ("Delete", "Cancel")
    cancel_message: str = ""
    cancel_hint: str = "Add a message (optional)\n"
    cancel_ignores_typing: bool = False
    adds_join_block: bool = True
    loses_text: bool = False
    opens_before_link: int = 0
    typed_links: tuple[Node, ...] = ()
    fails_from_look: int = 0
    names_organizer_late: bool = False
    looks: int = 0
    drops_cancelled: bool = True
    offers_final_early: bool = False
    cancel_closes: bool = False
    form_instead: int | None = None
    draft_title: str = ""
    offers_both: bool = False
    cancel_fails_late: bool = False
    blank_after_send: int = 0
    saved_people: tuple[str, ...] | None = None
    reopens: bool = True
    grid_takes_focus: bool = False
    grid_steals_focus: bool = False
    sticks_after_saving: bool = False
    delete_asks: bool = True
    delete_labels: tuple[str, ...] = ("Delete", "Cancel")
    delete_role: str = "AXButton"
    delete_question: str = "Are you sure you want to delete this event?"
    redraws_after_option: bool = False
    stuck_menu: str = ""
    drops_repeat: bool = False
    keeps_until: bool = False

    def layers(self) -> list[Node]:
        renderers: dict[str, Callable[[], list[Node]]] = {
            "form": self.form_layers,
            "scheduler": lambda: [self.scheduler()],
            "prompt": lambda: [self.prompt()],
            "cancel": lambda: [self.cancel_stage()],
            "delete": lambda: [
                self.form_dialog(),
                dialog_named("Delete event", *self.delete_labels, text=self.delete_question),
            ],
        }
        if self.stage in renderers and self.form is not None:
            return renderers[self.stage]()
        return super().layers()

    def shown_form(self) -> FormState:
        assert self.form is not None
        return self.form

    def form_layers(self) -> list[Node]:
        if self.editor_open:
            return [self.time_editor()]
        layers = [self.form_dialog()]
        menus: dict[str, tuple[str, ...]] = {
            "show-as": SHOW_AS_ITEMS,
            "reminder": REMINDER_ITEMS,
            "privacy": ("Private", "Not private"),
            "options": (
                "Request responses",
                "Allow forwarding",
                "Hide attendee list",
                "Add optional attendees",
            ),
            "pill": ("Edit", "Remove", "Copy", "Cut", "Select all", "Open contact card"),
        }
        kind = self.open_menu_name.partition(":")[0]
        if kind in menus:
            layers.append(menu(kind, *menus[kind]))
        return layers

    def form_dialog(self) -> Node:
        form = self.shown_form()
        late = self.late_fields > 0
        self.late_fields -= 1
        parts = [self.section("SUBJECT", self.title_field())]
        if not late:
            parts.extend(self.sections())
        return modal(
            static(self.heading()),
            button("Open in new window", "new-window"),
            button("Close", "form-close"),
            self.commands(),
            Node(role="AXGroup", children=tuple(parts)),
            *((tracking_pane(),) if form.existing is not None else ()),
            self.side_pane(),
        )

    def heading(self) -> str:
        form = self.shown_form()
        if form.existing is None:
            return f"{form.title} - Meeting" if form.title else "New event"
        if form.existing.recurring and not form.series:
            return f"{form.title} - Event instance - Calendar"
        return f"{form.title} - Meeting"

    def commands(self) -> Node:
        form = self.shown_form()
        reminder = f"Reminder, {form.reminder} selected"
        leave = (
            button("Cancel", "form-cancel")
            if form.invites
            else button("Delete", "form-delete", role=self.delete_role)
        )
        own = (leave, button("Duplicate event", "duplicate"))
        return Node(
            role="AXToolbar",
            title="Event form commands",
            children=(
                Node(role="AXRadioButton", title="Event", value="1", handle="kind-event"),
                Node(role="AXRadioButton", title="Series", value="0", handle="kind-series"),
                *(own if form.existing is not None else ()),
                button(form.show_as, "popup:show-as", "menur1p", role="AXPopUpButton"),
                button(reminder, "popup:reminder", "menur20", role="AXPopUpButton"),
                button("Categories", "popup:categories", "menur23", role="AXPopUpButton"),
                button(
                    "Private" if form.private else "Not private",
                    "popup:privacy",
                    "menur26",
                    role="AXPopUpButton",
                ),
                button("Print", "print"),
                *self.final_buttons(form),
            ),
        )

    def final_buttons(self, form: FormState) -> tuple[Node, ...]:
        early = self.offers_final_early or self.offers_both
        if form.existing is not None and not form.changed and not early:
            return ()
        if self.offers_both:
            return (button("Send", "final"), button("Save", "final-save"))
        if self.final_label:
            return (button(self.final_label, "final"),)
        if not form.invites:
            return (button("Save", "final"),)
        return (
            Node(
                role="AXGroup",
                children=(
                    button("Send", "final", "splitButton-r2c__primaryActionButton"),
                    button("Send", "popup:send", "splitButton-r2c__menuButton"),
                ),
            ),
        )

    def title_field(self) -> Node:
        return Node(role="AXTextField", value=self.shown_form().title, handle="title")

    def sections(self) -> list[Node]:
        form = self.shown_form()
        switch = "Microsoft Teams meeting"
        if not form.invites and not form.teams:
            switch = f"This will be turned on automatically once you add an attendee. {switch}"
        parts = [self.attendees("REQUIRED", "Invite required attendees")]
        if form.shows_optional or form.optional:
            parts.append(self.attendees("OPTIONAL", "Invite optional attendees"))
        parts.append(
            self.section(
                "DATETIME", button(self.when_text(), "when"), button("Open scheduler", "scheduler")
            )
        )
        if form.existing is not None and form.existing.recurring and not form.series:
            parts.append(button("View series", "form-series"))
        parts.append(self.location())
        parts.append(
            Node(
                role="AXCheckBox",
                subrole="AXSwitch",
                title=f" {switch}",
                value="1" if form.teams else "0",
                handle="teams",
                enabled=form.existing is None or not self.teams_locked(form),
            )
        )
        parts.append(self.body())
        return parts

    def teams_locked(self, form: FormState) -> bool:
        return form.existing is not None and SAVED[id(form.existing)].teams

    def body(self) -> Node:
        form = self.shown_form()
        link = Node(
            role="AXLink",
            title="https://teams.microsoft.com/meet/1234567890",
            dom_id="x_meet_invite_block.action.join_link",
        )
        return Node(
            role="AXTextArea",
            title="Event body",
            value=form.body,
            handle="body",
            children=(*self.typed_links, *((link,) if JOIN_BLOCK in form.body else ())),
        )

    def section(self, name: str, *children: Node) -> Node:
        return Node(role="AXGroup", dom_id=f"{FORM_ID}_{name}", children=children)

    def attendees(self, name: str, label: str) -> Node:
        form = self.shown_form()
        people, typed = form.people(name), form.typed.get(name, "")
        value = ZERO + "".join(f"\n{person.name}\nAvailable\n{ZERO}" for person in people) + typed
        pills = tuple(
            Node(
                role="AXGroup",
                title=person.name,
                classes=("personaPill", "validPill-131"),
                handle=f"pill:{name}:{index}",
            )
            for index, person in enumerate(people)
        )
        box = Node(
            role="AXTextArea", title=label, value=value, handle=f"box:{name}", children=pills
        )
        status = Node(role="AXGroup", subrole="AXApplicationStatus", children=self.status(typed))
        options = button("Response options", "popup:options", "menur3k", role="AXPopUpButton")
        return self.section(name, box, status, options)

    def status(self, typed: str) -> tuple[Node, ...]:
        found = self.directory.get(typed.casefold())
        if found is None:
            return ()
        total = self.matches.get(typed.casefold(), 1)
        return (static(f"{found[0]} - {found[1]} 1 of {total}"),)

    def location(self) -> Node:
        form = self.shown_form()
        label = "Add a room or location"
        shown = form.location or (
            ["Microsoft Teams Meeting"] if form.existing is not None and form.teams else []
        )
        if shown:
            noun = "location" if len(shown) == 1 else "locations"
            label = f"{label}, {len(shown)} {noun} selected: {'; '.join(shown)}"
        tags = tuple(button(text, f"tag:{text}") for text in form.location)
        box = Node(
            role="AXComboBox",
            title=label,
            value=form.location_typed,
            dom_id="location-suggestions-picker-input",
            handle="location",
        )
        return self.section(
            "LOCATION", Node(role="AXList", subrole="AXContentList", children=(*tags, box))
        )

    def side_pane(self) -> Node:
        day = self.shown_form().start.date()
        following = day + timedelta(days=1)
        return Node(
            role="AXGroup",
            children=(
                button(f"Go to next day {day_date(following)}", "pane-next"),
                button("Open Scheduling Assistant", "scheduler"),
            ),
        )

    def date_text(self, day: date) -> str:
        return day.strftime(FORMATS[self.order])

    def day_text(self, day: date) -> str:
        return f"{WEEKDAYS[day.weekday()]} {self.date_text(day)}"

    def clock_text(self, moment: datetime) -> str:
        if not self.twelve_hour:
            return moment.strftime("%H:%M")
        half = "PM" if moment.hour >= 12 else "AM"
        return f"{moment.hour % 12 or 12}:{moment.minute:02d} {half}"

    def when_text(self) -> str:
        form = self.shown_form()
        first, last = form.start.date(), form.end.date()
        if form.all_day:
            if first == last:
                return f"{self.day_text(first)} (All day)"
            return f"{self.day_text(first)} to {self.day_text(last)}"
        start, end = self.clock_text(form.start), self.clock_text(form.end)
        if form.repeat.on:
            return (
                f"Occurs {form.repeat.pattern()} from {start} to {end} effective "
                f"{self.day_text(first)} until {self.day_text(form.repeat.until)}"
            )
        if first == last:
            return f"{self.day_text(first)} {start} - {end}"
        return f"{self.day_text(first)}, {start} to {self.day_text(last)}, {end}"

    def combos(self) -> list[Node]:
        form = self.shown_form()
        boxes = [self.combo("Start date", self.date_text(form.start.date()))]
        if not form.all_day:
            boxes.append(self.combo("Start time", self.clock_text(form.start)))
        if form.all_day or self.zones_open or form.start.date() != form.end.date():
            boxes.append(self.combo("End date", self.date_text(form.end.date())))
        if not form.all_day:
            boxes.append(self.combo("End time", self.clock_text(form.end)))
        return boxes

    def combo(self, label: str, value: str) -> Node:
        pending = self.pending_date
        shown = pending[1] if pending is not None and pending[0] == label else value
        return Node(role="AXComboBox", title=label, value=shown, handle=f"combo:{label}")

    def time_editor(self) -> Node:
        form = self.shown_form()
        kids = self.combos()
        if not form.all_day:
            kids.append(button("Time zone", "zones"))
        if self.zones_open:
            kids.append(self.combo("Start Time Zone", self.zone_label))
            kids.append(self.combo("End Time Zone", self.zone_label))
        else:
            kids.append(self.all_day_box())
        kids.extend(form.repeat.nodes())
        return Node(
            role="AXGroup",
            subrole="AXApplicationDialog",
            classes=("fui-PopoverSurface",),
            children=tuple(kids),
        )

    def all_day_box(self) -> Node:
        checked = "1" if self.shown_form().all_day else "0"
        return Node(role="AXCheckBox", title="All day", value=checked, handle="all-day")

    def scheduler(self) -> Node:
        form = self.shown_form()
        names = list(dict.fromkeys([OWNER, *(person.name for person in form.required)]))
        when = f"{self.day_text(form.start.date())} {self.when_text().split(' ', 2)[2]}"
        text = " ".join([f"{when}.", *(self.sentence(name, form) for name in names)])
        grid = Node(
            role="AXGroup",
            subrole="AXLandmarkMain",
            title="Scheduling grid",
            children=(
                button(f"Selects the next time suggestion, {text}", "suggestion"),
                Node(role="AXButton", title=f"{text} {text}", handle="slot"),
            ),
        )
        return modal(
            static("New event"),
            button("Close", "form-close"),
            Node(
                role="AXToolbar",
                title="Event form commands",
                children=(button("Back", "scheduler-back"), button("Send", "scheduler-send")),
            ),
            *self.combos(),
            self.all_day_box(),
            grid,
        )

    def sentence(self, name: str, form: FormState) -> str:
        if name in self.loading and (self.loads_at is None or self.clock() < self.loads_at):
            return f"Status for {name} is being loaded."
        phrase = self.busy.get((name, form.start.strftime("%Y-%m-%d %H:%M")), "is free")
        return f"{name} {phrase}."

    def prompt(self) -> Node:
        if self.shown_form().invites:
            labels = ("Discard", "Save as draft", "Continue editing")
            return dialog_named("Discard changes?", *labels)
        return dialog_named("Discard event", "OK", "Cancel")

    def cancel_stage(self) -> Node:
        box = Node(
            role="AXTextArea",
            title="Cancel event and notify attendee, Add an optional message.",
            value=f"{self.cancel_hint}{self.cancel_message}",
            handle="cancel-message",
        )
        buttons = tuple(button(label, f"cancel:{label}") for label in self.cancel_dialog)
        return modal(static("Cancel event"), *((box,) if self.cancel_box else ()), *buttons)

    def page(self) -> Node:
        found = find_page(self.render())
        if found is None:
            raise ElementNotFoundError("the Teams calendar page is not open")
        return found

    def commit_form(self, node: Node, allowed: frozenset[str]) -> None:
        assert node.label().casefold() in allowed
        if node.handle == "form-cancel":
            self.stage = "cancel"
            if self.cancel_closes:
                self.leave_form()
            if self.cancel_fails_late:
                self.leave_form()
                raise AxActionError("AXPress failed on 'Cancel' (-25204)")
            return
        if self.stage == "delete" and node.label() == "Cancel":
            self.stage = "form"
            return
        self.committed.append(node.label())
        if node.handle == "form-delete" and self.delete_asks:
            self.stage = "delete"
            return
        if node.handle == "form-delete" or self.stage == "delete":
            self.delete_event()
            return
        form = self.shown_form()
        self.sent_forms.append(form)
        if not self.sends_close:
            return
        cancelled = self.stage == "cancel"
        self.leave_form()
        if cancelled:
            if self.drops_cancelled and form.existing is not None:
                self.events.remove(form.existing)
        elif self.saves_event:
            self.store(form)
            self.cards_stuck = self.sticks_after_saving

    def delete_event(self) -> None:
        existing = self.shown_form().existing
        self.leave_form()
        if self.drops_cancelled and existing is not None:
            self.events.remove(existing)

    def shown_events(self, first: date, last: date) -> tuple[Node, ...]:
        if self.committed and self.blank_after_send > 0:
            self.blank_after_send -= 1
            return ()
        return super().shown_events(first, last)

    def store(self, form: FormState) -> None:
        if self.saved_people is not None:
            form.required = [Person(*DIRECTORY[address]) for address in self.saved_people]
        if form.existing is not None:
            self.events.remove(form.existing)
        if form.teams and self.adds_join_block and JOIN_BLOCK not in form.body:
            form = replace(
                form,
                body="\n".join(filter(None, ("" if self.loses_text else form.body, JOIN_BLOCK))),
            )
        saved = event_from(form)
        self.events.extend(self.later_dates(form))
        if self.names_organizer_late:
            saved.label = saved.label.replace(f", By {OWNER}", "")
        self.events.append(saved)

    def later_dates(self, form: FormState) -> list[LiveEvent]:
        if not form.repeat.on or self.drops_repeat:
            return []
        form.repeat.on = False
        week = timedelta(days=7)
        return [event_from(replace(form, start=form.start + week, end=form.end + week))]

    def leave_form(self) -> None:
        self.form, self.stage = None, "grid"
        self.editor_open = self.zones_open = False
        self.open_menu_name = ""

    def press_control(self, handle: str) -> None:
        if handle.startswith("popup:"):
            self.open_menu_name = handle.removeprefix("popup:")
        elif handle.startswith("item:"):
            self.choose(handle.removeprefix("item:"))
        elif handle == "repeat":
            repeat = self.shown_form().repeat
            repeat.turn_on(self.shown_form().start.date())
            repeat.keeps_until = self.keeps_until
        elif handle.startswith("repeat-"):
            self.shown_form().repeat.press(handle)
        elif handle in self.form_controls():
            self.form_controls()[handle]()
        else:
            super().press_control(handle)

    def form_controls(self) -> dict[str, Callable[[], None]]:
        return {
            "new-event": self.open_new,
            "view": self.open_own,
            "form-series": self.show_series,
            "form-close": self.close_form,
            "teams": self.toggle_teams,
            "when": self.open_editor,
            "zones": self.toggle_zones,
            "all-day": self.toggle_all_day,
            "scheduler": self.open_scheduler,
            "scheduler-back": self.back_to_form,
            "OK": self.discard_form,
            "Discard": self.discard_form,
            "Continue editing": self.back_to_form,
        }

    def open_new(self) -> None:
        self.form, self.stage, self.late_fields = FormState(), "form", self.opens_late
        self.form.title = self.draft_title
        if self.opens_on is not None:
            self.form.start = self.opens_on
            self.form.end = self.opens_on + timedelta(minutes=30)

    def open_own(self) -> None:
        if self.committed and not self.reopens:
            return
        event = self.live(self.peek_for or 0)
        if event.organizer != OWNER:
            super().open_page()
            return
        self.peek_for = None
        event = event if self.form_instead is None else self.live(self.form_instead)
        self.form, self.stage, self.late_fields = form_of(event), "form", self.opens_late
        self.looks += bool(self.committed)
        if self.fails_from_look and self.looks >= self.fails_from_look:
            self.leave_form()
            return
        if self.committed and self.opens_before_link:
            self.opens_before_link -= 1
            plain = self.form.body.replace(JOIN_BLOCK, "").rstrip("\n")
            self.form = replace(self.form, teams=False, body=plain)
        if self.reopened_title and self.committed:
            self.form.title = self.reopened_title

    def show_series(self) -> None:
        self.shown_form().series = True

    def close_form(self) -> None:
        form = self.shown_form()
        blank = form.existing is None and not form.title and not form.invites
        if blank or (form.existing is not None and not form.changed):
            self.leave_form()
        else:
            self.stage = "prompt"

    def back_to_form(self) -> None:
        self.stage = "form"

    def discard_form(self) -> None:
        self.discards += 1
        self.leave_form()

    def toggle_teams(self) -> None:
        form = self.shown_form()
        form.teams, form.changed = not form.teams, True

    def open_editor(self) -> None:
        self.editor_open, self.focus_at = True, "combo:Start date"

    def toggle_zones(self) -> None:
        self.zones_open, self.focus_at = not self.zones_open, "zones"

    def toggle_all_day(self) -> None:
        form = self.shown_form()
        form.all_day, form.changed = not form.all_day, True
        if form.all_day:
            form.show_as, form.reminder = "Free", "15 hours before"
        else:
            form.start = datetime.combine(form.start.date(), datetime.min.time(), tzinfo=UTC)
            form.end = form.start + timedelta(minutes=30)

    def open_scheduler(self) -> None:
        self.stage = "scheduler"

    def choose(self, item: str) -> None:
        form = self.shown_form()
        kind, _, target = self.open_menu_name.partition(":")
        self.open_menu_name = ""
        if kind == self.stuck_menu:
            return
        form.changed = form.changed or form.existing is None or kind in ("options", "pill")
        if kind == "show-as":
            form.show_as = item
        elif kind == "reminder":
            form.reminder = item
        elif kind == "privacy":
            form.private = item == "Private"
        elif kind == "options" and item == "Add optional attendees":
            form.shows_optional = True
        elif kind == "pill" and item == "Remove":
            section, _, index = target.partition(":")
            form.people(section).pop(int(index))
        if form.existing is not None and kind in ("show-as", "reminder", "privacy"):
            self.save_options(form, form.existing)

    def save_options(self, form: FormState, existing: LiveEvent) -> None:
        saved = replace(
            form_of(existing), show_as=form.show_as, reminder=form.reminder, private=form.private
        )
        stored = event_from(saved)
        existing.label = stored.label
        SAVED[id(existing)] = SAVED[id(stored)]
        if self.redraws_after_option:
            form.title, form.start, form.end = saved.title, saved.start, saved.end

    def open_menu(self, node: Node) -> None:
        self.open_menu_name = str(node.handle)

    def set_text(self, node: Node, text: str) -> None:
        form, handle = self.shown_form(), str(node.handle)
        form.changed = form.changed or form.existing is None or handle != "body"
        if handle == "title":
            form.title = self.title_typo or text
        elif handle == "body":
            form.body = text
        elif handle == "location":
            form.location_typed, form.last_suggestion = text, False
        elif handle == "cancel-message":
            self.cancel_message = text
        elif handle.startswith("combo:"):
            self.pending_date = (handle.removeprefix("combo:"), text)

    def focus(self, node: Node) -> None:
        super().focus(node)
        stolen, self.grid_takes_focus = self.grid_takes_focus, False
        if stolen:
            raise TextEntryError("the text box did not take keyboard focus")
        self.move_focus(str(node.handle))

    def move_focus(self, handle: str) -> None:
        pending = self.pending_date
        if pending is not None and handle != f"combo:{pending[0]}" and "date" in pending[0]:
            self.take_date(*pending)
        self.focus_at = handle

    def take_date(self, label: str, text: str) -> None:
        self.pending_date = None
        form = self.shown_form()
        day = datetime.strptime(text, FORMATS[self.order]).date()
        length = form.end - form.start
        self.grid_takes_focus = self.grid_steals_focus and self.stage == "scheduler"
        if label == "Start date":
            form.start = datetime.combine(day, form.start.timetz())
            form.end = form.start + length
        else:
            form.end = datetime.combine(day, form.end.timetz())

    def take_time(self, label: str, text: str) -> None:
        self.pending_date = None
        form = self.shown_form()
        shape = "%I:%M %p" if self.twelve_hour else "%H:%M"
        clock = datetime.strptime(text, shape).replace(tzinfo=UTC).timetz()
        length = form.end - form.start
        if label == "Start time":
            form.start = datetime.combine(form.start.date(), clock)
            form.end = form.start + length
        else:
            form.end = datetime.combine(form.end.date(), clock)

    def press_in(self, node: Node, shortcut: Shortcut) -> None:
        handle = str(node.handle)
        self.move_focus(handle)
        if self.focus_lost:
            raise TextEntryError("the text box did not take keyboard focus")
        if shortcut.key is Key.ESCAPE:
            self.escape_from(handle)
        elif handle == "repeat-unit":
            self.shown_form().repeat.key(shortcut.key)
        elif handle.startswith("combo:") and shortcut.key is Key.RETURN:
            self.commit_combo(handle.removeprefix("combo:"))
        elif handle.startswith("box:") and shortcut.key is Key.RETURN:
            self.commit_person(handle.removeprefix("box:"))
        elif handle == "body" and shortcut.key is Key.DELETE:
            self.shown_form().body = self.shown_form().body[1:]
        elif handle == "cancel-message" and shortcut.key is Key.DELETE:
            self.cancel_message = self.cancel_message[1:]
        elif handle == "location":
            self.location_key(shortcut.key)

    def commit_combo(self, label: str) -> None:
        if "date" in label:
            self.mistakes.append("Return on a date opens the date picker")
            return
        if self.pending_date is not None:
            self.take_time(*self.pending_date)

    def commit_person(self, section: str) -> None:
        form = self.shown_form()
        found = self.directory.get(form.typed.pop(section, "").casefold())
        if found is None:
            self.mistakes.append("Return without a suggestion")
            return
        first = not form.invites
        form.people(section).append(Person(*found))
        form.teams = form.teams or form.existing is None or first
        form.changed = True

    def location_key(self, key: Key) -> None:
        form = self.shown_form()
        if key is Key.UP:
            form.last_suggestion = True
        elif key is Key.RETURN and form.location_typed:
            suffix = "" if form.last_suggestion else " BV"
            form.location.append(f"{form.location_typed}{suffix}")
            form.location_typed = ""
        elif key is Key.DELETE and form.location and not form.location_typed:
            form.location.pop()

    def escape(self, node: Node | None) -> None:
        if node is not None:
            self.move_focus(str(node.handle))
        self.escape_from(self.focus_at)

    def escape_from(self, handle: str) -> None:
        if self.stage == "cancel":
            self.stage = "form"
        elif self.open_menu_name:
            self.open_menu_name = ""
        elif self.editor_open and handle.startswith("combo:"):
            self.editor_open = self.zones_open = False
            self.late_fields = self.late_after_editor

    def type_in(self, node: Node, text: str) -> None:
        if self.focus_lost:
            raise TextEntryError("the attendee box lost keyboard focus")
        if node.handle == "body":
            form = self.shown_form()
            form.body, form.changed = f"\u00a0{form.body}", True
            return
        if node.handle == "cancel-message":
            self.cancel_message = f"\u00a0{self.cancel_message}"
            self.cancel_hint = self.cancel_hint if self.cancel_ignores_typing else ""
            return
        section = str(node.handle).removeprefix("box:")
        self.shown_form().typed[section] = text

    def copy_all(self, node: Node) -> str:
        if self.copied_text is not None:
            return self.copied_text
        section = str(node.handle).removeprefix("box:")
        return "; ".join(person.copied() for person in self.shown_form().people(section))


class DeskForm:
    def __init__(self, desk: FormDesk) -> None:
        self._desk = desk

    def forget_page(self) -> None:
        return None

    def page(self) -> Node:
        return self._desk.page()

    def press(self, node: Node) -> None:
        self._desk.press(node)

    def commit(self, node: Node, allowed: frozenset[str]) -> None:
        self._desk.commit_form(node, allowed)

    def open_menu(self, node: Node) -> None:
        self._desk.open_menu(node)

    def set_text(self, node: Node, text: str) -> None:
        self._desk.set_text(node, text)

    def focus(self, node: Node) -> None:
        self._desk.focus(node)

    def press_in(self, node: Node, shortcut: Shortcut) -> None:
        self._desk.press_in(node, shortcut)

    def escape(self, node: Node | None) -> None:
        self._desk.escape(node)

    def type_in(self, node: Node, text: str) -> None:
        self._desk.type_in(node, text)

    def copy_all(self, node: Node) -> str:
        return self._desk.copy_all(node)


def modal(*children: Node) -> Node:
    trap = Node(role="AXGroup", classes=("ms-Dialog-main",), children=children)
    return Node(
        role="AXGroup",
        subrole="AXApplicationDialog",
        children=(Node(role="AXGroup", subrole="AXDocument", children=(trap,)),),
    )


def dialog_named(title: str, *labels: str, text: str = "") -> Node:
    return Node(
        role="AXGroup",
        subrole="AXApplicationDialog",
        title=title,
        children=(
            Node(role="AXHeading", title=title, value="1"),
            *((static(text),) if text else ()),
            *(button(label) for label in labels),
        ),
    )


def tracking_pane() -> Node:
    return Node(
        role="AXGroup",
        subrole="AXLandmarkRegion",
        title="Tracking Pane",
        children=(button("Close", "tracking-close"),),
    )


def event_from(form: FormState) -> LiveEvent:
    first, last = form.start.date(), form.end.date()
    if form.all_day:
        when = f"all day event, {weekday_day(first)}"
        when += f" to {weekday_day(last)}" if last != first else ""
    else:
        start, end = form.start.strftime("%H:%M"), form.end.strftime("%H:%M")
        when = f"{start} to {end}, {weekday_day(first)}"
        if last != first:
            when = f"{start}, {weekday_day(first)} to {end}, {weekday_day(last)}"
    place = "Microsoft Teams Meeting" if form.teams else "; ".join(form.location)
    tail = [part for part in (place, f"By {OWNER}" if form.invites else "", form.show_as) if part]
    event = LiveEvent(form.title, first, organizer=OWNER, last_day=last)
    event.label = ", ".join([form.title, when, *tail])
    recurring = form.existing is not None and form.existing.recurring
    event.recurring = recurring
    if recurring:
        event.label += ", Recurring event"
    SAVED[id(event)] = replace(form, existing=None, changed=False, series=False)
    return event


SAVED: dict[int, FormState] = {}


def form_of(event: LiveEvent) -> FormState:
    saved = SAVED[id(event)]
    return replace(
        saved,
        existing=event,
        required=list(saved.required),
        optional=list(saved.optional),
        location=list(saved.location),
    )


def weekday_day(day: date) -> str:
    return long_date(day).replace(f" {day.day},", f" {day.day:02d},")


def own_meeting(
    subject: str = "Atlas review",
    people: tuple[str, ...] = ("alice@example.com",),
    recurring: bool = False,
    body: str = "Agenda",
    teams: bool = False,
) -> LiveEvent:
    source = LiveEvent(subject, TODAY, organizer=OWNER, recurring=recurring)
    return event_from(
        FormState(
            title=subject,
            body=body,
            required=[Person(*DIRECTORY[address]) for address in people],
            teams=teams,
            existing=source,
        )
    )


@dataclass
class ComposeRig:
    desk: FormDesk
    compose: CalendarCompose
    guard: RecordingGuard
    locations: EventLocations
    clock: Callable[[], float]


def compose_rig(
    *events: LiveEvent, allowlist: str = "", guard: RecordingGuard | None = None
) -> ComposeRig:
    desk = FormDesk(list(events), week_first=week_start(TODAY))
    checks = guard or RecordingGuard()
    rig = calendar_rig(desk, guard=checks)
    recipients = RecipientGuard(parse_allowlist(allowlist or None), "48:notes")
    locations = EventLocations()
    deps = ComposeDeps(
        form=DeskForm(desk),
        calendar=AxCalendar(desk, rig.text, rig.driver.waiter, window=desk),
        scope=calendar_scope(rig.driver),
        waiter=rig.driver.waiter,
        today=lambda: TODAY,
        zone=UTC,
        recipients=recipients,
        guard=checks,
        locations=locations,
    )
    compose = CalendarCompose(EventWriter(deps), AvailabilityReader(deps), UTC)
    return ComposeRig(desk, compose, checks, locations, rig.driver.waiter.clock)
