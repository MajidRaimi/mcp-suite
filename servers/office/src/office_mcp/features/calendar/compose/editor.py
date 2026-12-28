from __future__ import annotations

from contextlib import suppress
from datetime import tzinfo

from office_mcp.features.calendar.compose.clock import ClockEditor, ClockReading
from office_mcp.features.calendar.compose.gateway import FormGateway
from office_mcp.features.calendar.compose.models import EventPlan, FormReading
from office_mcp.features.calendar.compose.options import (
    OptionsEditor,
    shown_privacy,
    shown_reminder,
    shown_show_as,
)
from office_mcp.features.calendar.compose.page import (
    BACK,
    START_DATE,
    Section,
    Stage,
    action_button,
    answers_invitation,
    body_field,
    checked,
    close_button,
    combo,
    command_buttons,
    dialogs,
    discard_prompt,
    folded,
    form_dialog,
    is_complete,
    is_occurrence,
    join_link,
    location_tags,
    location_text,
    new_event_button,
    pills,
    prompt_button,
    required,
    scheduler_dialog,
    series_button,
    stage_of,
    teams_switch,
    time_editor,
    title_field,
    visible_labels,
    when_button,
)
from office_mcp.features.calendar.compose.people import PeopleEditor
from office_mcp.features.calendar.compose.place import PlaceEditor
from office_mcp.features.calendar.compose.repeat import RepeatEditor
from office_mcp.features.calendar.compose.rich_text import write_noticed
from office_mcp.features.calendar.identity import Likeness, text_likeness
from office_mcp.features.calendar.models import CalendarEvent
from office_mcp.features.calendar.peek import view_button
from office_mcp.shared.drafts import written_exactly
from office_mcp.shared.errors import (
    ActionNotVerifiedError,
    ComposeBusyError,
    MenuStuckError,
    OfficeError,
    SendRefusedError,
    TextEntryError,
    UiTimeoutError,
)
from office_mcp.shared.node import Node
from office_mcp.shared.waiting import Waiter

FORM_WAIT = 12.0
FIELD_WAIT = 4.0
SAME_WAIT = 3.0
LEAVE_WAIT = 5.0
SENT_WAIT = 20.0
SAVE_WAIT = 1.5
LEAVE_ROUNDS = 8
SEND_LABELS = frozenset({"send", "send update"})
SAVE_LABELS = frozenset({"save"})
FINAL_LABELS = SEND_LABELS | SAVE_LABELS
NEXT_STAGES: dict[Stage, frozenset[Stage]] = {
    Stage.PROMPT: frozenset({Stage.GRID}),
    Stage.FORM: frozenset({Stage.GRID, Stage.PROMPT}),
}
NOT_ORGANIZER = (
    "only events the owner organizes can be changed or canceled here; answer an invitation with "
    "calendar_respond. Nothing was sent."
)
NOT_BLANK = (
    "the new event form already had something in it (a draft of the owner), so it was not used and "
    "was left open; finish or discard it in Teams first. Nothing was sent."
)
OTHER_FORM = (
    "Teams opened the form of another event than the one asked for, or its title and time could "
    "not be read, so it was closed; nothing was sent"
)
FOCUSABLE = frozenset({"AXTextField", "AXTextArea", "AXComboBox", "AXButton"})


def final_button(form: Node) -> Node | None:
    sends = command_buttons(form, SEND_LABELS)
    saves = command_buttons(form, SAVE_LABELS)
    if sends and saves:
        return None
    return action_button(form, FINAL_LABELS)


def is_filled(form: Node) -> bool:
    title = title_field(form)
    typed = title is not None and bool(title.value.strip())
    invited = any(pills(form, section) for section in Section)
    return typed or invited or bool(location_tags(form))


class EventForm:
    def __init__(self, gateway: FormGateway, waiter: Waiter, zone: tzinfo) -> None:
        self._gateway = gateway
        self._waiter = waiter
        self.people = PeopleEditor(gateway, waiter)
        self.clock = ClockEditor(gateway, waiter, zone)
        self.repeating = RepeatEditor(gateway, waiter, self.clock)
        self.options = OptionsEditor(gateway, waiter)
        self.place = PlaceEditor(gateway, waiter)
        self.opened = False
        self.uncertain = False
        self.committed = False

    @property
    def may_have_sent(self) -> bool:
        return self.committed or self.uncertain

    def open_new(self) -> Node:
        page = self._waiter.until(self._grid, FIELD_WAIT)
        if page is None:
            raise ComposeBusyError(
                "another window is open in the Teams calendar; finish or close it first"
            )
        button = required(new_event_button(page), "New event button")
        self.opened = True
        self._gateway.press(button)
        ready = self._waiter.until(self._complete_form, FORM_WAIT)
        form = ready or form_dialog(self._gateway.page())
        if form is not None and is_filled(form):
            self.opened = False
            raise ComposeBusyError(NOT_BLANK)
        return ready or self.ready()

    def ready(self) -> Node:
        return self._waiter.require(
            self._complete_form,
            lambda: UiTimeoutError("the Teams event form did not load; nothing was sent"),
            FORM_WAIT,
        )

    def open_existing(self, card: Node, event: CalendarEvent) -> Node:
        button = required(view_button(card), "View event button on its card")
        self.opened = True
        self._gateway.press(button)
        form = self._waiter.require(
            self._readable_form,
            lambda: UiTimeoutError("the Teams event form did not load; nothing was sent"),
            FORM_WAIT,
        )
        if answers_invitation(form) or not is_complete(form):
            raise SendRefusedError(NOT_ORGANIZER)
        shown = self._waiter.until(lambda: self._form_of(event), SAME_WAIT)
        if shown is None:
            raise SendRefusedError(OTHER_FORM)
        return shown

    def show_series(self) -> Node:
        self._gateway.press(required(series_button(self.current()), "View series button"))
        return self._waiter.require(
            self._series_form,
            lambda: UiTimeoutError("the Teams event form did not show the series"),
            FORM_WAIT,
        )

    def current(self) -> Node:
        return required(form_dialog(self._gateway.page()), "open form")

    def fill(self, plan: EventPlan) -> None:
        self.write_title(plan.subject)
        self.people.add(Section.REQUIRED, plan.required)
        self.people.add(Section.OPTIONAL, plan.optional)
        self.set_teams(plan.teams_meeting)
        if plan.location:
            self.place.write(plan.location)
        if plan.body:
            self.write_body(plan.body)
        self.clock.write(plan.span)
        if plan.show_as is not None:
            self.options.choose_show_as(plan.show_as)
        if plan.reminder_minutes is not None:
            self.options.choose_reminder(plan.reminder_minutes)
        if plan.private:
            self.options.choose_privacy(True)

    def write_title(self, text: str) -> None:
        field = required(title_field(self.current()), "title box")
        self._gateway.set_text(field, text)
        self._require_text("title", text)

    def write_body(self, text: str) -> None:
        field = required(body_field(self.current()), "event body")
        write_noticed(self._gateway, field, text, lambda: self._require_text("body", text))

    def set_teams(self, wanted: bool) -> None:
        switch = required(teams_switch(self.current()), "Microsoft Teams meeting switch")
        if checked(switch) == wanted:
            return
        if switch.enabled is False:
            raise SendRefusedError(
                "Teams does not let the online meeting of this event be changed; pass "
                f"teams_meeting={str(not wanted).lower()} to leave it as it is. Nothing was sent"
            )
        self._gateway.press(switch)
        self._waiter.require(
            lambda: self._teams_is(wanted),
            lambda: ActionNotVerifiedError(
                "the Microsoft Teams meeting switch did not change; nothing was sent"
            ),
            FIELD_WAIT,
        )

    def read(self) -> FormReading:
        return self.read_with(self.clock.read())

    def read_with(self, clock: ClockReading) -> FormReading:
        attendees = self.people.read(Section.REQUIRED)
        optional = self.people.read(Section.OPTIONAL)
        form = self.ready()
        switch = required(teams_switch(form), "Microsoft Teams meeting switch")
        action = final_button(form)
        return FormReading(
            title=required(title_field(form), "title box").value,
            span=clock.span,
            zone_offset=clock.offset,
            required=attendees,
            optional=optional,
            location=location_text(form),
            teams_meeting=checked(switch),
            body=required(body_field(form), "event body").value.strip("\n"),
            show_as=shown_show_as(form),
            reminder_minutes=shown_reminder(form),
            private=shown_privacy(form),
            action=action.label() if action is not None else "",
            join_url=join_link(form),
        )

    def offers_final(self) -> str:
        return ", ".join(node.label() for node in command_buttons(self.current(), FINAL_LABELS))

    def asks_to_save(self) -> bool:
        return bool(self._waiter.until(self.offers_final, SAVE_WAIT))

    def press_final(self, labels: frozenset[str]) -> None:
        button = final_button(self.current())
        if button is None or folded(button) not in labels:
            shown = "no single final button" if button is None else repr(button.label())
            expected = " or ".join(sorted(label.capitalize() for label in labels))
            raise SendRefusedError(
                f"the event form shows {shown} instead of {expected}; nothing was sent"
            )
        self.committed = True
        self._gateway.commit(button, labels)

    def closed(self) -> bool:
        return bool(self._waiter.until(self._grid, SENT_WAIT))

    def shown_labels(self) -> str:
        return visible_labels(self._gateway.page())

    def discard(self) -> None:
        for _ in range(LEAVE_ROUNDS):
            page = self._gateway.page()
            stage = stage_of(page)
            if stage is Stage.GRID:
                return
            with suppress(OfficeError):
                self._leave(page, stage)
            self._await_next(stage)
        if self._grid() is None:
            raise MenuStuckError(
                "the Teams event form could not be closed; discard it in Teams. Nothing was sent."
            )

    def discard_unless_committed(self) -> None:
        if self.opened and not self.committed:
            self.discard()

    def _grid(self) -> Node | None:
        page = self._gateway.page()
        return page if stage_of(page) is Stage.GRID else None

    def _complete_form(self) -> Node | None:
        form = form_dialog(self._gateway.page())
        return form if form is not None and is_complete(form) else None

    def _readable_form(self) -> Node | None:
        form = form_dialog(self._gateway.page())
        ready = form is not None and (is_complete(form) or answers_invitation(form))
        return form if ready else None

    def _form_of(self, event: CalendarEvent) -> Node | None:
        form = self._complete_form()
        title = title_field(form) if form is not None else None
        when = when_button(form) if form is not None else None
        if title is None or when is None:
            return None
        same = text_likeness(title.value, when.label(), event) is Likeness.SAME
        return form if same else None

    def _series_form(self) -> Node | None:
        form = self._complete_form()
        return form if form is not None and not is_occurrence(form) else None

    def _teams_is(self, wanted: bool) -> bool:
        switch = teams_switch(self.current())
        return switch is not None and checked(switch) == wanted

    def _require_text(self, name: str, text: str) -> None:
        self._waiter.require(
            lambda: written_exactly(text, self._text_of(name)),
            lambda: TextEntryError(
                f"the {name} of the event form did not take the text; nothing was sent"
            ),
            FIELD_WAIT,
        )

    def _text_of(self, name: str) -> str:
        form = self.current()
        field = title_field(form) if name == "title" else body_field(form)
        return field.value if field is not None else ""

    def _await_next(self, left: Stage) -> None:
        self._waiter.until(lambda: self._moved_on(left), LEAVE_WAIT)

    def _moved_on(self, left: Stage) -> bool:
        stage = stage_of(self._gateway.page())
        return stage in NEXT_STAGES[left] if left in NEXT_STAGES else stage is not left

    def _leave(self, page: Node, stage: Stage) -> None:
        if stage is Stage.PROMPT:
            prompt = required(discard_prompt(page), "discard question")
            self._gateway.press(required(prompt_button(prompt), "Discard button"))
        elif stage is Stage.FORM:
            form = required(form_dialog(page), "open form")
            self._gateway.press(required(close_button(form), "Close button"))
        elif stage is Stage.SCHEDULER:
            scheduler = required(scheduler_dialog(page), "scheduling assistant")
            back = next(iter(command_buttons(scheduler, frozenset({BACK}))), None)
            self._gateway.press(required(back, "Back button"))
        else:
            self._escape(page)

    def _escape(self, page: Node) -> None:
        editor = time_editor(page)
        dialog = next(iter(dialogs(page)), None)
        field = combo(editor, START_DATE) if editor is not None else None
        if field is None and dialog is not None:
            field = dialog.find(lambda node: node.role in FOCUSABLE)
        self._gateway.escape(field)
