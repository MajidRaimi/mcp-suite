from __future__ import annotations

from dataclasses import dataclass
from datetime import timedelta, tzinfo

from office_mcp.features.calendar.compose.dates import (
    DateShape,
    When,
    date_shapes,
    minutes_of,
    parse_clock,
    parse_when,
    standard_offset,
    when_of,
    zone_offset,
)
from office_mcp.features.calendar.compose.fields import WhenFields
from office_mcp.features.calendar.compose.gateway import FormGateway
from office_mcp.features.calendar.compose.models import Span
from office_mcp.features.calendar.compose.page import (
    ALL_DAY,
    BUTTON,
    CHECKBOX,
    END_DATE,
    END_TIME,
    END_ZONE,
    START_DATE,
    START_TIME,
    START_ZONE,
    TIME_ZONE,
    checked,
    combo,
    form_dialog,
    is_complete,
    labelled,
    pane_day,
    required,
    time_editor,
    when_button,
)
from office_mcp.features.calendar.parse import at_minutes
from office_mcp.shared.errors import ActionNotVerifiedError, UiTimeoutError
from office_mcp.shared.events import Key, Shortcut
from office_mcp.shared.node import Node
from office_mcp.shared.waiting import Waiter

ESCAPE = Shortcut(Key.ESCAPE)
EDITOR_WAIT = 6.0
CLOSE_ATTEMPTS = 3
CLOSE_WAIT = 4.0
LABEL_WAIT = 2.0
ALL_DAY_BOX = frozenset({ALL_DAY})


@dataclass(frozen=True)
class ClockReading:
    span: Span
    offset: timedelta | None


class ClockEditor:
    def __init__(self, gateway: FormGateway, waiter: Waiter, zone: tzinfo) -> None:
        self._gateway = gateway
        self._waiter = waiter
        self._zone = zone
        self._fields = WhenFields(gateway, waiter, self._editor)

    def write(self, span: Span) -> DateShape:
        for shape in self._shapes():
            self._fill(shape, span)
            if self._took(shape, span):
                return shape
        raise ActionNotVerifiedError(
            f"the event form shows {self._label()!r} instead of {span.describe()}; nothing was sent"
        )

    def sure_shape(self) -> DateShape | None:
        form = self._form()
        day = pane_day(form)
        label = required(when_button(form), "date and time button").label()
        found = date_shapes(label, day)
        if day is None or len(found) != 1 or parse_when(label, found[0]) is None:
            return None
        return found[0]

    def read(self) -> ClockReading:
        when = self._shown_when()
        self._require_same(self.open(), when)
        offset = None if when.all_day else self._read_zone(when)
        self.close()
        return ClockReading(self._span(when), offset)

    def _form(self) -> Node:
        return required(form_dialog(self._gateway.page()), "open form")

    def _editor(self) -> Node:
        return required(time_editor(self._gateway.page()), "open date and time editor")

    def _label(self) -> str:
        return required(when_button(self._form()), "date and time button").label()

    def _shapes(self) -> tuple[DateShape, ...]:
        form = self._form()
        label = required(when_button(form), "date and time button").label()
        found = date_shapes(label, pane_day(form))
        if not found:
            raise ActionNotVerifiedError(
                f"could not tell how the event form writes dates ({label!r}); nothing was sent"
            )
        return found

    def _shown_when(self) -> When:
        label = self._label()
        for shape in self._shapes():
            when = parse_when(label, shape)
            if when is not None:
                return when
        raise ActionNotVerifiedError(
            f"could not read the date and time {label!r}; nothing was sent"
        )

    def _span(self, when: When) -> Span:
        start = at_minutes(when.first, when.start_minutes or 0, self._zone)
        end = at_minutes(when.last, when.end_minutes or 0, self._zone)
        return Span(start, end, when.all_day)

    def _took(self, shape: DateShape, span: Span) -> bool:
        return bool(self._waiter.until(lambda: self._shows(shape, span), LABEL_WAIT))

    def _shows(self, shape: DateShape, span: Span) -> bool:
        wanted = when_of(span)
        form = self._form()
        button = when_button(form)
        if button is None or parse_when(button.label(), shape) != wanted:
            return False
        day = pane_day(form)
        return day is None or day == wanted.first

    def open(self) -> Node:
        self._gateway.press(required(when_button(self._form()), "date and time button"))
        return self._waiter.require(
            lambda: time_editor(self._gateway.page()),
            lambda: UiTimeoutError("the date and time editor did not open; nothing was sent"),
            EDITOR_WAIT,
        )

    def close(self) -> None:
        for _ in range(CLOSE_ATTEMPTS):
            editor = time_editor(self._gateway.page())
            if editor is not None:
                self._gateway.press_in(
                    required(combo(editor, START_DATE), "start date box"), ESCAPE
                )
            if self._waiter.until(self._closed, CLOSE_WAIT):
                return
        raise UiTimeoutError("the date and time editor did not close; nothing was sent")

    def _closed(self) -> bool:
        page = self._gateway.page()
        form = form_dialog(page)
        return time_editor(page) is None and form is not None and is_complete(form)

    def _fill(self, shape: DateShape, span: Span) -> None:
        self.open()
        self._set_all_day(span.all_day)
        self._fields.set_date(START_DATE, shape, span.first_day)
        if span.all_day:
            self._fields.set_date(END_DATE, shape, span.last_day)
        else:
            self._fill_clock(shape, span)
        self.close()

    def _fill_clock(self, shape: DateShape, span: Span) -> None:
        self._fields.set_time(START_TIME, minutes_of(span.start))
        expanded = not span.one_day and not self._fields.has(END_DATE)
        if expanded:
            self._toggle_zones(expanded=True)
        if self._fields.has(END_DATE):
            self._fields.set_date(END_DATE, shape, span.last_day)
        if expanded:
            self._toggle_zones(expanded=False)
        self._fields.set_time(END_TIME, minutes_of(span.end))

    def _set_all_day(self, wanted: bool) -> None:
        box = labelled(self._editor(), CHECKBOX, ALL_DAY_BOX)
        if box is None and not wanted:
            return
        found = required(box, "All day box")
        if checked(found) == wanted:
            return
        self._gateway.press(found)
        self._waiter.require(
            lambda: self._all_day_is(wanted),
            lambda: ActionNotVerifiedError("the All day box did not change; nothing was sent"),
        )

    def _all_day_is(self, wanted: bool) -> bool:
        editor = self._editor()
        box = labelled(editor, CHECKBOX, ALL_DAY_BOX)
        timed = combo(editor, START_TIME) is not None
        return box is not None and checked(box) == wanted and timed != wanted

    def _require_same(self, editor: Node, when: When) -> None:
        box = labelled(editor, CHECKBOX, ALL_DAY_BOX)
        if box is not None and checked(box) != when.all_day:
            raise ActionNotVerifiedError(
                "the All day box does not match the event form; nothing was sent"
            )
        for label, minutes in ((START_TIME, when.start_minutes), (END_TIME, when.end_minutes)):
            field = combo(editor, label)
            if minutes is not None and (field is None or parse_clock(field.value) != minutes):
                raise ActionNotVerifiedError(
                    f"the {label} box does not match the event form; nothing was sent"
                )

    def _read_zone(self, when: When) -> timedelta:
        collapsed = not self._fields.has(START_ZONE)
        if collapsed:
            self._toggle_zones(expanded=True)
        editor = self._editor()
        found = {
            zone_offset(field.value)
            for field in (combo(editor, START_ZONE), combo(editor, END_ZONE))
            if field is not None
        }
        if collapsed:
            self._toggle_zones(expanded=False)
        expected = standard_offset(self._span(when).start)
        if expected is None or found != {expected}:
            raise ActionNotVerifiedError(
                "the event form uses another time zone than the one configured for office-mcp; "
                "nothing was sent"
            )
        return expected

    def _toggle_zones(self, expanded: bool) -> None:
        button = labelled(self._editor(), BUTTON, frozenset({TIME_ZONE}))
        self._gateway.press(required(button, "Time zone button"))
        self._waiter.require(
            lambda: self._fields.has(START_ZONE) == expanded,
            lambda: UiTimeoutError("the time zone boxes did not change; nothing was sent"),
        )
