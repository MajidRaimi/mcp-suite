from __future__ import annotations

from collections import Counter
from collections.abc import Sequence
from contextlib import suppress
from dataclasses import dataclass, replace

from office_mcp.features.calendar.compose.dates import DateShape, minutes_of, when_of
from office_mcp.features.calendar.compose.fields import WhenFields
from office_mcp.features.calendar.compose.gateway import FormGateway
from office_mcp.features.calendar.compose.models import Attendee, Span
from office_mcp.features.calendar.compose.page import (
    BUTTON,
    END_TIME,
    OPEN_SCHEDULER,
    START_DATE,
    START_TIME,
    labelled,
    page_owner,
    required,
    scheduler_dialog,
    scheduling_grid,
)
from office_mcp.features.calendar.compose.presence import (
    Presence,
    SlotReading,
    is_loading,
    presence_of,
    slot_text,
)
from office_mcp.shared.errors import TextEntryError, UiTimeoutError
from office_mcp.shared.node import Node
from office_mcp.shared.runner import Deadline
from office_mcp.shared.text import normalize
from office_mcp.shared.waiting import Waiter

SCHEDULER_WAIT = 12.0
STATUS_WAIT = 4.0
SHORT_WAIT = 0.4
STEADY_SECONDS = 1.0
SLOT_POLL = 0.05
SHOW_ATTEMPTS = 3
GRID_FOCUS_PAUSE = 0.4
SLOT_RESERVE = 12.0


@dataclass(frozen=True)
class Look:
    reading: SlotReading
    late: frozenset[str]


class SlotWatch:
    def __init__(self, waiter: Waiter) -> None:
        self._waiter = waiter
        self._text = ""
        self._started = self._since = waiter.clock()

    def is_tired(self) -> bool:
        return self._waiter.clock() - self._started >= SHORT_WAIT

    def is_steady(self, text: str) -> bool:
        now = self._waiter.clock()
        if text != self._text:
            self._text, self._since = text, now
        return bool(text) and now - self._since >= STEADY_SECONDS


class Scheduler:
    def __init__(
        self,
        gateway: FormGateway,
        waiter: Waiter,
        shape: DateShape,
        people: tuple[Attendee, ...],
    ) -> None:
        self._gateway = gateway
        self._waiter = replace(waiter, poll=min(waiter.poll, SLOT_POLL))
        self._shape = shape
        self._people = people
        self._fields = WhenFields(gateway, self._waiter, self._dialog)
        self._owner = page_owner(gateway.page())
        self._repeated = repeated_names(people)
        self._late: frozenset[str] = frozenset()

    def open(self) -> None:
        button = labelled(self._gateway.page(), BUTTON, OPEN_SCHEDULER)
        self._gateway.press(required(button, "Open scheduler button"))
        self._waiter.require(
            lambda: scheduler_dialog(self._gateway.page()),
            lambda: UiTimeoutError("the Teams scheduling assistant did not open"),
            SCHEDULER_WAIT,
        )

    def read_all(
        self, slots: Sequence[Span], deadline: Deadline
    ) -> tuple[tuple[SlotReading, ...], tuple[str, ...]]:
        looks: list[Look] = []
        warnings: list[str] = []
        for span in slots:
            if deadline.remaining() < SLOT_RESERVE:
                warnings.append(
                    f"time ran out, so slots from {span.start.isoformat()} on were not checked"
                )
                break
            looks.append(self._look(span))
        self._look_again(looks, deadline)
        if self._repeated:
            warnings.append(
                "several people share a display name, so they are reported as unknown: "
                + ", ".join(self._repeated)
            )
        return tuple(look.reading for look in looks), tuple(warnings)

    def _look_again(self, looks: list[Look], deadline: Deadline) -> None:
        self._late = frozenset()
        for index, look in enumerate(looks):
            if not look.late:
                continue
            if deadline.remaining() < SLOT_RESERVE:
                return
            looks[index] = self._look(look.reading.span)
            if looks[index].late:
                return

    def _look(self, span: Span) -> Look:
        if not self._shown(span):
            return Look(self._reading(span, ""), frozenset())
        watch = SlotWatch(self._waiter)
        found = self._waiter.until(lambda: self._settled(span, watch), STATUS_WAIT)
        text = self._text(span) if found is None else found
        self._late = self._loading(text)
        return Look(self._reading(span, text), self._late)

    def _dialog(self) -> Node:
        return required(scheduler_dialog(self._gateway.page()), "scheduling assistant")

    def _shown(self, span: Span) -> bool:
        for _ in range(SHOW_ATTEMPTS):
            with suppress(TextEntryError):
                self._show(span)
                return True
            self._waiter.sleep(GRID_FOCUS_PAUSE)
        return False

    def _show(self, span: Span) -> None:
        self._fields.set_date(START_DATE, self._shape, span.first_day)
        self._fields.set_time(START_TIME, minutes_of(span.start))
        self._fields.set_time(END_TIME, minutes_of(span.end))

    def _text(self, span: Span) -> str:
        grid = scheduling_grid(self._dialog())
        return (slot_text(grid, when_of(span), self._shape) or "") if grid is not None else ""

    def _settled(self, span: Span, watch: SlotWatch) -> str | None:
        text = self._text(span)
        steady = watch.is_steady(text)
        late = self._loading(text)
        if late:
            return text if late <= self._late and watch.is_tired() else None
        return text if steady or self._all_known(self._reading(span, text)) else None

    def _all_known(self, reading: SlotReading) -> bool:
        statuses = [
            status
            for person, (_address, status) in zip(self._people, reading.people, strict=True)
            if not self._is_repeated(person)
        ]
        return Presence.UNKNOWN not in (reading.organizer, *statuses)

    def _loading(self, text: str) -> frozenset[str]:
        if not text:
            return frozenset({""})
        names = (self._owner, *(person.name for person in self._people))
        return frozenset(name for name in names if name and is_loading(name, text))

    def _is_repeated(self, person: Attendee) -> bool:
        return person.name in self._repeated

    def _reading(self, span: Span, text: str) -> SlotReading:
        return SlotReading(
            span,
            presence_of(self._owner, text),
            tuple(
                (
                    person.address,
                    Presence.UNKNOWN
                    if self._is_repeated(person)
                    else presence_of(person.name, text),
                )
                for person in self._people
            ),
        )


def repeated_names(people: Sequence[Attendee]) -> tuple[str, ...]:
    counts = Counter(normalize(person.name) for person in people)
    return tuple(person.name for person in people if counts[normalize(person.name)] > 1)
