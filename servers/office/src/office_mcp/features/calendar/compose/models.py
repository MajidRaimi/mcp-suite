from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime, timedelta
from enum import StrEnum
from typing import Any

from office_mcp.features.calendar.models import persona_record
from office_mcp.shared.drafts import Review
from office_mcp.shared.focus import FocusOutcome


class ShowAs(StrEnum):
    FREE = "free"
    WORKING_ELSEWHERE = "working_elsewhere"
    TENTATIVE = "tentative"
    BUSY = "busy"
    OUT_OF_OFFICE = "out_of_office"


class EventScope(StrEnum):
    OCCURRENCE = "occurrence"
    SERIES = "series"


class WriteStatus(StrEnum):
    DRY_RUN = "dry_run"
    UNCHANGED = "unchanged"
    CREATED = "created"
    UPDATED = "updated"
    CANCELED = "canceled"
    DELETED = "deleted"
    UNCONFIRMED = "unconfirmed"


class Repeat(StrEnum):
    DAILY = "daily"
    WEEKDAYS = "weekdays"
    WEEKLY = "weekly"
    MONTHLY = "monthly"


@dataclass(frozen=True)
class RepeatRule:
    repeat: Repeat
    until: date

    def to_record(self) -> dict[str, str]:
        return {"repeat": self.repeat.value, "repeat_until": self.until.isoformat()}


@dataclass(frozen=True)
class Span:
    start: datetime
    end: datetime
    all_day: bool = False

    @property
    def first_day(self) -> date:
        return self.start.date()

    @property
    def last_day(self) -> date:
        return self.end.date()

    @property
    def one_day(self) -> bool:
        return self.first_day == self.last_day

    def shifted_to(self, start: datetime) -> Span:
        return Span(start, start + (self.end - self.start), self.all_day)

    def start_text(self) -> str:
        return self.first_day.isoformat() if self.all_day else self.start.isoformat()

    def end_text(self) -> str:
        return self.last_day.isoformat() if self.all_day else self.end.isoformat()

    def describe(self) -> str:
        return f"{self.start_text()} to {self.end_text()}"


@dataclass(frozen=True)
class Attendee:
    name: str
    address: str

    def to_record(self) -> dict[str, str]:
        return {"name": self.name, "address": self.address}


@dataclass(frozen=True)
class EventPlan:
    subject: str
    span: Span
    required: tuple[str, ...] = ()
    optional: tuple[str, ...] = ()
    location: str = ""
    teams_meeting: bool = False
    body: str = ""
    show_as: ShowAs | None = None
    reminder_minutes: int | None = None
    private: bool = False
    rule: RepeatRule | None = None
    dry_run: bool = False

    @property
    def attendees(self) -> tuple[str, ...]:
        return (*self.required, *self.optional)


@dataclass(frozen=True)
class EventChanges:
    event_id: str
    scope: EventScope | None = None
    subject: str | None = None
    start: str | None = None
    end: str | None = None
    location: str | None = None
    body: str | None = None
    teams_meeting: bool | None = None
    add_required: tuple[str, ...] = ()
    add_optional: tuple[str, ...] = ()
    remove: tuple[str, ...] = ()
    show_as: ShowAs | None = None
    reminder_minutes: int | None = None
    private: bool | None = None
    dry_run: bool = False


@dataclass(frozen=True)
class Cancellation:
    event_id: str
    message: str = ""
    scope: EventScope | None = None
    dry_run: bool = False


@dataclass(frozen=True)
class FormReading:
    title: str
    span: Span
    zone_offset: timedelta | None
    required: tuple[Attendee, ...]
    optional: tuple[Attendee, ...]
    location: str
    teams_meeting: bool
    body: str
    show_as: ShowAs | None
    reminder_minutes: int | None
    private: bool | None
    action: str
    join_url: str = ""

    @property
    def attendees(self) -> tuple[Attendee, ...]:
        return (*self.required, *self.optional)

    @property
    def addresses(self) -> tuple[str, ...]:
        return tuple(person.address for person in self.attendees)

    def to_record(self) -> dict[str, Any]:
        return {
            "subject": self.title,
            "start": self.span.start_text(),
            "end": self.span.end_text(),
            "all_day": self.span.all_day,
            "required": [person.to_record() for person in self.required],
            "optional": [person.to_record() for person in self.optional],
            "location": self.location,
            "teams_meeting": self.teams_meeting,
            "body": self.body,
            "show_as": None if self.show_as is None else self.show_as.value,
            "reminder_minutes": self.reminder_minutes,
            "private": self.private,
            "final_button": self.action,
        }


@dataclass(frozen=True)
class WriteResult:
    status: WriteStatus
    detail: str
    form: FormReading | None = None
    event_id: str | None = None
    review: Review | None = None
    focus: FocusOutcome = FocusOutcome.NOT_NEEDED
    notified: tuple[str, ...] = ()
    warnings: tuple[str, ...] = ()
    join_url: str = ""
    rule: RepeatRule | None = None

    @property
    def ok(self) -> bool:
        return self.status is not WriteStatus.UNCONFIRMED

    def to_record(self) -> dict[str, Any]:
        return {
            "ok": self.ok,
            "status": self.status.value,
            "detail": self.detail,
            "event": self.event_id,
            "join_url": self.join_url or None,
            "notified": list(self.notified),
            "form": None if self.form is None else self.form.to_record(),
            "persona": persona_record(self.review),
            "warnings": list(self.warnings),
            "focus_restored": self.focus.value,
            **({} if self.rule is None else self.rule.to_record()),
        }
