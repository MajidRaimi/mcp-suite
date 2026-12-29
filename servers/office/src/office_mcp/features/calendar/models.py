from __future__ import annotations

import hashlib
from dataclasses import dataclass, field, replace
from datetime import date, datetime, timedelta
from enum import StrEnum
from typing import Any

from office_mcp.shared.drafts import Review
from office_mcp.shared.focus import FocusOutcome

WEEK_DAYS = 7
MAX_NOTES = 20_000
MAX_LISTED_ATTENDEES = 150
ONLINE_MEETING_MARKERS = ("microsoft teams meeting", "teams meeting")
REFERENCE_DIGEST_LENGTH = 12
INSTANT = timedelta(microseconds=1)


class MyResponse(StrEnum):
    ACCEPTED = "accepted"
    TENTATIVE = "tentative"
    DECLINED = "declined"
    NOT_RESPONDED = "not_responded"
    ORGANIZER = "organizer"
    UNKNOWN = "unknown"


class RsvpResponse(StrEnum):
    ACCEPT = "accept"
    TENTATIVE = "tentative"
    DECLINE = "decline"

    @property
    def state(self) -> MyResponse:
        return RESPONSE_STATES[self]


RESPONSE_STATES: dict[RsvpResponse, MyResponse] = {
    RsvpResponse.ACCEPT: MyResponse.ACCEPTED,
    RsvpResponse.TENTATIVE: MyResponse.TENTATIVE,
    RsvpResponse.DECLINE: MyResponse.DECLINED,
}


@dataclass(frozen=True)
class DateRange:
    first: date
    last: date

    def contains(self, day: date) -> bool:
        return self.first <= day <= self.last

    def overlaps(self, first: date, last: date) -> bool:
        return first <= self.last and last >= self.first

    def shifted(self, days: int) -> DateRange:
        step = timedelta(days=days)
        return DateRange(self.first + step, self.last + step)

    def describe(self) -> str:
        return f"{self.first.isoformat()} to {self.last.isoformat()}"


@dataclass(frozen=True)
class EventTitle:
    subject: str
    day: date
    start_minutes: int | None
    end_day: date
    end_minutes: int | None
    location: str
    organizer: str
    show_as: str
    recurring: bool
    canceled: bool

    @property
    def all_day(self) -> bool:
        return self.start_minutes is None


@dataclass(frozen=True)
class EventReference:
    subject: str
    start: str
    end: str
    organizer: str
    canceled: bool = False

    @property
    def id(self) -> str:
        parts = (self.subject, self.start, self.end, self.organizer, str(self.canceled))
        digest = hashlib.sha1("\n".join(parts).encode(), usedforsecurity=False).hexdigest()
        return f"{self.start[:10].replace('-', '')}-{digest[:REFERENCE_DIGEST_LENGTH]}"

    def matches(self, event: CalendarEvent) -> bool:
        return event.reference == self


@dataclass(frozen=True)
class CalendarEvent:
    id: str
    subject: str
    start: datetime
    end: datetime
    all_day: bool
    location: str
    organizer: str
    show_as: str
    recurring: bool
    canceled: bool

    @property
    def day(self) -> date:
        return self.start.date()

    @property
    def last_day(self) -> date:
        return max(self.start, self.end - INSTANT).date()

    @property
    def reference(self) -> EventReference:
        return EventReference(
            subject=self.subject,
            start=self.start_text(),
            end=self.end_text(),
            organizer=self.organizer,
            canceled=self.canceled,
        )

    def id_as_organized_by(self, organizer: str) -> str:
        return replace(self.reference, organizer=organizer).id

    @property
    def early_id(self) -> str:
        return self.id_as_organized_by("")

    @property
    def online_meeting(self) -> bool:
        folded = self.location.casefold()
        return any(marker in folded for marker in ONLINE_MEETING_MARKERS)

    def start_text(self) -> str:
        return self.start.date().isoformat() if self.all_day else self.start.isoformat()

    def end_text(self) -> str:
        return self.end.date().isoformat() if self.all_day else self.end.isoformat()

    def to_record(self) -> dict[str, Any]:
        return {
            "id": self.id,
            "subject": self.subject,
            "start": self.start_text(),
            "end": self.end_text(),
            "all_day": self.all_day,
            "location": self.location,
            "online_meeting": self.online_meeting,
            "organizer": self.organizer,
            "show_as": self.show_as,
            "recurring": self.recurring,
            "canceled": self.canceled,
        }


def sort_key(event: CalendarEvent) -> tuple[str, bool, str, str]:
    return (event.day.isoformat(), not event.all_day, event.start.isoformat(), event.subject)


@dataclass(frozen=True)
class Responses:
    accepted: int | None = None
    tentative: int | None = None
    declined: int | None = None
    not_responded: int | None = None
    invited: int | None = None

    def to_record(self) -> dict[str, int | None]:
        return {
            "invited": self.invited,
            "accepted": self.accepted,
            "tentative": self.tentative,
            "declined": self.declined,
            "not_responded": self.not_responded,
        }


@dataclass(frozen=True)
class Peek:
    subject: str
    time_text: str
    recurrence: str | None
    location: str
    organizer: str
    invited_text: str
    my_response: MyResponse
    responses: Responses
    notes: str
    has_join_button: bool


@dataclass(frozen=True)
class Attendee:
    name: str
    response: MyResponse
    required: bool | None

    def to_record(self) -> dict[str, Any]:
        return {"name": self.name, "response": self.response.value, "required": self.required}


@dataclass(frozen=True)
class AttendeeList:
    people: tuple[Attendee, ...] = ()
    responses: Responses = field(default_factory=Responses)
    partial: bool = False

    @property
    def total(self) -> int:
        return max(self.responses.invited or 0, len(self.people))

    @property
    def complete(self) -> bool:
        return (
            not self.partial
            and len(self.people) == self.total
            and all(person.response is not MyResponse.UNKNOWN for person in self.people)
        )


@dataclass(frozen=True)
class EventPage:
    subject: str = ""
    time_text: str = ""
    location: str = ""
    organizer: str = ""
    my_response: MyResponse = MyResponse.UNKNOWN
    online_meeting: bool = False
    notes: str = ""
    attendees: AttendeeList = field(default_factory=AttendeeList)
    join_url: str = ""
    recurrence: str = ""


@dataclass(frozen=True)
class EventDetails:
    event: CalendarEvent
    peek: Peek
    page: EventPage | None = None
    is_organizer: bool = False
    warnings: tuple[str, ...] = ()

    @property
    def my_response(self) -> MyResponse:
        if self.is_organizer:
            return MyResponse.ORGANIZER
        shown = self.page.my_response if self.page is not None else MyResponse.UNKNOWN
        return self.peek.my_response if shown is MyResponse.UNKNOWN else shown

    def to_record(self, notes_offset: int = 0, attendees_offset: int = 0) -> dict[str, Any]:
        page = self.page or EventPage()
        notes = page.notes or self.peek.notes
        notes_end = notes_offset + MAX_NOTES
        people = page.attendees.people
        people_end = attendees_offset + MAX_LISTED_ATTENDEES
        counted = page.attendees.responses
        responses = counted if counted.invited is not None else self.peek.responses
        return {
            "id": self.event.id,
            "reference": reference_record(self.event.reference),
            "subject": self.event.subject or page.subject or self.peek.subject,
            "start": self.event.start_text(),
            "end": self.event.end_text(),
            "all_day": self.event.all_day,
            "time_text": page.time_text or self.peek.time_text,
            "recurring": self.event.recurring,
            "recurrence": page.recurrence or self.peek.recurrence,
            "location": page.location or self.peek.location or self.event.location,
            "organizer": page.organizer or self.peek.organizer or self.event.organizer,
            "is_organizer": self.is_organizer,
            "show_as": self.event.show_as,
            "canceled": self.event.canceled,
            "invited_text": self.peek.invited_text,
            "my_response": self.my_response.value,
            "responses": responses.to_record(),
            "attendees": [person.to_record() for person in people[attendees_offset:people_end]],
            "attendees_truncated": people_end < len(people),
            "attendees_next_offset": people_end if people_end < len(people) else None,
            "attendees_total": page.attendees.total or responses.invited or 0,
            "attendees_complete": self.page is not None and page.attendees.complete,
            "notes": notes[notes_offset:notes_end],
            "notes_truncated": notes_end < len(notes),
            "notes_next_offset": notes_end if notes_end < len(notes) else None,
            "online_meeting": page.online_meeting or self.event.online_meeting,
            "join_url": page.join_url or None,
            "has_join_button": self.peek.has_join_button,
            "warnings": list(self.warnings),
        }


def reference_record(reference: EventReference) -> dict[str, Any]:
    return {
        "subject": reference.subject,
        "start": reference.start,
        "end": reference.end,
        "organizer": reference.organizer,
        "canceled": reference.canceled,
    }


@dataclass(frozen=True)
class EventQuery:
    first: date
    days: int
    include_canceled: bool
    limit: int

    @property
    def last(self) -> date:
        return self.first + timedelta(days=self.days - 1)

    def covers(self, event: CalendarEvent) -> bool:
        return (
            event.day <= self.last
            and event.last_day >= self.first
            and (self.include_canceled or not event.canceled)
        )


@dataclass(frozen=True)
class EventListing:
    query: EventQuery
    events: tuple[CalendarEvent, ...]
    warnings: tuple[str, ...] = ()
    age_seconds: int = 0


@dataclass(frozen=True)
class RsvpRequest:
    event_id: str
    response: RsvpResponse
    notify: bool
    comment: str
    dry_run: bool


@dataclass(frozen=True)
class RsvpOutcome:
    changed: bool
    verified: bool
    detail: str


@dataclass(frozen=True)
class RsvpResult:
    request: RsvpRequest
    outcome: RsvpOutcome
    review: Review | None
    focus: FocusOutcome

    @property
    def ok(self) -> bool:
        return self.outcome.verified or self.request.dry_run

    def to_record(self) -> dict[str, Any]:
        return {
            "ok": self.ok,
            "event": self.request.event_id,
            "response": self.request.response.value,
            "notified": self.request.notify and self.outcome.changed,
            "verified": self.outcome.verified,
            "detail": self.outcome.detail,
            "persona": persona_record(self.review),
            "focus_restored": self.focus.value,
        }


def persona_record(review: Review | None) -> dict[str, Any] | None:
    if review is None:
        return None
    return {
        "version": review.persona_version,
        "fixes": [fix.to_record() for fix in review.fixes],
        "warnings": list(review.warnings),
    }
