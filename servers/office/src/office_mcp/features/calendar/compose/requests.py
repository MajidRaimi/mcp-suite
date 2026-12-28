from __future__ import annotations

from collections import Counter
from collections.abc import Sequence
from datetime import date, datetime, time, timedelta, tzinfo

from office_mcp.features.calendar.compose.models import (
    Cancellation,
    EventChanges,
    EventPlan,
    EventScope,
    ShowAs,
    Span,
)
from office_mcp.features.calendar.compose.repeat import repeat_rule
from office_mcp.features.calendar.locations import require_event_id
from office_mcp.shared.errors import TargetError
from office_mcp.shared.recipients import is_email, normalize_email

MAX_SUBJECT = 255
MAX_LOCATION = 255
MAX_BODY = 20000
MAX_MESSAGE = 2000
MAX_ATTENDEES = 50
MAX_EVENT_DAYS = 31
NO_REMINDER = -1
REMINDERS: dict[int, str] = {
    NO_REMINDER: "Don't remind me",
    0: "At time of event",
    5: "5 minutes before",
    15: "15 minutes before",
    30: "30 minutes before",
    60: "1 hour before",
    120: "2 hours before",
    720: "12 hours before",
    1440: "1 day before",
    10080: "1 week before",
}
LINE_BREAKS = ("\n", "\r")


def parse_moment(name: str, text: str, zone: tzinfo) -> datetime:
    raw = text.strip()
    try:
        moment = datetime.fromisoformat(raw)
    except ValueError as error:
        raise TargetError(
            f"{name} must be an ISO date and time such as 2026-11-15T14:30"
        ) from error
    if is_date_only(raw):
        raise TargetError(f"{name} needs a time such as 2026-11-15T14:30 (or set all_day=true)")
    local = moment.replace(tzinfo=zone) if moment.tzinfo is None else moment.astimezone(zone)
    if local.second or local.microsecond:
        raise TargetError(f"{name} must be on a whole minute")
    return local


def parse_day(name: str, text: str, zone: tzinfo) -> datetime:
    try:
        day = date.fromisoformat(text.strip())
    except ValueError as error:
        raise TargetError(f"{name} must be an ISO date such as 2026-11-15 when all_day") from error
    return datetime.combine(day, time(), tzinfo=zone)


def is_date_only(text: str) -> bool:
    try:
        date.fromisoformat(text.strip())
    except ValueError:
        return False
    return True


def event_span(start: str, end: str, all_day: bool, zone: tzinfo) -> Span:
    if all_day:
        span = Span(parse_day("start", start, zone), parse_day("end", end, zone), True)
        if span.last_day < span.first_day:
            raise TargetError("end must not be before start")
    else:
        span = Span(parse_moment("start", start, zone), parse_moment("end", end, zone))
        if span.end <= span.start:
            raise TargetError("end must be after start")
    if span.end - span.start > timedelta(days=MAX_EVENT_DAYS):
        raise TargetError(f"an event may last at most {MAX_EVENT_DAYS} days")
    return span


def changed_span(current: Span, start: str | None, end: str | None, zone: tzinfo) -> Span:
    if start is None and end is None:
        return current
    given = [text for text in (start, end) if text is not None]
    if all(is_date_only(text) for text in given):
        return all_day_span(current, start, end, zone)
    if start is None:
        if current.all_day:
            raise TargetError("give start and end to turn an all-day event into a timed one")
        return event_span(current.start.isoformat(), end or "", False, zone)
    first = parse_moment("start", start, zone)
    if end is None:
        if current.all_day:
            raise TargetError("give start and end to turn an all-day event into a timed one")
        return current.shifted_to(first)
    return event_span(start, end, False, zone)


def all_day_span(current: Span, start: str | None, end: str | None, zone: tzinfo) -> Span:
    if start is not None and end is not None:
        return event_span(start, end, True, zone)
    if not current.all_day:
        raise TargetError("give start and end as dates to turn a timed event into an all-day one")
    if start is not None:
        return current.shifted_to(parse_day("start", start, zone))
    return event_span(current.start_text(), end or "", True, zone)


def clean_line(name: str, text: str, limit: int) -> str:
    if any(mark in text for mark in LINE_BREAKS):
        raise TargetError(f"{name} must be a single line")
    line = " ".join(text.split())
    if len(line) > limit:
        raise TargetError(f"{name} is longer than {limit} characters")
    return line


def clean_subject(text: str) -> str:
    subject = clean_line("subject", text, MAX_SUBJECT)
    if not subject:
        raise TargetError("subject must not be empty")
    return subject


def clean_body(text: str, limit: int = MAX_BODY) -> str:
    if len(text) > limit:
        raise TargetError(f"the text is longer than {limit} characters")
    return text.replace("\r\n", "\n").replace("\r", "\n").strip("\n") if text.strip() else ""


def addresses(name: str, given: Sequence[str] | None) -> tuple[str, ...]:
    cleaned = tuple(item.strip() for item in given or ())
    for address in cleaned:
        if not is_email(address):
            raise TargetError(
                f"{name}: {address!r} is not an email address; find the exact address with "
                "people_search or outlook_people"
            )
    return cleaned


def require_distinct(*groups: tuple[str, ...]) -> None:
    counts = Counter(normalize_email(address) for group in groups for address in group)
    repeated = sorted(address for address, count in counts.items() if count > 1)
    if repeated:
        raise TargetError(f"each address may appear once: {', '.join(repeated)}")
    if len(counts) > MAX_ATTENDEES:
        raise TargetError(f"an event takes at most {MAX_ATTENDEES} attendees here")


def show_as_choice(text: str | None) -> ShowAs | None:
    if text is None:
        return None
    try:
        return ShowAs(text)
    except ValueError as error:
        choices = ", ".join(item.value for item in ShowAs)
        raise TargetError(f"show_as must be one of {choices}") from error


def scope_choice(text: str | None) -> EventScope | None:
    if text is None:
        return None
    try:
        return EventScope(text)
    except ValueError as error:
        raise TargetError("scope must be occurrence or series") from error


def reminder_choice(minutes: int | None) -> int | None:
    if minutes is not None and minutes not in REMINDERS:
        choices = ", ".join(str(item) for item in REMINDERS)
        raise TargetError(f"reminder_minutes must be one of {choices} ({NO_REMINDER} means none)")
    return minutes


def event_plan(
    zone: tzinfo,
    subject: str,
    start: str,
    end: str,
    attendees: Sequence[str] | None = None,
    optional_attendees: Sequence[str] | None = None,
    location: str = "",
    teams_meeting: bool | None = None,
    body: str = "",
    all_day: bool = False,
    show_as: str | None = None,
    reminder_minutes: int | None = None,
    private: bool = False,
    repeat: str | None = None,
    repeat_until: str | None = None,
    dry_run: bool = False,
) -> EventPlan:
    required = addresses("attendees", attendees)
    optional = addresses("optional_attendees", optional_attendees)
    require_distinct(required, optional)
    invites = bool(required or optional)
    span = event_span(start, end, all_day, zone)
    return EventPlan(
        subject=clean_subject(subject),
        span=span,
        required=required,
        optional=optional,
        location=clean_line("location", location, MAX_LOCATION),
        teams_meeting=invites if teams_meeting is None else teams_meeting,
        body=clean_body(body),
        show_as=show_as_choice(show_as),
        reminder_minutes=reminder_choice(reminder_minutes),
        private=private,
        rule=repeat_rule(repeat, repeat_until, span),
        dry_run=dry_run,
    )


def event_changes(
    event: str,
    scope: str | None = None,
    subject: str | None = None,
    start: str | None = None,
    end: str | None = None,
    location: str | None = None,
    body: str | None = None,
    teams_meeting: bool | None = None,
    add_attendees: Sequence[str] | None = None,
    add_optional_attendees: Sequence[str] | None = None,
    remove_attendees: Sequence[str] | None = None,
    show_as: str | None = None,
    reminder_minutes: int | None = None,
    private: bool | None = None,
    dry_run: bool = False,
) -> EventChanges:
    added = addresses("add_attendees", add_attendees)
    added_optional = addresses("add_optional_attendees", add_optional_attendees)
    removed = addresses("remove_attendees", remove_attendees)
    require_distinct(added, added_optional, removed)
    changes = EventChanges(
        event_id=require_event_id(event),
        scope=scope_choice(scope),
        subject=None if subject is None else clean_subject(subject),
        start=start,
        end=end,
        location=None if location is None else clean_line("location", location, MAX_LOCATION),
        body=None if body is None else clean_body(body),
        teams_meeting=teams_meeting,
        add_required=added,
        add_optional=added_optional,
        remove=removed,
        show_as=show_as_choice(show_as),
        reminder_minutes=reminder_choice(reminder_minutes),
        private=private,
        dry_run=dry_run,
    )
    require_changes(changes)
    return changes


def require_changes(changes: EventChanges) -> None:
    single = (
        changes.subject,
        changes.start,
        changes.end,
        changes.location,
        changes.body,
        changes.teams_meeting,
        changes.show_as,
        changes.reminder_minutes,
        changes.private,
    )
    people = (*changes.add_required, *changes.add_optional, *changes.remove)
    if all(value is None for value in single) and not people:
        raise TargetError("give at least one field to change")
    moves = changes.start is not None or changes.end is not None
    if moves and changes.scope is EventScope.SERIES:
        raise TargetError(
            "changing the time of a whole series is not supported here; change one occurrence, "
            "or move the series in Teams"
        )


def cancellation(
    event: str, message: str = "", scope: str | None = None, dry_run: bool = False
) -> Cancellation:
    return Cancellation(
        event_id=require_event_id(event),
        message=clean_body(message, MAX_MESSAGE),
        scope=scope_choice(scope),
        dry_run=dry_run,
    )
