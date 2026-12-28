from __future__ import annotations

from dataclasses import replace

from office_mcp.features.calendar.compose.models import (
    Attendee,
    EventChanges,
    EventPlan,
    FormReading,
    ShowAs,
    Span,
)
from office_mcp.features.calendar.compose.people import difference
from office_mcp.features.calendar.compose.requests import changed_span
from office_mcp.shared.drafts import canonical_text, written_exactly
from office_mcp.shared.errors import ActionNotVerifiedError, SendRefusedError, TargetError
from office_mcp.shared.recipients import normalize_email
from office_mcp.shared.text import normalize

PLACE_SEPARATOR = "; "


def plan_mismatches(plan: EventPlan, shown: FormReading) -> list[str]:
    problems = [
        *text_problem("subject", plan.subject, shown.title),
        *span_problem(plan.span, shown.span),
        *people_problem("attendees", plan.required, shown.required),
        *people_problem("optional attendees", plan.optional, shown.optional),
        *text_problem("location", plan.location, shown.location),
        *value_problem("Teams meeting", plan.teams_meeting, shown.teams_meeting),
        *text_problem("body", plan.body, shown.body),
        *value_problem("private", plan.private, shown.private),
    ]
    if plan.show_as is not None:
        problems.extend(value_problem("show as", plan.show_as, shown.show_as))
    if plan.reminder_minutes is not None:
        problems.extend(value_problem("reminder", plan.reminder_minutes, shown.reminder_minutes))
    return problems


def reading_mismatches(wanted: FormReading, shown: FormReading) -> list[str]:
    return [
        *text_problem("subject", wanted.title, shown.title),
        *span_problem(wanted.span, shown.span),
        *people_problem("attendees", addresses_of(wanted.required), shown.required),
        *people_problem("optional attendees", addresses_of(wanted.optional), shown.optional),
        *text_problem("location", wanted.location, shown.location),
        *value_problem("Teams meeting", wanted.teams_meeting, shown.teams_meeting),
        *text_problem("body", wanted.body, shown.body),
        *value_problem("private", wanted.private, shown.private),
        *value_problem("show as", wanted.show_as, shown.show_as),
        *value_problem("reminder", wanted.reminder_minutes, shown.reminder_minutes),
    ]


def updated_mismatches(sent: FormReading, saved: FormReading) -> list[str]:
    link_added = sent.teams_meeting and bool(saved.join_url) and not sent.join_url
    keeps_text = canonical_text(saved.body).startswith(canonical_text(sent.body))
    compared = replace(saved, body=sent.body) if link_added and keeps_text else saved
    return reading_mismatches(sent, compared)


def created_mismatches(sent: FormReading, saved: FormReading, owner: str) -> list[str]:
    required, optional = (
        addresses_of(without_owner(people, owner)) for people in (sent.required, sent.optional)
    )
    return [
        *text_problem("subject", sent.title, saved.title),
        *span_problem(sent.span, saved.span),
        *people_problem("attendees", required, without_owner(saved.required, owner)),
        *people_problem("optional attendees", optional, without_owner(saved.optional, owner)),
        *location_problem(sent.location, saved.location),
        *value_problem("Teams meeting", sent.teams_meeting, saved.teams_meeting),
    ]


def without_owner(people: tuple[Attendee, ...], owner: str) -> tuple[Attendee, ...]:
    return tuple(person for person in people if normalize(person.name) != normalize(owner))


def location_problem(wanted: str, shown: str) -> list[str]:
    missing = place_parts(wanted) - place_parts(shown)
    return text_problem("location", wanted, shown) if missing else []


def place_parts(location: str) -> set[str]:
    return {normalize(part) for part in location.split(PLACE_SEPARATOR) if part.strip()}


def require_same(problems: list[str]) -> None:
    if problems:
        raise ActionNotVerifiedError(
            "the event form does not show what was asked, so nothing was sent: "
            + "; ".join(problems)
        )


def text_problem(name: str, wanted: str, shown: str) -> list[str]:
    if written_exactly(wanted, shown):
        return []
    return [f"{name} is {shown[:80]!r}, not {wanted[:80]!r}"]


def value_problem(
    name: str, wanted: bool | int | ShowAs | None, shown: bool | int | ShowAs | None
) -> list[str]:
    return [] if wanted == shown else [f"{name} is {shown}, not {wanted}"]


def span_problem(wanted: Span, shown: Span) -> list[str]:
    same = (
        wanted.all_day == shown.all_day
        and wanted.start_text() == shown.start_text()
        and wanted.end_text() == shown.end_text()
    )
    return [] if same else [f"time is {shown.describe()}, not {wanted.describe()}"]


def people_problem(name: str, wanted: tuple[str, ...], shown: tuple[Attendee, ...]) -> list[str]:
    found = difference(addresses_of(shown), wanted)
    return [f"{name}: {found}"] if found else []


def addresses_of(people: tuple[Attendee, ...]) -> tuple[str, ...]:
    return tuple(person.address for person in people)


def expected_after(before: FormReading, changes: EventChanges) -> FormReading:
    zone = before.span.start.tzinfo
    if zone is None:
        raise ActionNotVerifiedError("the event form shows no usable time; nothing was sent")
    removed = {normalize_email(address) for address in changes.remove}
    invited = {normalize_email(address) for address in before.addresses}
    added = (*changes.add_required, *changes.add_optional)
    repeated = sorted(normalize_email(item) for item in added if normalize_email(item) in invited)
    if repeated:
        raise TargetError(f"already invited: {', '.join(repeated)}; nothing was sent")
    unknown = sorted(removed - invited)
    if unknown:
        raise TargetError(f"not invited to this event: {', '.join(unknown)}; nothing was sent")
    after = replace(
        before,
        title=before.title if changes.subject is None else changes.subject,
        span=changed_span(before.span, changes.start, changes.end, zone),
        required=(*kept(before.required, removed), *unnamed(changes.add_required)),
        optional=(*kept(before.optional, removed), *unnamed(changes.add_optional)),
        location=before.location if changes.location is None else changes.location,
        body=before.body if changes.body is None else changes.body,
        show_as=before.show_as if changes.show_as is None else changes.show_as,
        reminder_minutes=(
            before.reminder_minutes
            if changes.reminder_minutes is None
            else changes.reminder_minutes
        ),
        private=before.private if changes.private is None else changes.private,
    )
    refuse_emptied(before, after)
    return replace(after, teams_meeting=online_after(before, after, changes))


def online_after(before: FormReading, after: FormReading, changes: EventChanges) -> bool:
    if changes.teams_meeting is not None:
        return changes.teams_meeting
    first_invitation = bool(after.attendees) and not before.attendees
    return before.teams_meeting or first_invitation


def with_options_of(reading: FormReading, source: FormReading) -> FormReading:
    return replace(
        reading,
        show_as=source.show_as,
        reminder_minutes=source.reminder_minutes,
        private=source.private,
    )


def refuse_emptied(before: FormReading, after: FormReading) -> None:
    if before.attendees and not after.attendees:
        raise SendRefusedError(
            "this would remove every attendee; use calendar_cancel instead. Nothing was sent."
        )


def kept(people: tuple[Attendee, ...], removed: set[str]) -> tuple[Attendee, ...]:
    return tuple(person for person in people if normalize_email(person.address) not in removed)


def unnamed(addresses: tuple[str, ...]) -> tuple[Attendee, ...]:
    return tuple(Attendee("", address) for address in addresses)
