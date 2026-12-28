from __future__ import annotations

from dataclasses import replace
from datetime import tzinfo
from enum import StrEnum

from office_mcp.features.calendar.compose.dates import When, date_shapes, parse_when, when_of
from office_mcp.features.calendar.compose.models import Span
from office_mcp.features.calendar.models import CalendarEvent
from office_mcp.features.calendar.parse import ONE_DAY, at_minutes, clean, split_canceled
from office_mcp.features.calendar.peek import subject_line, time_lines
from office_mcp.shared.errors import ActionNotVerifiedError
from office_mcp.shared.node import Node

CUT_MARKS = ("...", "\u2026")


class Likeness(StrEnum):
    SAME = "same"
    OTHER = "other"
    UNKNOWN = "unknown"


def zone_of(event: CalendarEvent) -> tzinfo:
    zone = event.start.tzinfo
    if zone is None:
        raise ActionNotVerifiedError("the calendar event has no time zone")
    return zone


def span_of(event: CalendarEvent) -> Span:
    if not event.all_day:
        return Span(event.start, event.end)
    return Span(event.start, at_minutes(event.last_day, 0, zone_of(event)), True)


def same_span(event: CalendarEvent, span: Span) -> bool:
    if event.all_day != span.all_day:
        return False
    if span.all_day:
        return (event.day, event.last_day) == (span.first_day, span.last_day)
    return (event.start, event.end) == (span.start, span.end)


def card_likeness(card: Node, event: CalendarEvent) -> Likeness:
    return combined(
        subject_likeness(subject_line(card), event),
        time_likeness(time_lines(card)[0], event),
    )


def text_likeness(subject: str, when: str, event: CalendarEvent) -> Likeness:
    return combined(subject_likeness(subject, event), time_likeness(when, event))


def combined(*found: Likeness) -> Likeness:
    if Likeness.OTHER in found:
        return Likeness.OTHER
    return Likeness.UNKNOWN if Likeness.UNKNOWN in found else Likeness.SAME


def subject_likeness(shown: str, event: CalendarEvent) -> Likeness:
    subject = split_canceled(clean(shown))[0].casefold()
    wanted = clean(event.subject).casefold()
    if subject == wanted:
        return Likeness.SAME
    if not subject or not wanted:
        return Likeness.UNKNOWN
    cut = next((mark for mark in CUT_MARKS if subject.endswith(mark)), "")
    if cut and wanted.startswith(subject.removesuffix(cut).strip()):
        return Likeness.SAME
    return Likeness.OTHER


def time_likeness(shown: str, event: CalendarEvent) -> Likeness:
    readings = [
        over_midnight(when)
        for shape in date_shapes(shown, None)
        if (when := parse_when(shown, shape)) is not None
    ]
    if not readings:
        return Likeness.UNKNOWN
    return Likeness.SAME if when_of(span_of(event)) in readings else Likeness.OTHER


def over_midnight(when: When) -> When:
    if when.start_minutes is None or when.end_minutes is None or when.first != when.last:
        return when
    ends_next_day = when.end_minutes < when.start_minutes
    return replace(when, last=when.last + ONE_DAY) if ends_next_day else when
