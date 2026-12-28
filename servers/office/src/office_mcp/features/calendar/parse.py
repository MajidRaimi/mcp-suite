from __future__ import annotations

import re
from calendar import monthrange
from collections.abc import Callable
from dataclasses import dataclass, replace
from datetime import date, datetime, time, timedelta, tzinfo

from office_mcp.features.calendar.models import (
    CalendarEvent,
    DateRange,
    EventReference,
    EventTitle,
)

SEPARATOR = ", "
ORGANIZER_PREFIX = "By "
RECURRING_MARK = "recurring event"
CANCELED_PREFIXES = ("Canceled: ", "Cancelled: ")
NOON = 12
ONE_DAY = timedelta(days=1)
SPACE_LIKE = str.maketrans({"\u00a0": " ", "\u202f": " ", "\u2009": " "})
DASH_LIKE = str.maketrans({"\u2012": "-", "\u2013": "-", "\u2014": "-", "\u2212": "-"})
SHOW_AS: dict[str, str] = {
    "free": "free",
    "tentative": "tentative",
    "busy": "busy",
    "away": "out_of_office",
    "out of office": "out_of_office",
    "working elsewhere": "working_elsewhere",
}
MONTH_NAMES = (
    "january",
    "february",
    "march",
    "april",
    "may",
    "june",
    "july",
    "august",
    "september",
    "october",
    "november",
    "december",
)
MONTHS: dict[str, int] = {
    **{name: number for number, name in enumerate(MONTH_NAMES, start=1)},
    **{name[:3]: number for number, name in enumerate(MONTH_NAMES, start=1)},
    "sept": 9,
}
WEEKDAYS = frozenset(
    name
    for full in ("monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday")
    for name in (full, full[:3])
)
CLOCK = r"(?P<{hour}>\d{{1,2}}):(?P<{minute}>\d{{2}})(?:\s*(?P<{half}>[AaPp][Mm]))?"
START_CLOCK = CLOCK.format(hour="sh", minute="sm", half="sp")
END_CLOCK = CLOCK.format(hour="eh", minute="em", half="ep")
DAY = (
    rf"(?:{'|'.join(sorted(WEEKDAYS, key=len, reverse=True))}), "
    r"(?P<month{n}>[A-Za-z]{{3,9}})\.? (?P<day{n}>\d{{1,2}}), (?P<year{n}>\d{{4}})"
)
FIRST_DAY, SECOND_DAY = DAY.format(n=1), DAY.format(n=2)
OPENING = r"(?:^|, )"
CLOSING = r"(?=, |$)"
SAME_DAY = re.compile(
    rf"{OPENING}{START_CLOCK} to {END_CLOCK}, {FIRST_DAY}{CLOSING}", re.IGNORECASE
)
SPANNING = re.compile(
    rf"{OPENING}{START_CLOCK},? {FIRST_DAY} to {END_CLOCK},? {SECOND_DAY}{CLOSING}",
    re.IGNORECASE,
)
ALL_DAY = re.compile(
    rf"{OPENING}all[ -]day(?: event)?, {FIRST_DAY}(?: to {SECOND_DAY})?{CLOSING}", re.IGNORECASE
)
MONTH = r"(?P<{name}>[A-Za-z]{{3,9}})\.?"
RANGE_PATTERNS = (
    re.compile(
        MONTH.format(name="m1")
        + r"\s+(?P<d1>\d{1,2}),\s*(?P<y1>\d{4})\s*-\s*"
        + MONTH.format(name="m2")
        + r"\s+(?P<d2>\d{1,2}),\s*(?P<y2>\d{4})"
    ),
    re.compile(
        MONTH.format(name="m1")
        + r"\s+(?P<d1>\d{1,2})\s*-\s*"
        + MONTH.format(name="m2")
        + r"\s+(?P<d2>\d{1,2}),\s*(?P<y2>\d{4})"
    ),
    re.compile(
        MONTH.format(name="m1") + r"\s+(?P<d1>\d{1,2})\s*-\s*(?P<d2>\d{1,2}),\s*(?P<y2>\d{4})"
    ),
)
JUMP_SUFFIX = ", Jump to a specific date"
SHOWN_DAY = re.compile(r"(?P<month>[A-Za-z]{3,9}) (?P<day>\d{1,2}), (?P<year>\d{4})")
SHOWN_MONTH = re.compile(r"(?P<month>[A-Za-z]{3,9}) (?P<year>\d{4})(?=$|,)")
VIEW_LABEL = re.compile(r"(?P<view>[A-Za-z][A-Za-z ]*?)\s+selected\.?\s*$")
ICON_PREFIX = re.compile(r"^Professional icon, (?=\S)")
LIKELY_ICON_PREFIX = re.compile(r"^[A-Z][a-z]*(?: [A-Za-z]+){0,2} icon, (?=\S)")

SLOT_SUMMARY = re.compile(r"^(?:\d+|no) events?$", re.IGNORECASE)


def clean(text: str) -> str:
    return " ".join(text.translate(SPACE_LIKE).split())


def without_icon(text: str) -> str:
    return ICON_PREFIX.sub("", text)


def is_titled(shown: str, wanted: str) -> bool:
    subject = clean(wanted)
    return shown in (subject, without_icon(subject)) or (
        LIKELY_ICON_PREFIX.sub("", shown) == subject
    )


def parse_event_title(title: str) -> EventTitle | None:
    text = clean(title)
    when = event_when(text)
    if when is None:
        return None
    subject, canceled = split_canceled(without_icon(text[: when.first_char].strip()))
    tokens = [token for token in text[when.last_char :].split(SEPARATOR) if token.strip()]
    if not subject and (not tokens or SLOT_SUMMARY.match(tokens[0].strip())):
        return None
    tail = event_tail(tokens)
    return EventTitle(
        subject=subject,
        day=when.day,
        start_minutes=when.start_minutes,
        end_day=when.end_day,
        end_minutes=when.end_minutes,
        location=tail.location,
        organizer=tail.organizer,
        show_as=tail.show_as,
        recurring=tail.recurring,
        canceled=canceled,
    )


@dataclass(frozen=True)
class EventWhen:
    first_char: int
    last_char: int
    day: date
    start_minutes: int | None
    end_day: date
    end_minutes: int | None


@dataclass(frozen=True)
class EventTail:
    location: str
    organizer: str
    show_as: str
    recurring: bool


def event_when(text: str) -> EventWhen | None:
    found = [
        when
        for pattern, read in WHEN_READERS
        for match in pattern.finditer(text)
        if (when := read(match)) is not None
    ]
    return max(found, key=lambda when: when.last_char, default=None)


def same_day_when(match: re.Match[str]) -> EventWhen | None:
    day = match_day(match, "1")
    start = clock_minutes(match["sh"], match["sm"], match["sp"] or match["ep"])
    end = clock_minutes(match["eh"], match["em"], match["ep"] or match["sp"])
    if day is None or start is None or end is None:
        return None
    end_day = day if end >= start else day + ONE_DAY
    return EventWhen(match.start(), match.end(), day, start, end_day, end)


def spanning_when(match: re.Match[str]) -> EventWhen | None:
    day, end_day = match_day(match, "1"), match_day(match, "2")
    start = clock_minutes(match["sh"], match["sm"], match["sp"] or match["ep"])
    end = clock_minutes(match["eh"], match["em"], match["ep"] or match["sp"])
    if day is None or end_day is None or start is None or end is None:
        return None
    if start == end == 0 and end_day > day:
        return EventWhen(match.start(), match.end(), day, None, end_day, None)
    return EventWhen(match.start(), match.end(), day, start, end_day, end)


def all_day_when(match: re.Match[str]) -> EventWhen | None:
    day = match_day(match, "1")
    if day is None:
        return None
    last = match_day(match, "2") if match["month2"] else day
    if last is None or last < day:
        return None
    return EventWhen(match.start(), match.end(), day, None, last + ONE_DAY, None)


def match_day(match: re.Match[str], number: str) -> date | None:
    return safe_date(
        int(match[f"year{number}"]), match[f"month{number}"], int(match[f"day{number}"])
    )


WHEN_READERS: tuple[tuple[re.Pattern[str], Callable[[re.Match[str]], EventWhen | None]], ...] = (
    (SAME_DAY, same_day_when),
    (SPANNING, spanning_when),
    (ALL_DAY, all_day_when),
)


def event_tail(tokens: list[str]) -> EventTail:
    shown = [index for index, token in enumerate(tokens) if token.casefold() in SHOW_AS]
    show_as_at = shown[-1] if shown else first_flag(tokens)
    body, flags = tokens[:show_as_at], tokens[show_as_at:]
    organizer_at = organizer_index(body)
    return EventTail(
        location=SEPARATOR.join(body[:organizer_at]).strip(),
        organizer=SEPARATOR.join(body[organizer_at:])[len(ORGANIZER_PREFIX) :].strip(),
        show_as=SHOW_AS[tokens[show_as_at].casefold()] if shown else "",
        recurring=any(flag.casefold().endswith(RECURRING_MARK) for flag in flags),
    )


def first_flag(tokens: list[str]) -> int:
    return next(
        (index for index, token in enumerate(tokens) if token.casefold().endswith(RECURRING_MARK)),
        len(tokens),
    )


def organizer_index(tokens: list[str]) -> int:
    found = [index for index, token in enumerate(tokens) if token.startswith(ORGANIZER_PREFIX)]
    return found[-1] if found else len(tokens)


def split_canceled(subject: str) -> tuple[str, bool]:
    for prefix in CANCELED_PREFIXES:
        if subject.startswith(prefix):
            return subject[len(prefix) :], True
    return subject, False


def clock_minutes(hour_text: str, minute_text: str, half: str | None) -> int | None:
    hour, minute = int(hour_text), int(minute_text)
    if minute > 59:
        return None
    if half is None:
        return hour * 60 + minute if hour < 24 else None
    if not 1 <= hour <= NOON:
        return None
    hour = hour % NOON + (NOON if half.casefold() == "pm" else 0)
    return hour * 60 + minute


def safe_date(year: int, month_name: str, day: int) -> date | None:
    month = MONTHS.get(month_name.casefold())
    if month is None:
        return None
    try:
        return date(year, month, day)
    except ValueError:
        return None


def event_id(
    subject: str, start: str, end: str, organizer: str = "", canceled: bool = False
) -> str:
    return EventReference(subject, start, end, organizer, canceled).id


def build_event(title: str, zone: tzinfo) -> CalendarEvent | None:
    parsed = parse_event_title(title)
    if parsed is None:
        return None
    event = CalendarEvent(
        id="",
        subject=parsed.subject,
        start=at_minutes(parsed.day, parsed.start_minutes or 0, zone),
        end=at_minutes(parsed.end_day, parsed.end_minutes or 0, zone),
        all_day=parsed.all_day,
        location=parsed.location,
        organizer=parsed.organizer,
        show_as=parsed.show_as,
        recurring=parsed.recurring,
        canceled=parsed.canceled,
    )
    return replace(event, id=event.reference.id)


def at_minutes(day: date, minutes: int, zone: tzinfo) -> datetime:
    clock = time(minutes // 60 % 24, minutes % 60)
    return datetime.combine(day, clock, tzinfo=zone)


def parse_range_label(label: str) -> DateRange | None:
    text = clean(label).translate(DASH_LIKE)
    for pattern in RANGE_PATTERNS:
        for match in pattern.finditer(text):
            found = range_from(match.groupdict())
            if found is not None:
                return found
    return None


def parse_shown_label(label: str) -> DateRange | None:
    text = clean(label).split(JUMP_SUFFIX)[0]
    found = parse_range_label(text)
    if found is not None:
        return found
    if (day := SHOWN_DAY.fullmatch(text)) is not None:
        shown = safe_date(int(day["year"]), day["month"], int(day["day"]))
        return DateRange(shown, shown) if shown is not None else None
    if (month := SHOWN_MONTH.match(text)) is not None:
        return month_range(int(month["year"]), month["month"])
    return None


def month_range(year: int, month_name: str) -> DateRange | None:
    first = safe_date(year, month_name, 1)
    if first is None:
        return None
    return DateRange(first, first.replace(day=monthrange(first.year, first.month)[1]))


def range_from(groups: dict[str, str | None]) -> DateRange | None:
    year_last = int(groups["y2"] or 0)
    month_first = groups["m1"] or ""
    month_last = groups.get("m2") or month_first
    year_first = int(groups.get("y1") or year_last)
    last = safe_date(year_last, month_last, int(groups["d2"] or 0))
    first = safe_date(year_first, month_first, int(groups["d1"] or 0))
    if first is not None and last is not None and first > last and groups.get("y1") is None:
        first = safe_date(year_last - 1, month_first, first.day)
    if first is None or last is None or first > last:
        return None
    return DateRange(first, last)


def parse_view_label(label: str) -> str | None:
    match = VIEW_LABEL.search(clean(label))
    return match["view"].strip().casefold() if match is not None else None
