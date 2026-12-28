from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from enum import StrEnum

from office_mcp.features.calendar.compose.models import Span
from office_mcp.features.calendar.parse import (
    DASH_LIKE,
    WEEKDAYS,
    clean,
    clock_minutes,
    safe_date,
)

HOUR_MINUTES = 60
NOON = 12
DATE_PART = r"\d{1,4}[/.\-]\d{1,2}[/.\-]\d{1,4}"
DATE_TOKEN = re.compile(
    r"(?P<one>\d{1,4})(?P<mark>[/.\-])(?P<two>\d{1,2})(?P=mark)(?P<three>\d{1,4})"
)
WEEKDAY_DATE = re.compile(rf"(?P<weekday>[^\W\d_]+)\.?,?\s+(?P<date>{DATE_PART})")
CLOCK_TOKEN = re.compile(
    r"(?<!\d)(?P<hour>\d{1,2}):(?P<minute>\d{2})(?!\d)(?:\s*(?P<half>[AaPp][Mm]))?"
)
LONG_DATE = re.compile(r"(?P<month>[A-Za-z]{3,9})\.?\s+(?P<day>\d{1,2}),\s+(?P<year>\d{4})")
ZONE_OFFSET = re.compile(r"\(UTC(?:(?P<sign>[+-])(?P<hours>\d{1,2}):(?P<minutes>\d{2}))?\)")
WEEKDAY_NAMES = ("mon", "tue", "wed", "thu", "fri", "sat", "sun")


class DateOrder(StrEnum):
    MONTH_FIRST = "month_first"
    DAY_FIRST = "day_first"
    YEAR_FIRST = "year_first"


@dataclass(frozen=True)
class DateShape:
    order: DateOrder
    mark: str = "/"

    def format(self, day: date) -> str:
        year, month, number = f"{day.year:04d}", f"{day.month:02d}", f"{day.day:02d}"
        parts = {
            DateOrder.MONTH_FIRST: (month, number, year),
            DateOrder.DAY_FIRST: (number, month, year),
            DateOrder.YEAR_FIRST: (year, month, number),
        }[self.order]
        return self.mark.join(parts)

    def parse(self, text: str) -> date | None:
        match = DATE_TOKEN.search(plain(text))
        if match is None:
            return None
        one, two, three = int(match["one"]), int(match["two"]), int(match["three"])
        year, month, number = {
            DateOrder.MONTH_FIRST: (three, one, two),
            DateOrder.DAY_FIRST: (three, two, one),
            DateOrder.YEAR_FIRST: (one, two, three),
        }[self.order]
        try:
            return date(year, month, number) if year >= 1000 else None
        except ValueError:
            return None


@dataclass(frozen=True)
class ClockShape:
    twelve_hour: bool
    padded: bool

    def format(self, minutes: int) -> str:
        hour, minute = divmod(minutes, HOUR_MINUTES)
        if not self.twelve_hour:
            return f"{hour:02d}:{minute:02d}" if self.padded else f"{hour}:{minute:02d}"
        half = "PM" if hour >= NOON else "AM"
        shown = hour % NOON or NOON
        return f"{shown:02d}:{minute:02d} {half}" if self.padded else f"{shown}:{minute:02d} {half}"


@dataclass(frozen=True)
class When:
    first: date
    last: date
    start_minutes: int | None
    end_minutes: int | None

    @property
    def all_day(self) -> bool:
        return self.start_minutes is None


def plain(text: str) -> str:
    kept = "".join(char for char in text if unicodedata.category(char) != "Cf")
    return clean(kept).translate(DASH_LIKE)


def minutes_of(moment: datetime) -> int:
    return moment.hour * HOUR_MINUTES + moment.minute


def parse_clock(text: str) -> int | None:
    match = CLOCK_TOKEN.fullmatch(plain(text))
    if match is None:
        return None
    return clock_minutes(match["hour"], match["minute"], match["half"])


def clock_shape(sample: str) -> ClockShape | None:
    match = CLOCK_TOKEN.fullmatch(plain(sample))
    if match is None:
        return None
    twelve_hour = match["half"] is not None
    wide = len(match["hour"]) == 2
    padded = match["hour"].startswith("0") or (wide and not twelve_hour)
    return ClockShape(twelve_hour, padded)


def long_date(text: str) -> date | None:
    match = LONG_DATE.search(plain(text))
    if match is None:
        return None
    return safe_date(int(match["year"]), match["month"], int(match["day"]))


def weekday_matches(name: str, day: date) -> bool:
    folded = name.casefold()
    return folded not in WEEKDAYS or folded[:3] == WEEKDAY_NAMES[day.weekday()]


def date_shapes(label: str, pane: date | None) -> tuple[DateShape, ...]:
    text = plain(label)
    match = WEEKDAY_DATE.search(text)
    token = DATE_TOKEN.search(text)
    if token is None:
        return ()
    weekday = match["weekday"] if match is not None else ""
    found: list[DateShape] = []
    for order in DateOrder:
        shape = DateShape(order, token["mark"])
        day = shape.parse(token.group(0))
        if day is None or not weekday_matches(weekday, day):
            continue
        if pane is None or pane == day:
            found.append(shape)
    return tuple(found)


def parse_when(label: str, shape: DateShape) -> When | None:
    text = plain(label)
    days: list[date] = []
    for match in WEEKDAY_DATE.finditer(text):
        day = shape.parse(match["date"])
        if day is None or not weekday_matches(match["weekday"], day):
            return None
        days.append(day)
    clocks = [
        (found["hour"], found["minute"], found["half"]) for found in CLOCK_TOKEN.finditer(text)
    ]
    if len(days) not in (1, 2) or len(clocks) not in (0, 2):
        return None
    if not clocks:
        return When(days[0], days[-1], None, None)
    (first_hour, first_minute, first_half), (last_hour, last_minute, last_half) = clocks
    start = clock_minutes(first_hour, first_minute, first_half or last_half)
    end = clock_minutes(last_hour, last_minute, last_half or first_half)
    if start is None or end is None:
        return None
    return When(days[0], days[-1], start, end)


def when_of(span: Span) -> When:
    if span.all_day:
        return When(span.first_day, span.last_day, None, None)
    return When(span.first_day, span.last_day, minutes_of(span.start), minutes_of(span.end))


def zone_offset(label: str) -> timedelta | None:
    match = ZONE_OFFSET.search(plain(label))
    if match is None:
        return None
    if match["sign"] is None:
        return timedelta(0)
    offset = timedelta(hours=int(match["hours"]), minutes=int(match["minutes"]))
    return -offset if match["sign"] == "-" else offset


def standard_offset(moment: datetime) -> timedelta | None:
    offset = moment.utcoffset()
    if offset is None:
        return None
    return offset - (moment.dst() or timedelta(0))
