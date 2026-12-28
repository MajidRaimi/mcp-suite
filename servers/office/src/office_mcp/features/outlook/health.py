from __future__ import annotations

import re
from collections.abc import Iterable, Sequence
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from typing import Any

from office_mcp.shared.errors import OutlookUnavailableError

GO_ONLINE = "Go Online"
SIGN_IN = "Sign in"
SIGN_IN_BANNER = re.compile(
    r"^(?P<account>[^\s:]+@[^\s:]+):\s.*\bsign in again\b", re.IGNORECASE | re.DOTALL
)
MIDNIGHT_GRACE = time(0, 10)
TODAY_BUTTON = re.compile(
    r"(?:^|,\s*)Today,\s*(?:[A-Za-z]+,?\s+)?"
    r"(?:(?P<day>\d{1,2})\.?\s+(?P<month>[A-Za-z]+)\.?"
    r"|(?P<month_first>[A-Za-z]+)\.?\s+(?P<day_last>\d{1,2}))"
    r"(?:,?\s+(?P<year>\d{4}))?(?:\s*,.*)?\s*$"
)
TODAY_AGENDA = re.compile(
    r"^Today\s*•\s*[A-Za-z]+\s*•\s*"
    r"(?:(?P<day>\d{1,2})\s+(?P<month>[A-Za-z]+)|(?P<month_first>[A-Za-z]+)\s+(?P<day_last>\d{1,2}))"
    r"(?:,?\s+(?P<year>\d{4}))?(?:\s+AD)?$"
)
MONTHS = ("jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec")
NOT_WORKING = "Outlook is not working right now."
UNCONFIRMED = (
    "Outlook shows neither today's date nor an error, so it could not be confirmed that its mail "
    "is current. Turn on My Day in Outlook on the Mac to make this check possible."
)
OFFLINE_PROBLEM = (
    "Outlook is offline (it shows 'Outlook is offline' with a Go Online button), so no new mail "
    "is arriving and everything it shows is out of date. Sign in again or press Go Online in "
    "Outlook, then try again."
)


@dataclass(frozen=True)
class OutlookHealth:
    online: bool | None
    shown_today: date | None
    system_now: datetime
    sign_in: str | None = None

    @property
    def system_today(self) -> date:
        return self.system_now.date()

    @property
    def stale(self) -> bool:
        if self.shown_today is None or self.shown_today == self.system_today:
            return False
        just_after_midnight = self.system_now.time() < MIDNIGHT_GRACE
        return not (just_after_midnight and self.shown_today == self.system_today - timedelta(1))

    @property
    def blocking(self) -> tuple[str, ...]:
        found: list[str] = []
        if self.online is False:
            found.append(OFFLINE_PROBLEM)
        if self.stale and self.shown_today is not None:
            found.append(stale_problem(self.shown_today, self.system_today))
        return tuple(found)

    @property
    def warnings(self) -> tuple[str, ...]:
        return () if self.sign_in is None else (sign_in_problem(self.sign_in),)

    @property
    def problems(self) -> tuple[str, ...]:
        found = (*self.blocking, *self.warnings)
        return found or (() if self.confirmed else (UNCONFIRMED,))

    @property
    def confirmed(self) -> bool:
        return self.shown_today is not None and not self.stale

    @property
    def working(self) -> bool | None:
        if self.blocking or self.warnings:
            return False
        return True if self.confirmed else None

    def message(self) -> str:
        return " ".join((NOT_WORKING, *self.blocking, *self.warnings))

    def to_record(self) -> dict[str, Any]:
        return {
            "outlook_working": self.working,
            "outlook_online": self.online,
            "outlook_today": self.shown_today.isoformat() if self.shown_today else None,
            "outlook_sign_in_needed": self.sign_in is not None,
            "outlook_problems": list(self.problems),
        }


def unknown_health_record(problem: str) -> dict[str, Any]:
    return {
        "outlook_working": False,
        "outlook_online": None,
        "outlook_today": None,
        "outlook_sign_in_needed": None,
        "outlook_problems": [problem],
    }


def sign_in_problem(account: str) -> str:
    owner = f" for {account}" if account else ""
    return (
        f"Sign-in needed: Outlook shows a banner asking to sign in again{owner}. New mail may "
        "still arrive, but what Outlook shows can be out of date until this is fixed: click Sign "
        "in on the banner in Outlook on the Mac."
    )


def stale_problem(shown: date, today: date) -> str:
    return (
        f"Outlook's view is stuck on {spoken(shown)} while today is {spoken(today)}, so its "
        "Today and Yesterday groups, times and new mail are wrong. Quit and reopen Outlook, then "
        "try again."
    )


def spoken(day: date) -> str:
    return f"{day:%A} {day.day} {day:%B} {day.year}"


def read_health(labels: Iterable[str], system_now: datetime) -> OutlookHealth:
    shown = [" ".join(label.split()) for label in labels]
    today = shown_today(shown, system_now.date())
    return OutlookHealth(
        online=shown_online(shown, today),
        shown_today=today,
        system_now=system_now,
        sign_in=sign_in_account(shown),
    )


def shown_online(labels: Sequence[str], today: date | None) -> bool | None:
    if GO_ONLINE in labels:
        return False
    return True if today is not None else None


def is_status_text(text: str) -> bool:
    shown = " ".join(text.split())
    return bool(SIGN_IN_BANNER.match(shown) or TODAY_AGENDA.match(shown))


def sign_in_account(labels: Sequence[str]) -> str | None:
    if SIGN_IN not in labels:
        return None
    banner = next((match for label in labels if (match := SIGN_IN_BANNER.match(label))), None)
    return banner["account"] if banner is not None else ""


def shown_today(labels: Iterable[str], system_today: date) -> date | None:
    for label in labels:
        found = parse_today_label(label, system_today)
        if found is not None:
            return found
    return None


def parse_today_label(label: str, around: date) -> date | None:
    text = label.strip()
    match = TODAY_AGENDA.match(text) or TODAY_BUTTON.search(text)
    if match is None:
        return None
    month = month_number(match["month"] or match["month_first"])
    day = int(match["day"] or match["day_last"])
    if month is None:
        return None
    if match["year"]:
        return safe_date(int(match["year"]), month, day)
    return nearest_date(month, day, around)


def month_number(name: str) -> int | None:
    prefix = name.casefold()[:3]
    return MONTHS.index(prefix) + 1 if prefix in MONTHS else None


def nearest_date(month: int, day: int, around: date) -> date | None:
    candidates = [
        found
        for year in (around.year - 1, around.year, around.year + 1)
        if (found := safe_date(year, month, day)) is not None
    ]
    return min(candidates, key=lambda found: abs((found - around).days), default=None)


def safe_date(year: int, month: int, day: int) -> date | None:
    try:
        return date(year, month, day)
    except ValueError:
        return None


def require_working(labels: Iterable[str], system_now: datetime) -> OutlookHealth:
    health = read_health(labels, system_now)
    if health.blocking:
        raise OutlookUnavailableError(health.message())
    return health
