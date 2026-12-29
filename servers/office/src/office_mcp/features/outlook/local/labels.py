from __future__ import annotations

from datetime import date, datetime, timedelta

from office_mcp.features.outlook.local.layout import Header

PINNED = "Pinned"
TODAY = "Today"
YESTERDAY = "Yesterday"
THIS_WEEK = "This Week"
LAST_WEEK = "Last Week"
THIS_MONTH = "This Month"
LAST_MONTH = "Last Month"
OLDER = "Older"
DAYS_PER_WEEK = 7
SATURDAY = 5


def time_label(moment: datetime, today: date) -> str:
    day = moment.date()
    if day == today:
        return f"{moment:%H:%M}"
    if day == today - timedelta(days=1):
        return YESTERDAY
    return f"{day:%d/%m/%Y}"


def sent_label(moment: datetime, today: date) -> str:
    day = moment.date()
    clock = f"{moment:%H:%M}"
    if day == today:
        return f"{TODAY} at {clock}"
    if day == today - timedelta(days=1):
        return f"{YESTERDAY} at {clock}"
    return f"{day:%A}, {day.day} {day:%B} {day.year} at {clock}"


def group_label(header: Header, moment: datetime, today: date) -> str:
    if header.pinned:
        return PINNED
    day = moment.date()
    if day > today:
        return ""
    if day == today:
        return TODAY
    if day == today - timedelta(days=1):
        return YESTERDAY
    week = week_start(today)
    if day >= week:
        return THIS_WEEK
    if day >= week - timedelta(days=DAYS_PER_WEEK):
        return LAST_WEEK
    month = today.replace(day=1)
    if day >= month:
        return THIS_MONTH
    return LAST_MONTH if day >= (month - timedelta(days=1)).replace(day=1) else OLDER


def week_start(day: date) -> date:
    return day - timedelta(days=(day.weekday() - SATURDAY) % DAYS_PER_WEEK)
