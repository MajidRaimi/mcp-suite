from __future__ import annotations

from datetime import UTC, date, datetime, timedelta

from fakes.clock import FakeClock
from fakes.lock import MemoryUiLock
from fakes.p4_calendar import CalendarDesk, CalendarRig, DeskEvent, calendar_rig

from office_mcp.features.calendar.models import CalendarEvent, DateRange, EventQuery
from office_mcp.features.calendar.recent import LIFETIME_SECONDS, RecentWeeks
from office_mcp.features.calendar.tools import CalendarTools
from office_mcp.shared.owner import Owner
from office_mcp.shared.runner import Lazy, Runner

SUNDAY = date(2026, 11, 15)
WEEK = DateRange(SUNDAY, SUNDAY + timedelta(days=6))
NEXT = WEEK.shifted(7)


def event(name: str, day: date, canceled: bool = False) -> CalendarEvent:
    start = datetime(day.year, day.month, day.day, 9, tzinfo=UTC)
    return CalendarEvent(
        id=name,
        subject=name,
        start=start,
        end=start + timedelta(minutes=30),
        all_day=False,
        location="",
        organizer="",
        show_as="busy",
        recurring=False,
        canceled=canceled,
    )


def query(first: date, days: int = 1, canceled: bool = False) -> EventQuery:
    return EventQuery(first, days, canceled, 100)


def test_a_kept_week_answers_any_day_inside_it() -> None:
    clock = FakeClock()
    weeks = RecentWeeks(clock)
    weeks.keep(WEEK, [event("late", SUNDAY + timedelta(days=2)), event("early", SUNDAY)])
    clock.sleep(20)

    found = weeks.answer(query(SUNDAY, 7))
    one_day = weeks.answer(query(SUNDAY + timedelta(days=2)))

    assert found is not None and [item.id for item in found.events] == ["early", "late"]
    assert found.age_seconds == 20
    assert one_day is not None and [item.id for item in one_day.events] == ["late"]


def test_a_range_is_answered_only_when_every_day_was_read() -> None:
    weeks = RecentWeeks(FakeClock())
    weeks.keep(WEEK, [])

    assert weeks.answer(query(SUNDAY, 8)) is None
    weeks.keep(NEXT.shifted(7), [])
    assert weeks.answer(query(SUNDAY, 15)) is None
    weeks.keep(NEXT, [])
    assert weeks.answer(query(SUNDAY, 21)) is not None


def test_old_or_cleared_weeks_are_never_used() -> None:
    clock = FakeClock()
    weeks = RecentWeeks(clock)
    weeks.keep(WEEK, [])
    clock.sleep(LIFETIME_SECONDS)
    assert weeks.answer(query(SUNDAY)) is None

    weeks.keep(WEEK, [])
    weeks.clear()
    assert weeks.answer(query(SUNDAY)) is None


def test_canceled_events_follow_the_question() -> None:
    weeks = RecentWeeks(FakeClock())
    weeks.keep(WEEK, [event("gone", SUNDAY, canceled=True)])

    hidden, shown = weeks.answer(query(SUNDAY)), weeks.answer(query(SUNDAY, canceled=True))

    assert hidden is not None and hidden.events == ()
    assert shown is not None and len(shown.events) == 1


def tools_for(rig: CalendarRig) -> CalendarTools:
    runner = Runner(MemoryUiLock(), FakeClock(), 1.0, 1.0)
    return CalendarTools(runner, Lazy(lambda: rig.service), Owner("Alex Example", ""))


def test_a_second_question_does_not_touch_teams() -> None:
    rig = calendar_rig(CalendarDesk([DeskEvent("Atlas", date(2026, 11, 16))]))
    tools = tools_for(rig)
    first = tools.calendar_events(start="2026-11-16")
    looks = rig.desk.snapshots

    again = tools.calendar_events(start="2026-11-16")

    assert again["events"] == first["events"]
    assert rig.desk.snapshots == looks
    tools.calendar_events(start="2026-11-16", refresh=True)
    assert rig.desk.snapshots > looks


def test_an_answer_makes_the_next_question_read_again() -> None:
    rig = calendar_rig(CalendarDesk([DeskEvent("Atlas", date(2026, 11, 16))]))
    tools = tools_for(rig)
    listed = tools.calendar_events(start="2026-11-16")
    tools.calendar_respond(listed["events"][0]["id"], "accept")
    looks = rig.desk.snapshots

    tools.calendar_events(start="2026-11-16")

    assert rig.desk.snapshots > looks
