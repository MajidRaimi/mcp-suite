from __future__ import annotations

from datetime import date

import pytest
from fakes.clock import FakeClock
from fakes.p4_calendar import week_start
from fakes.p4_calendar_live import (
    TODAY,
    LiveDesk,
    LiveEvent,
    invitation,
    live_rig,
    own_appointment,
)

from office_mcp.features.calendar.grid import NEXT_WEEK_PREFIX, day_button, toolbar_button
from office_mcp.features.calendar.models import EventListing
from office_mcp.features.teams.rail import TeamsApp
from office_mcp.shared.errors import UiTimeoutError
from office_mcp.shared.runner import Deadline

THIS_WEEK = date(2026, 11, 16)
NEXT_WEEK = date(2026, 11, 24)
NEW_YEAR = date(2027, 1, 1)


def listing(desk: LiveDesk, start: str, days: int, canceled: bool = False) -> EventListing:
    service = live_rig(desk).service
    return service.listing(
        service.query(start, days, canceled, 300), Deadline.after(FakeClock(), 120.0)
    )


def subjects(found: EventListing) -> list[str]:
    return [event.subject for event in found.events]


def test_the_next_week_button_is_never_the_next_month_button() -> None:
    root = LiveDesk([], app=TeamsApp.CALENDAR).render()

    found = toolbar_button(root, NEXT_WEEK_PREFIX)

    assert found is not None
    assert found.handle == "next"


def test_an_adjacent_week_uses_the_week_button_and_leaves_the_month_alone() -> None:
    desk = LiveDesk([invitation("Atlas review", NEXT_WEEK)])

    found = listing(desk, "2026-11-24", 1)

    assert subjects(found) == ["Atlas review"]
    assert desk.pressed == ["rail:Calendar", "next", "today", "rail:Chat"]


def test_a_far_date_jumps_with_the_day_button_and_comes_back() -> None:
    desk = LiveDesk([invitation("New year call", NEW_YEAR)])

    found = listing(desk, "2027-01-01", 1)

    assert subjects(found) == ["New year call"]
    assert desk.pressed == [
        "rail:Calendar",
        "month-next",
        "day:2027-01-01",
        "today",
        "rail:Chat",
    ]


def test_a_past_date_pages_the_month_backwards() -> None:
    desk = LiveDesk([invitation("Old call", date(2026, 8, 12))])

    assert subjects(listing(desk, "2026-08-12", 1)) == ["Old call"]
    assert desk.pressed.count("month-prev") == 3
    assert "month-next" not in desk.pressed


def test_a_week_away_from_today_is_restored_with_its_day_button() -> None:
    desk = LiveDesk([invitation("Atlas review", THIS_WEEK)], week_first=date(2026, 12, 20))

    listing(desk, "2026-11-16", 1)

    assert desk.week_first == date(2026, 12, 20)
    assert "day:2026-12-20" in desk.pressed
    assert "today" not in desk.pressed


def test_a_hidden_date_picker_falls_back_to_week_steps() -> None:
    desk = LiveDesk([invitation("New year call", NEW_YEAR)], shows_picker=False)

    assert subjects(listing(desk, "2027-01-01", 1)) == ["New year call"]
    assert desk.pressed.count("next") == 6


def test_a_month_of_events_over_the_year_end_has_no_repeats() -> None:
    over_new_year = LiveEvent(
        "Training class",
        date(2026, 12, 26),
        last_day=date(2026, 12, 28),
        label=(
            "Training class, 13:00 Saturday, December 26, 2026 to 17:00 Monday, "
            "December 28, 2026, By Alice Example, Tentative"
        ),
    )
    desk = LiveDesk(
        [
            own_appointment("Too early", date(2026, 12, 9)),
            own_appointment("First day", date(2026, 12, 10)),
            over_new_year,
            invitation("New year call", NEW_YEAR),
            own_appointment("Last day", date(2027, 1, 9)),
            own_appointment("Too late", date(2027, 1, 10)),
        ]
    )

    found = listing(desk, "2026-12-10", 31)

    assert subjects(found) == ["First day", "Training class", "New year call", "Last day"]
    assert found.warnings == ()
    assert desk.week_first == week_start(TODAY)


def test_an_all_day_event_that_began_earlier_is_listed() -> None:
    holiday = LiveEvent(
        "Public holiday",
        date(2026, 11, 14),
        last_day=date(2026, 11, 17),
        label=(
            "Public holiday, 00:00 Saturday, November 14, 2026 to 00:00 Wednesday, "
            "November 18, 2026, Free"
        ),
    )

    found = listing(LiveDesk([holiday]), "2026-11-17", 1)

    assert [(event.start_text(), event.end_text()) for event in found.events] == [
        ("2026-11-14", "2026-11-18")
    ]


def test_the_selected_time_slot_is_not_an_event() -> None:
    desk = LiveDesk([invitation("Atlas review", THIS_WEEK)], ghost_slot=True)

    found = listing(desk, "2026-11-15", 7)

    assert subjects(found) == ["Atlas review"]
    assert found.warnings == ()


def overnight() -> LiveEvent:
    return LiveEvent(
        "Night shift",
        THIS_WEEK,
        last_day=date(2026, 11, 17),
        label=(
            "Night shift, 22:00 Monday, November 16, 2026 to 06:00 Tuesday, November 17, 2026, "
            "By Alice Example, Busy"
        ),
    )


def test_an_overnight_event_drawn_in_two_pieces_is_listed_once() -> None:
    desk = LiveDesk([overnight(), overnight()], announced_extra=-1)

    assert subjects(listing(desk, "2026-11-16", 1)) == ["Night shift"]


def test_two_overnight_events_that_look_the_same_stay_two() -> None:
    desk = LiveDesk([overnight(), overnight()])

    assert subjects(listing(desk, "2026-11-16", 1)) == ["Night shift", "Night shift"]


def test_a_grid_that_fills_late_is_waited_for() -> None:
    desk = LiveDesk([invitation("Atlas review", THIS_WEEK)], renders_late=4)

    assert subjects(listing(desk, "2026-11-16", 1)) == ["Atlas review"]


def test_events_teams_counts_but_does_not_show_are_reported() -> None:
    desk = LiveDesk([invitation("Atlas review", THIS_WEEK)], announced_extra=2)

    found = listing(desk, "2026-11-16", 1)

    assert subjects(found) == ["Atlas review"]
    assert "counts 3 events" in found.warnings[0]


def test_a_week_that_never_shows_is_an_error_and_not_an_empty_list() -> None:
    desk = LiveDesk([invitation("Atlas review", NEXT_WEEK)], week_buttons_stuck=True)

    with pytest.raises(UiTimeoutError, match="did not show"):
        listing(desk, "2026-11-24", 1)


def test_a_failed_restore_is_a_warning_and_keeps_the_events() -> None:
    desk = LiveDesk([invitation("Atlas review", NEXT_WEEK)], today_stuck=True)

    found = listing(desk, "2026-11-24", 1)

    assert subjects(found) == ["Atlas review"]
    assert "calendar view and week from before" in found.warnings[0]
    assert desk.app is TeamsApp.CHAT


@pytest.mark.parametrize("day", [date(2026, 11, 1), date(2026, 11, 30), date(2026, 12, 12)])
def test_day_buttons_match_the_whole_date(day: date) -> None:
    root = LiveDesk([], app=TeamsApp.CALENDAR).render()

    found = day_button(root, day)

    assert found is not None
    assert found.handle == f"day:{day}"
