from __future__ import annotations

from datetime import date

import pytest
from fakes.ax_backend import FakeElement, element
from fakes.clock import FakeClock
from fakes.p4_calendar_live import LiveDesk, invitation, live_rig
from fakes.trees import app_rig

from office_mcp.features.calendar.layout import AxWindowNudge, Size
from office_mcp.features.calendar.models import EventListing
from office_mcp.features.teams.rail import TeamsApp
from office_mcp.shared.errors import ActionNotVerifiedError, UiTimeoutError
from office_mcp.shared.runner import Deadline

DAY = date(2026, 11, 16)
SIZE = (1536.0, 864.0)


class PlainSizes:
    def decode(self, value: object) -> Size | None:
        return value if isinstance(value, tuple) else None

    def encode(self, size: Size) -> object:
        return size


def listing(desk: LiveDesk) -> EventListing:
    service = live_rig(desk).service
    query = service.query("2026-11-16", 1, False, 300)
    return service.listing(query, Deadline.after(FakeClock(), 120.0))


def nudge_rig(**attributes: object) -> tuple[AxWindowNudge, FakeElement, FakeElement, list[object]]:
    rig = app_rig()
    window = element("AXWindow", AXSize=SIZE, **attributes)
    area = element("AXWebArea")
    window.add(element("AXGroup", area))
    seen: list[object] = []

    def resize(value: object) -> None:
        seen.append(value)
        window.attributes["AXSize"] = value

    window.on_set["AXSize"] = resize
    return AxWindowNudge(rig.app, rig.app.waiter, PlainSizes()), window, area, seen


def test_a_toolbar_that_came_up_folded_is_unfolded_once_and_the_week_is_read() -> None:
    desk = LiveDesk([invitation("Atlas review", DAY)], toolbar_folded=True)

    found = listing(desk)

    assert [event.subject for event in found.events] == ["Atlas review"]
    assert desk.nudges == 1
    assert desk.app is TeamsApp.CHAT


def test_a_normal_toolbar_never_resizes_the_window() -> None:
    desk = LiveDesk([invitation("Atlas review", DAY)])

    listing(desk)

    assert desk.nudges == 0


def test_a_toolbar_that_stays_folded_is_nudged_only_once_and_then_reported() -> None:
    desk = LiveDesk([], toolbar_folded=True, nudge_unfolds=False)

    with pytest.raises(UiTimeoutError, match="no view menu, date range"):
        listing(desk)

    assert desk.nudges == 1


def test_the_window_gets_one_point_narrower_and_back() -> None:
    nudge, window, area, seen = nudge_rig()

    assert nudge.nudge(area) is True
    assert seen == [(1535.0, 864.0), SIZE]
    assert window.attributes["AXSize"] == SIZE


def test_a_full_screen_window_is_left_alone() -> None:
    nudge, _window, area, seen = nudge_rig(AXFullScreen=True)

    assert nudge.nudge(area) is False
    assert seen == []


def test_a_window_that_does_not_go_back_is_reported() -> None:
    nudge, window, area, _seen = nudge_rig()

    def only_shrinks(value: object) -> None:
        window.attributes["AXSize"] = (1535.0, 864.0)

    window.on_set["AXSize"] = only_shrinks

    with pytest.raises(ActionNotVerifiedError, match="did not go back"):
        nudge.nudge(area)
