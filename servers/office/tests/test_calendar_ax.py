from __future__ import annotations

from datetime import UTC, date

from fakes.ax_backend import FakeElement, element
from fakes.p4_calendar_live import LiveDesk, invitation
from fakes.teams_gateway import FakeTeamsGateway
from fakes.trees import AppRig, app_rig, window

from office_mcp.features.calendar.ax import AxCalendar, CalendarAreaReader
from office_mcp.features.calendar.entry import CarefulTeams
from office_mcp.features.calendar.grid import calendar_owner, event_buttons
from office_mcp.features.teams.rail import TeamsApp
from office_mcp.shared.node import Node
from office_mcp.shared.waiting import Waiter

AREA_TITLE = "Calendar - Alex Example - Outlook"
MEETING = "Atlas review, 10:00 to 10:30, Monday, November 16, 2026, By Jane Doe, Busy"
JOIN = "https://teams.microsoft.com/l/meetup-join/invented"


class NoText:
    def read(self, element: object, placeholder: str = "") -> str:
        return ""

    def set_value(self, element: object, text: str) -> None:
        raise AssertionError("reading never writes")


def calendar_page() -> FakeElement:
    return element(
        "AXWebArea",
        element("AXButton", AXTitle=MEETING),
        element("AXTable", element("AXRow"), element("AXColumn", element("AXRow"))),
        element("AXLink", AXTitle="Join", AXURL=JOIN),
        AXTitle=AREA_TITLE,
    )


def outside_button() -> FakeElement:
    return element("AXButton", AXTitle=MEETING.replace("Atlas review", "Elsewhere"))


def handles(root: FakeElement) -> Node:
    return Node(
        role="AXWindow",
        handle=root,
        children=tuple(
            Node(
                role=str(kid.attributes["AXRole"]),
                title=str(kid.attributes.get("AXTitle", "")),
                handle=kid,
                children=(),
            )
            for kid in root.children
        ),
    )


def reader(rig: AppRig, main: FakeElement) -> tuple[AxCalendar, FakeTeamsGateway]:
    teams = FakeTeamsGateway([handles(main)])
    return AxCalendar(teams, NoText(), rig.app.waiter, CalendarAreaReader(rig.app)), teams


def test_only_the_calendar_page_is_read_after_it_was_found_once() -> None:
    page = calendar_page()
    main = window("Calendar | Microsoft Teams", outside_button(), page)
    calendar, teams = reader(app_rig(main), main)

    calendar.snapshot()
    before = teams.snapshots
    root = calendar.snapshot()

    assert teams.snapshots == before
    assert root.handle is page
    assert calendar_owner(root) == "Alex Example"
    assert [event.subject for event, _node in event_buttons(root, UTC)] == ["Atlas review"]
    assert root.find(lambda node: node.role == "AXColumn" and bool(node.children)) is None


def test_a_page_that_went_away_is_looked_up_again() -> None:
    page = calendar_page()
    main = window("Calendar | Microsoft Teams", page)
    calendar, teams = reader(app_rig(main), main)
    calendar.snapshot()
    calendar.snapshot()
    before = teams.snapshots

    page.attributes["AXTitle"] = "Something else"
    calendar.snapshot()

    assert teams.snapshots == before + 1


def test_a_page_whose_element_died_is_looked_up_again() -> None:
    page = calendar_page()
    main = window("Calendar | Microsoft Teams", page)
    calendar, teams = reader(app_rig(main), main)
    calendar.snapshot()
    before = teams.snapshots
    fresh = calendar_page()
    page.remove()
    main.add(fresh)
    teams.show(handles(main))

    assert calendar.snapshot().handle is fresh
    assert teams.snapshots == before + 1
    assert calendar.snapshot().children
    assert teams.snapshots == before + 1


def test_the_target_of_a_link_is_read_from_the_element() -> None:
    page = calendar_page()
    main = window("Calendar | Microsoft Teams", page)
    calendar, _teams = reader(app_rig(main), main)
    calendar.snapshot()

    link = calendar.snapshot().find(lambda node: node.role == "AXLink")

    assert link is not None
    assert calendar.link_target(link) == JOIN


def test_the_way_in_reuses_one_reading_until_something_is_done() -> None:
    desk = LiveDesk([invitation("Atlas review", date(2026, 11, 16))], app=TeamsApp.CALENDAR)
    waiter = app_rig(window("Calendar")).app.waiter
    careful = CarefulTeams(desk, waiter)

    first = careful.snapshot()
    assert careful.close_popups() == 0
    assert careful.snapshot() is first
    assert desk.snapshots == 1

    careful.scroll_into_view(Node(role="AXButton", handle="x"))
    assert careful.snapshot() is not first
    waiter.sleep(1.0)
    careful.snapshot()
    assert desk.snapshots == 3


class SlowBox:
    def __init__(self, waiter: Waiter, delay: float = 0.5) -> None:
        self._waiter = waiter
        self._delay = delay
        self._pending: tuple[float, str] | None = None
        self._shown = ""

    def set_value(self, element: object, text: str) -> None:
        self._pending = (self._waiter.clock() + self._delay, text)

    def read(self, element: object, placeholder: str = "") -> str:
        if self._pending is not None and self._waiter.clock() >= self._pending[0]:
            self._shown, self._pending = self._pending[1], None
        return "" if placeholder and self._shown == placeholder else self._shown


def message_box() -> tuple[AxCalendar, Node]:
    waiter = app_rig(window("Calendar")).app.waiter
    box = Node(role="AXTextArea", handle="message")
    return AxCalendar(FakeTeamsGateway([box]), SlowBox(waiter), waiter), box


def test_a_message_the_box_shows_late_is_awaited() -> None:
    calendar, box = message_box()

    calendar.write_text(box, "See you there")

    assert calendar.read_text(box, "") == "See you there"


def test_clearing_waits_for_an_empty_box_and_keeps_other_text() -> None:
    calendar, box = message_box()
    calendar.write_text(box, "See you there")

    assert calendar.clear_text(box, "Something the owner typed", "") is False
    assert calendar.read_text(box, "") == "See you there"
    assert calendar.clear_text(box, "See you there", "") is True
    assert calendar.read_text(box, "") == ""
