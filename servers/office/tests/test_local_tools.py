from __future__ import annotations

from datetime import UTC, datetime
from pathlib import Path

import pytest
from fakes.clock import FakeClock
from fakes.lock import MemoryUiLock
from fakes.p1_mail import MailGateway, MailRig, PaneSpec, mail_rig, mail_row, reading_pane
from fakes.p4_calendar import CalendarDesk, DeskEvent, calendar_rig
from fakes.store_calendar import Booking
from fakes.store_desk import TODAY, Desk, desk, local_calendar
from fakes.store_mail import SENT, Mail, riyadh
from fakes.trees import folder_row, outlook_rows

from office_mcp.features.calendar.tools import CalendarTools
from office_mcp.features.outlook.mail.tools import MailTools
from office_mcp.features.outlook.window import FocusedTab
from office_mcp.shared.owner import Owner
from office_mcp.shared.runner import Lazy, Runner
from office_mcp.shared.settings import OUTLOOK_STORE, Settings

ON_SCREEN = mail_row("Alice Example", "On screen", "9:15 AM", "Shown in the window")


def runner(lock: MemoryUiLock) -> Runner:
    return Runner(lock, FakeClock(), 20, 10)


def outlook_window(office: Desk) -> MailRig:
    rows = outlook_rows(ON_SCREEN)
    gateway = MailGateway(rows=rows, folders=[folder_row("Inbox", handle="inbox")])
    gateway.panes["row0"] = reading_pane(PaneSpec(subject="On screen"))
    gateway.tab_rows = {FocusedTab.FOCUSED: rows, FocusedTab.OTHER: []}
    gateway.folder_rows_by_name = {"Inbox": rows}
    return mail_rig(gateway, local=office.mail)


def mail_tools(office: Desk, lock: MemoryUiLock | None = None) -> MailTools:
    rig = outlook_window(office)
    settings = Settings.from_env({"OFFICE_MCP_TIMEZONE": "UTC"})
    return MailTools(
        runner(lock or MemoryUiLock()), Lazy(lambda: rig.mail), Owner("Jane Doe"), settings
    )


@pytest.fixture
def office(tmp_path: Path) -> Desk:
    return desk(
        tmp_path,
        Mail(11, "Budget", riyadh(16), body="<p>The atlas numbers</p>"),
        Mail(12, "Question", riyadh(12), folder=SENT, sender="Jane Example"),
    )


def test_list_read_and_search_answer_without_the_screen(office: Desk) -> None:
    lock = MemoryUiLock()
    tools = mail_tools(office, lock)

    listed = tools.outlook_conversations()
    email = tools.outlook_read(listed["results"][0]["key"])
    found = tools.outlook_search("atlas")

    assert [page["source"] for page in (listed, email, found)] == ["outlook_store"] * 3
    assert email["body"] == "The atlas numbers"
    assert found["results"][0]["key"] == listed["results"][0]["key"]
    assert "full=true" in found["searched"]
    assert lock.acquired == 0


def test_the_window_answers_when_it_was_asked_for(office: Desk) -> None:
    tools = mail_tools(office)
    key = tools.outlook_conversations()["results"][0]["key"]

    full = tools.outlook_search("atlas", full=True)

    assert (full["source"], full["searched"]) == ("outlook_window", "Outlook's own search")
    assert tools.outlook_conversations(filter="flagged")["source"] == "outlook_store"
    assert key


def test_the_window_answers_right_after_a_change(office: Desk) -> None:
    tools = mail_tools(office)
    office.settling.stamp.mark()

    listed = tools.outlook_conversations()

    assert listed["source"] == "outlook_window"
    assert "On screen" in listed["results"][0]["title"]


def test_the_window_searches_when_the_store_finds_nothing(office: Desk) -> None:
    assert mail_tools(office).outlook_search("unheard of")["source"] == "outlook_window"


def test_needs_reply_and_follow_ups_use_the_store(office: Desk) -> None:
    tools = mail_tools(office)

    waiting = tools.outlook_needs_reply(days=365)
    sent = tools.outlook_follow_ups(min_days=1, max_days=365)

    assert (waiting["source"], sent["source"]) == ("outlook_store", "outlook_store")


def calendar_tools(folder: Path, lock: MemoryUiLock) -> CalendarTools:
    nine = datetime(TODAY.year, TODAY.month, TODAY.day, 6, tzinfo=UTC)
    local = local_calendar(folder, Booking(1, "Budget", nine, notes="<p>Bring it</p>", response=3))
    rig = calendar_rig(CalendarDesk([DeskEvent("On screen", TODAY)]))
    return CalendarTools(
        runner(lock), Lazy(lambda: rig.service), Owner("Jane Doe"), local=lambda: local
    )


def test_the_calendar_answers_without_the_screen(tmp_path: Path) -> None:
    lock = MemoryUiLock()
    tools = calendar_tools(tmp_path, lock)

    listed = tools.calendar_events(start=TODAY.isoformat())
    details = tools.calendar_event(listed["events"][0]["id"])

    assert (listed["source"], details["source"]) == ("outlook_store", "outlook_store")
    assert (listed["events"][0]["subject"], details["notes"]) == ("Budget", "Bring it")
    assert lock.acquired == 0


def test_teams_answers_a_refresh(tmp_path: Path) -> None:
    tools = calendar_tools(tmp_path, MemoryUiLock())

    listed = tools.calendar_events(start=TODAY.isoformat(), refresh=True)

    assert listed["source"] == "teams_window"
    assert [event["subject"] for event in listed["events"]] == ["On screen"]


@pytest.mark.parametrize(("raw", "on"), [("true", True), ("false", False), ("", False)])
def test_the_local_store_is_off_unless_it_is_switched_on(raw: str, on: bool) -> None:
    settings = Settings.from_env({"OFFICE_MCP_LOCAL_STORE": raw})

    assert settings.local_store == (OUTLOOK_STORE.expanduser() if on else None)
