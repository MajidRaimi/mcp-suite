from __future__ import annotations

from dataclasses import replace

import pytest
from fakes.ax_backend import FakeElement, element
from fakes.clock import fake_waiter
from fakes.drivers import teams_rig
from fakes.events import RecordingEvents
from fakes.teams_gateway import FakeTeamsGateway
from fakes.trees import ACTIVITY_APP_ID, CHAT_APP_ID, app_rig, chat_row, teams_window, window

from office_mcp.features.teams.ax import AxTeams
from office_mcp.features.teams.header import open_thread_id
from office_mcp.features.teams.patience import Patience
from office_mcp.features.teams.rail import TeamsApp, selected_app
from office_mcp.shared.ax import ENHANCED_INTERFACE, AccessMode
from office_mcp.shared.errors import (
    AccessibilityModeError,
    AxActionError,
    CleanupError,
    MenuStuckError,
    UiTimeoutError,
)
from office_mcp.shared.events import Key, Shortcut
from office_mcp.shared.node import Node
from office_mcp.shared.scope import ScopeOptions

BOB = "19:bob@unq.gbl.spaces"
ROWS = [chat_row(BOB, "Bob Sample", "ok", "10/19")]
RESTORING = ScopeOptions(foreground=False, restore_view=True)
QUIET = ScopeOptions(foreground=False, restore_view=False)
LOADING = Node(role="AXWindow", title="Microsoft Teams")
CHAT = teams_window("Chat | Bob Sample", ROWS, [], thread=BOB)
ACTIVITY = teams_window("Activity", [], [], selected_app=ACTIVITY_APP_ID)


def standard(title: str, *kids: FakeElement) -> FakeElement:
    return window(title, *kids, AXSubrole="AXStandardWindow")


def chat_button() -> FakeElement:
    return element("AXCheckBox", AXDOMIdentifier=CHAT_APP_ID, AXTitle="Chat", AXValue="1")


def test_the_main_window_is_read_when_a_chat_is_popped_out_in_front_of_it() -> None:
    popped_out = standard("Jane Doe", element("AXTextArea", AXDOMIdentifier="new-message-1"))
    main = standard("Chat | Bob Sample", chat_button())
    rig = app_rig(popped_out, main, mode=AccessMode.WEB)
    gateway = AxTeams(rig.app, RecordingEvents(), rig.app.waiter)

    assert gateway.snapshot().title == "Chat | Bob Sample"
    assert gateway.snapshot().title == "Chat | Bob Sample"


def test_a_popped_out_group_with_a_bar_in_its_name_is_not_the_main_window() -> None:
    popped_out = standard("Atlas | Budget", element("AXTextArea"))
    main = standard("Chat | Bob Sample", chat_button())
    rig = app_rig(popped_out, main, mode=AccessMode.WEB)

    gateway = AxTeams(rig.app, RecordingEvents(), rig.app.waiter)

    assert gateway.snapshot().title == "Chat | Bob Sample"


def test_a_key_is_pressed_only_while_the_main_window_has_the_keyboard() -> None:
    popped_out = standard("Jane Doe", element("AXTextArea", AXDOMIdentifier="new-message-1"))
    main = standard("Chat | Bob Sample", chat_button())
    rig = app_rig(popped_out, main, mode=AccessMode.WEB)
    events = RecordingEvents()
    gateway = AxTeams(rig.app, events, rig.app.waiter)
    rig.root.attributes["AXFocusedWindow"] = popped_out

    gateway.press_key(Shortcut(Key.ESCAPE))

    assert rig.root.attributes["AXFocusedWindow"] is main
    assert events.shortcuts() == [Shortcut(Key.ESCAPE)]


def test_no_key_reaches_a_popped_out_window_that_keeps_the_keyboard() -> None:
    popped_out = standard("Jane Doe", element("AXTextArea", AXDOMIdentifier="new-message-1"))
    main = standard("Chat | Bob Sample", chat_button())
    main.on_set["AXMain"] = lambda _value: None
    main.actions["AXRaise"] = lambda: None
    rig = app_rig(popped_out, main, mode=AccessMode.WEB)
    events = RecordingEvents()
    gateway = AxTeams(rig.app, events, rig.app.waiter)
    rig.root.attributes["AXFocusedWindow"] = popped_out

    with pytest.raises(MenuStuckError, match="no key was pressed"):
        gateway.press_key(Shortcut(Key.ESCAPE))

    assert events.presses == []


def test_every_scope_waits_for_the_rail_and_not_only_the_first_one() -> None:
    gateway = FakeTeamsGateway([CHAT])
    rig = teams_rig(gateway)
    with rig.driver.scope(QUIET):
        pass
    gateway.show(LOADING, LOADING, LOADING, CHAT)

    with rig.driver.scope(QUIET):
        assert gateway.snapshot() is CHAT


def test_a_rail_without_values_yet_does_not_lose_the_view_to_restore() -> None:
    early = teams_window("Chat | Bob Sample", ROWS, [], selected_app=None, thread=BOB)
    blank = replace(
        early,
        children=tuple(
            replace(kid, children=tuple(replace(item, value="") for item in kid.children))
            if kid.title == "Apps"
            else kid
            for kid in early.children
        ),
    )
    assert selected_app(blank) is None and open_thread_id(blank) == BOB
    gateway = FakeTeamsGateway([blank, blank, CHAT])
    gateway.on_press = lambda node: gateway.show(
        ACTIVITY if node.handle == "rail:Activity" else CHAT
    )

    with teams_rig(gateway).driver.scope(RESTORING) as scope:
        scope.show_app(TeamsApp.ACTIVITY)

    assert gateway.pressed == ["rail:Activity", "rail:Chat"]


def test_a_page_without_a_rail_button_is_reported_when_it_cannot_come_back() -> None:
    page = teams_window("Approvals", [], [], selected_app=None)
    gateway = FakeTeamsGateway([page])
    gateway.on_press = lambda node: gateway.show(ACTIVITY)

    with (
        pytest.raises(CleanupError, match="no button on the rail"),
        teams_rig(gateway).driver.scope(RESTORING) as scope,
    ):
        scope.show_app(TeamsApp.ACTIVITY)


def test_a_chat_opened_where_none_was_open_is_reported() -> None:
    gateway = FakeTeamsGateway([teams_window("Chat", ROWS, [])])

    with (
        pytest.raises(CleanupError, match="no chat was open before"),
        teams_rig(gateway).driver.scope(RESTORING),
    ):
        gateway.show(CHAT)


def test_enhanced_mode_that_needs_a_second_try_is_confirmed_before_reading() -> None:
    gateway = FakeTeamsGateway([CHAT])
    rig = teams_rig(gateway)
    tries: list[object] = []

    def slow(value: object) -> None:
        tries.append(value)
        rig.app.root.attributes[ENHANCED_INTERFACE] = value is True and len(tries) >= 3

    rig.app.root.on_set[ENHANCED_INTERFACE] = slow

    with rig.driver.scope(QUIET):
        assert rig.app.root.attributes[ENHANCED_INTERFACE] is True

    assert tries[:3] == [True, True, True] and tries[-1] is False


def test_enhanced_mode_that_never_applies_stops_before_any_read() -> None:
    gateway = FakeTeamsGateway([CHAT])
    rig = teams_rig(gateway)

    def refuse(_value: object) -> None:
        rig.app.root.attributes[ENHANCED_INTERFACE] = False

    rig.app.root.on_set[ENHANCED_INTERFACE] = refuse

    with pytest.raises(AccessibilityModeError), rig.driver.scope(QUIET):
        pass

    assert gateway.snapshots == 0


def test_the_rail_is_pressed_again_when_the_first_press_did_nothing() -> None:
    gateway = FakeTeamsGateway([CHAT])
    rig = teams_rig(gateway)
    presses: list[object] = []

    def press(node: Node) -> None:
        presses.append(node.handle)
        if len(presses) == 2:
            gateway.show(ACTIVITY)

    gateway.on_press = press
    with rig.driver.scope(QUIET) as scope:
        closes = gateway.close_calls
        assert scope.show_app(TeamsApp.ACTIVITY) is ACTIVITY
        assert gateway.close_calls == closes + 1

    assert presses == ["rail:Activity", "rail:Activity"]


def test_patience_reports_why_its_presses_failed() -> None:
    gateway = FakeTeamsGateway([CHAT])

    def act(_root: Node) -> None:
        raise AxActionError("AXPress failed on 'Chat' (error -25202)")

    with pytest.raises(UiTimeoutError) as caught:
        Patience(gateway, fake_waiter()).reach(act, lambda _root: None, lambda: UiTimeoutError("x"))

    assert caught.value.__notes__ == ["AXPress failed on 'Chat' (error -25202)"]
