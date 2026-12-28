from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass, field, replace

import pytest
from fakes.ax_backend import FakeElement, element
from fakes.events import RecordingEvents
from fakes.pasteboard import FakePasteboard
from fakes.teams_gateway import FakeTeamsGateway
from fakes.trees import AppRig, app_rig, window

from office_mcp.features.calendar.compose.ax import COPY_MARK, AxFormGateway
from office_mcp.features.calendar.compose.editor import SAVE_LABELS, SEND_LABELS
from office_mcp.shared.errors import ElementNotFoundError, ForbiddenActionError, TextEntryError
from office_mcp.shared.events import Key, Shortcut
from office_mcp.shared.node import Node
from office_mcp.shared.pasteboard import PLAIN_TEXT_TYPE
from office_mcp.shared.text_input import TextWriter

ADDRESS = "alice@example.com"
COPIED = f'"Alice Example" <{ADDRESS}>'


@dataclass
class RecordingTypist:
    typed: list[str] = field(default_factory=list)
    after: Callable[[str], None] | None = None

    def type_character(self, pid: int, character: str) -> None:
        self.typed.append(character)
        if self.after is not None:
            self.after("".join(self.typed))


class CopyingEvents(RecordingEvents):
    def __init__(self, board: FakePasteboard, copies: str) -> None:
        super().__init__()
        self.board = board
        self.copies = copies

    def press(self, pid: int, shortcut: Shortcut) -> None:
        super().press(pid, shortcut)
        if shortcut.key is Key.C and self.copies:
            self.board.items = [{PLAIN_TEXT_TYPE: self.copies.encode()}]


@dataclass
class Desk:
    rig: AppRig
    gateway: AxFormGateway
    typist: RecordingTypist
    events: CopyingEvents
    board: FakePasteboard
    box: FakeElement
    other: FakeElement
    teams: FakeTeamsGateway
    page: FakeElement


def desk(copies: str = "") -> Desk:
    box = element("AXTextArea", AXTitle="Invite required attendees", AXValue="")
    other = element("AXTextArea", AXTitle="Event body", AXValue="")
    page = element("AXWebArea", box, other, AXTitle="Calendar - Alex Example - Outlook")
    main = window("Calendar | Microsoft Teams", page)
    rig = app_rig(main)
    board = FakePasteboard([{PLAIN_TEXT_TYPE: b"kept by the owner"}])
    events = CopyingEvents(board, copies)
    typist = RecordingTypist()
    area = Node(role="AXWebArea", title="Calendar - Alex Example - Outlook", handle=page)
    teams = FakeTeamsGateway([Node(role="AXWindow", children=(area,), handle=main)])
    text = TextWriter(rig.app, events, board, rig.app.waiter)
    gateway = AxFormGateway(rig.app, teams, text, events, typist, board, rig.app.waiter)
    return Desk(rig, gateway, typist, events, board, box, other, teams, page)


def node_for(handle: FakeElement, role: str = "AXTextArea", title: str = "") -> Node:
    return Node(role=role, title=title, handle=handle)


def test_text_is_typed_only_while_the_box_keeps_focus() -> None:
    built = desk()

    def steal(typed: str) -> None:
        if typed == "ali":
            built.rig.backend.set(built.other, "AXFocused", True)

    built.typist.after = steal

    with pytest.raises(TextEntryError, match="lost keyboard focus"):
        built.gateway.type_in(node_for(built.box), ADDRESS)

    assert "".join(built.typist.typed) == "ali"


def test_text_is_typed_completely_when_focus_stays() -> None:
    built = desk()

    built.gateway.type_in(node_for(built.box), ADDRESS)

    assert "".join(built.typist.typed) == ADDRESS


def test_nothing_is_typed_when_the_box_never_takes_focus() -> None:
    built = desk()
    built.box.on_set["AXFocused"] = lambda _value: None

    with pytest.raises(TextEntryError):
        built.gateway.type_in(node_for(built.box), ADDRESS)

    assert built.typist.typed == []
    assert built.events.presses == []


def test_focus_that_the_grid_takes_away_is_asked_for_again_without_a_long_wait() -> None:
    built = desk()
    root = built.rig.backend.application(built.rig.app.require_pid())
    assert isinstance(root, FakeElement)
    asked: list[object] = []

    def late(value: object) -> None:
        asked.append(value)
        if len(asked) >= 3:
            root.attributes["AXFocusedUIElement"] = built.box

    built.box.on_set["AXFocused"] = late
    clock = built.rig.app.waiter.clock
    started = clock()

    built.gateway.press_in(node_for(built.box), Shortcut(Key.RETURN))

    assert clock() - started < 1.5
    assert built.events.presses != []


def test_escape_goes_through_the_check_of_the_main_window() -> None:
    built = desk()
    built.box.on_set["AXFocused"] = lambda _value: None

    built.gateway.escape(node_for(built.box))

    assert built.events.presses == []
    assert built.teams.keys == [Shortcut(Key.ESCAPE)]


def test_return_is_never_pressed_without_focus() -> None:
    built = desk()
    built.box.on_set["AXFocused"] = lambda _value: None

    with pytest.raises(TextEntryError):
        built.gateway.press_in(node_for(built.box), Shortcut(Key.RETURN))

    assert built.events.presses == []


def test_attendees_are_copied_and_the_clipboard_is_given_back() -> None:
    built = desk(COPIED)

    assert built.gateway.copy_all(node_for(built.box)) == COPIED
    assert built.board.text() == "kept by the owner"
    assert COPY_MARK in built.board.writes


def test_copy_that_brings_nothing_is_empty_and_never_the_old_clipboard() -> None:
    built = desk()

    assert built.gateway.copy_all(node_for(built.box)) == ""
    assert built.board.text() == "kept by the owner"


@pytest.mark.parametrize(
    "label",
    [
        "Send",
        "Save",
        "Save as draft",
        "Cancel",
        "Delete",
        "Accept",
        "Decline",
        "Join",
        "Meet now",
        "Send update",
    ],
)
def test_dangerous_buttons_are_never_pressed_on_the_way(label: str) -> None:
    built = desk()
    target = element("AXButton", AXTitle=label)

    with pytest.raises(ForbiddenActionError):
        built.gateway.press(node_for(target, "AXButton", label))

    assert built.rig.backend.performed == []


@pytest.mark.parametrize("label", ["Save as draft", "Send later", "Delete", "Save"])
def test_final_press_takes_only_the_expected_button(label: str) -> None:
    built = desk()
    target = element("AXButton", AXTitle=label)

    with pytest.raises(ForbiddenActionError):
        built.gateway.commit(node_for(target, "AXButton", label), SEND_LABELS)

    assert built.rig.backend.performed == []


def test_final_press_presses_once() -> None:
    built = desk()
    target = element("AXButton", AXTitle="Save")

    built.gateway.commit(node_for(target, "AXButton", "Save"), SAVE_LABELS)

    assert built.rig.backend.performed == [(target, "AXPress")]


def test_tentative_is_a_show_as_choice_but_never_an_answer() -> None:
    built = desk()
    choice = element("AXMenuItem", AXTitle="Tentative")

    built.gateway.press(node_for(choice, "AXMenuItem", "Tentative"))
    with pytest.raises(ForbiddenActionError):
        built.gateway.press(node_for(choice, "AXButton", "Tentative"))

    assert built.rig.backend.performed == [(choice, "AXPress")]


def test_the_show_as_menu_of_a_tentative_event_can_be_opened() -> None:
    built = desk()
    popup = element("AXPopUpButton", AXTitle="Tentative")

    built.gateway.press(node_for(popup, "AXPopUpButton", "Tentative"))

    assert built.rig.backend.performed == [(popup, "AXPress")]


def test_only_the_calendar_page_is_read_after_it_was_found_once() -> None:
    built = desk()

    built.gateway.page()
    before = built.teams.snapshots
    page = built.gateway.page()

    assert built.teams.snapshots == before
    assert page.handle is built.page
    assert len(page.children) == 2


def test_page_that_is_gone_is_an_error() -> None:
    built = desk()
    built.gateway.page()
    built.page.attributes["AXTitle"] = "Sign in to your account"
    built.teams.show(Node(role="AXWindow"))

    with pytest.raises(ElementNotFoundError):
        built.gateway.page()


def test_node_without_a_handle_is_never_acted_on() -> None:
    built = desk()

    with pytest.raises(ElementNotFoundError):
        built.gateway.press(replace(node_for(built.box), handle=None))
