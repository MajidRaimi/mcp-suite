from __future__ import annotations

from dataclasses import replace
from datetime import UTC

import pytest
from fakes.drivers import fake_runtime, teams_rig
from fakes.teams_gateway import FakeTeamsGateway
from fakes.trees import chat_row, message, teams_window

from office_mcp.features.teams.chats.models import Chat
from office_mcp.features.teams.loading import FILL_WAIT, UNSURE_QUIET_SECONDS, Compared
from office_mcp.features.teams.messages.newest import (
    MESSAGES_QUIET,
    NO_PREVIEW_QUIET_SECONDS,
    SHORT_QUIET_SECONDS,
    clock_of,
    is_listed_text,
    is_listed_time,
    quiet_for_newest,
)
from office_mcp.features.teams.reading.factory import build_teams_reading
from office_mcp.shared.node import Node

OLDER = "1792400000000"
NEWEST = "1792400400000"
SENT = "2026-10-19T09:00:00+00:00"
CHAT = Chat(
    thread_id="19:bob@unq.gbl.spaces",
    name="Bob Sample",
    kind="chat",
    section="Chats",
    unread=False,
    muted=False,
    presence="Available",
    preview="see you at the office",
    last_sender="Bob Sample",
    from_me=False,
    time_label="10/19",
    last_active="2026-10-19",
)


def pane(*messages: tuple[str, str]) -> Node:
    kids = [node for key, text in messages for node in message(key, "Bob Sample", text, "9:00 AM")]
    return teams_window("Chat | Bob Sample", [], kids)


def quiet(root: Node, limit: int | None, chat: Chat = CHAT) -> float:
    return quiet_for_newest(limit, chat, UTC)(root, Compared.UNKNOWN)


def test_enough_messages_up_to_the_listed_one_need_no_more_waiting() -> None:
    root = pane((OLDER, "hello"), (NEWEST, "See you at the office tomorrow"))

    assert quiet(root, 2) == 0


def test_enough_messages_without_the_listed_text_are_watched_for_a_moment() -> None:
    root = pane((OLDER, "hello"), (NEWEST, "a picture"))

    assert quiet(root, 2) == SHORT_QUIET_SECONDS


@pytest.mark.parametrize("limit", [3, None])
def test_fewer_messages_than_asked_are_awaited(limit: int | None) -> None:
    root = pane((OLDER, "hello"), (NEWEST, "See you at the office"))

    assert quiet(root, limit) == MESSAGES_QUIET[Compared.UNKNOWN]


def test_a_newest_message_of_another_day_is_not_the_listed_one() -> None:
    root = pane((OLDER, "hello"), (NEWEST, "See you at the office"))

    assert quiet(root, 2, replace(CHAT, last_active="2026-10-20")) == UNSURE_QUIET_SECONDS


def test_an_empty_pane_waits_less_when_the_list_shows_no_message_either() -> None:
    assert quiet(pane(), 5) == FILL_WAIT
    assert quiet(pane(), 5, replace(CHAT, preview="")) == NO_PREVIEW_QUIET_SECONDS


@pytest.mark.parametrize(
    ("label", "listed"),
    [("10/19", True), ("9:00 AM", True), ("09:00", True), ("9:01 AM", False), ("9:00 PM", False)],
)
def test_the_listed_time_must_fit_the_message(label: str, listed: bool) -> None:
    assert is_listed_time(SENT, replace(CHAT, time_label=label)) is listed


def test_a_message_without_a_time_is_never_the_listed_one() -> None:
    assert is_listed_time("", CHAT) is False


@pytest.mark.parametrize(
    ("chat", "text", "listed"),
    [
        (CHAT, "See you at the office", True),
        (CHAT, "Good morning, see you at the office", False),
        (replace(CHAT, preview=""), "anything", False),
        (replace(CHAT, preview="You: on my way", from_me=True), "On my way", True),
        (replace(CHAT, preview="Omar: numbers…", kind="group"), "Numbers are in", True),
        (replace(CHAT, preview="note: call back"), "Note: call back", True),
    ],
)
def test_the_listed_text_is_compared_without_its_sender(
    chat: Chat, text: str, listed: bool
) -> None:
    assert is_listed_text(text, chat) is listed


@pytest.mark.parametrize(
    ("label", "clock"),
    [("12:05 AM", (0, 5)), ("12:05 p.m.", (12, 5)), ("4:09 PM", (16, 9)), ("Monday", None)],
)
def test_clock_labels_are_read_in_both_styles(label: str, clock: tuple[int, int] | None) -> None:
    assert clock_of(label) == clock


@pytest.mark.parametrize(
    ("text", "label", "behind"),
    [("URGENT call me", "4:09 PM", True), ("old text", "", False)],
)
def test_a_chat_that_lags_behind_its_list_says_so(text: str, label: str, behind: bool) -> None:
    thread = "19:bob@unq.gbl.spaces"
    screen = teams_window(
        "Chat | Bob Sample",
        [chat_row(thread, "Bob Sample", text, label)],
        message("1790000060000", "Bob Sample", "old text", "x"),
        thread=thread,
    )
    reading = build_teams_reading(fake_runtime(), teams_rig(FakeTeamsGateway([screen])).driver)

    found = reading.read("Bob Sample", 1, 0, keep_unread=False)

    assert any("newest message may be missing" in note for note in found.notes) is behind
