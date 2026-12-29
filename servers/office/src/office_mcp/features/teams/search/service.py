from __future__ import annotations

from collections.abc import Callable
from contextlib import suppress
from dataclasses import replace
from datetime import date
from itertools import count

from office_mcp.features.teams.gateway import TeamsGateway
from office_mcp.features.teams.patience import Patience
from office_mcp.features.teams.reading.view import ReadScope
from office_mcp.features.teams.search.models import Match, SearchAnswer
from office_mcp.features.teams.search.parse import (
    NOTHING,
    answers_typed_text,
    fits,
    parse_results,
    search_input,
    search_popup,
    shown_labels,
)
from office_mcp.shared.errors import (
    ElementNotFoundError,
    OfficeError,
    TargetError,
    UiTimeoutError,
)
from office_mcp.shared.events import Key, Shortcut
from office_mcp.shared.node import Node
from office_mcp.shared.waiting import Waiter

MIN_QUERY = 2
MAX_QUERY = 200
RESULT_WAIT = 5.0
EMPTY_WAIT = 1.5
STABLE_LOOKS = 3
ANSWER_POLL = 0.1
FOOTER_WAIT = 0.8
FOUND_QUIET = 0.3
NOTHING_FOUND_QUIET = 1.0
ESCAPE = Shortcut(Key.ESCAPE)
CLEAR_ESCAPES = 2
NO_BOX = "the Teams search box was not found"
NO_ANSWER = "Teams did not show its search suggestions in time"
UNRELATED = (
    "Teams suggested only entries that do not contain the search text, so they were left out; "
    "try other words"
)
UNMATCHED = (
    "none of these people and group chats contains the search text; Teams may have found them by "
    "address or another spelling, or may only suggest recent contacts, so check who it is first"
)
CLEAR_SEARCH = "clear the Teams search box"


def checked_query(query: str) -> str:
    cleaned = " ".join(query.split())
    if not MIN_QUERY <= len(cleaned) <= MAX_QUERY:
        raise TargetError(f"the search text must be {MIN_QUERY} to {MAX_QUERY} characters long")
    return cleaned


class SearchReader:
    def __init__(self, gateway: TeamsGateway, waiter: Waiter, today: Callable[[], date]) -> None:
        self._gateway = gateway
        self._waiter = waiter
        self._today = today
        self._keen = replace(waiter, poll=ANSWER_POLL)
        self._patience = Patience(gateway, waiter)

    def search(self, scope: ReadScope, query: str) -> SearchAnswer:
        text = checked_query(query)
        self._patience.find(search_input, lambda: ElementNotFoundError(NO_BOX))
        scope.cleanup.push(CLEAR_SEARCH, self._clear)
        opened = self._with_footer(self._ask(text))
        if fits(opened, text) or answers_typed_text(opened):
            return self._answer(opened, text)
        earlier = self._empty_box_list(opened)
        return self._answer(self._ask_again(opened, text), text, earlier)

    def _answer(self, opened: Node, text: str, earlier: frozenset[str] = NOTHING) -> SearchAnswer:
        root = self._settled(opened, earlier)
        results = tuple(parse_results(root, self._today(), text, earlier))
        if any(result.match is not Match.NONE for result in results):
            return SearchAnswer(results)
        if results:
            return SearchAnswer(results, (UNMATCHED,))
        return SearchAnswer((), (UNRELATED,) if shown_labels(root) else ())

    def _with_footer(self, opened: Node) -> Node:
        if answers_typed_text(opened):
            return opened
        return self._keen.until(lambda: self._footer_now(opened), FOOTER_WAIT) or opened

    def _footer_now(self, opened: Node) -> Node | None:
        shown = self._popup_now(opened)
        return shown if answers_typed_text(shown) else None

    def _settled(self, opened: Node, earlier: frozenset[str]) -> Node:
        if answers_typed_text(opened):
            return self._steady(opened)
        return self._stable(opened, earlier)

    def _steady(self, opened: Node) -> Node:
        deadline = self._waiter.clock() + RESULT_WAIT
        latest = opened
        while self._waiter.clock() < deadline:
            changed = self._changed_popup(latest)
            if changed is None:
                break
            latest = changed
        return latest

    def _changed_popup(self, latest: Node) -> Node | None:
        labels = shown_labels(latest)

        def changed() -> Node | None:
            shown = self._popup_now(latest)
            return shown if shown_labels(shown) != labels else None

        return self._keen.until(changed, FOUND_QUIET if labels else NOTHING_FOUND_QUIET)

    def _stable(self, opened: Node, earlier: frozenset[str]) -> Node:
        latest = [opened]
        looks = count(1)

        def sample() -> int:
            if next(looks) > 1:
                latest[:] = [self._popup_now(latest[0])]
            return len(shown_labels(latest[0]) - earlier)

        self._waiter.settle(sample, 1, STABLE_LOOKS, RESULT_WAIT)
        return latest[0]

    def _popup_now(self, seen: Node) -> Node:
        popup = search_popup(seen)
        shown = self._gateway.look(popup) if popup is not None else None
        if shown is not None and search_popup(shown) is not None:
            return shown
        return self._gateway.snapshot()

    def _empty_box_list(self, opened: Node) -> frozenset[str]:
        box = search_input(opened)
        if box is None:
            raise ElementNotFoundError(NO_BOX)
        labels = shown_labels(opened)
        self._gateway.set_value(box, "")
        changed = self._waiter.until(lambda: self._labels_after(opened, labels), EMPTY_WAIT)
        return (changed or labels) | shown_labels(self._popup_now(opened))

    def _labels_after(self, opened: Node, labels: frozenset[str]) -> frozenset[str] | None:
        shown = shown_labels(self._popup_now(opened))
        return shown if shown and shown != labels else None

    def _ask_again(self, opened: Node, text: str) -> Node:
        box = search_input(opened)
        if box is None:
            return self._ask(text)
        self._gateway.set_value(box, text)
        shown = self._popup_now(opened)
        held = self._gateway.look(box).value == text and search_popup(shown) is not None
        return shown if held else self._ask(text)

    def _ask(self, text: str) -> Node:
        return self._patience.reach(
            lambda root: self._type(root, text),
            lambda root: root if answered(root, text) else None,
            lambda: UiTimeoutError(NO_ANSWER),
        )

    def _type(self, root: Node, text: str) -> None:
        box = search_input(root)
        if box is None:
            raise ElementNotFoundError(NO_BOX)
        with suppress(OfficeError):
            self._gateway.focus(box)
        if box.value:
            self._gateway.set_value(box, "")
        self._gateway.set_value(box, text)

    def _clear(self) -> None:
        box = search_input(self._gateway.snapshot())
        if box is None:
            raise ElementNotFoundError(NO_BOX)
        self._gateway.set_value(box, "")
        for _ in range(CLEAR_ESCAPES):
            self._gateway.press_key(ESCAPE)


def answered(root: Node, text: str) -> bool:
    box = search_input(root)
    return box is not None and box.value == text and search_popup(root) is not None
