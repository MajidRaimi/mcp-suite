from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass, field, replace
from enum import Enum, auto

from office_mcp.features.teams.gateway import TeamsGateway
from office_mcp.features.teams.header import chat_header, header_name
from office_mcp.features.teams.messages.parse import message_pane, shown_message_ids
from office_mcp.shared.errors import UiTimeoutError
from office_mcp.shared.node import Node
from office_mcp.shared.waiting import Waiter

FILL_WAIT = 5.0
UNSURE_QUIET_SECONDS = 1.0
COUNT_POLL = 0.05
SWITCH_WAIT = 1.5
SWITCH_POLL = 0.03
PANE_GONE = "Teams left the messages while they were loading, so nothing was read; try again"


class Compared(Enum):
    UNKNOWN = auto()
    LESS_THAN_BEFORE = auto()
    ALL_SEEN_BEFORE = auto()


QuietNeeded = Callable[[Node, Compared], float]
ChildCount = Callable[[Node], int]


def unsure_quiet(pane: Node, _compared: Compared) -> float:
    return UNSURE_QUIET_SECONDS if shown_message_ids(pane) else FILL_WAIT


@dataclass(frozen=True)
class PaneLoading:
    gateway: TeamsGateway
    waiter: Waiter
    count_children: ChildCount
    _seen: dict[str, frozenset[str]] = field(default_factory=dict)

    def await_switch(self, before: Node) -> None:
        header = chat_header(before)
        if header is None:
            return
        shown = (header.dom_id, header_name(header))
        keen = replace(self.waiter, poll=SWITCH_POLL)
        keen.until(lambda: self._header_now(header) != shown, SWITCH_WAIT)

    def filled(
        self,
        place: str,
        pane: Node,
        stale: frozenset[str],
        quiet_needed: QuietNeeded = unsure_quiet,
    ) -> Node:
        deadline = self.waiter.clock() + FILL_WAIT
        shown = pane
        while True:
            compared = self._compared(place, shown)
            fresh = stale.isdisjoint(shown_message_ids(shown))
            needed = quiet_needed(shown, compared) if fresh else FILL_WAIT
            if needed <= 0:
                return shown
            left = max(0.0, deadline - self.waiter.clock())
            changed = self._changes_within(shown, min(needed, left))
            shown = self._pane_now(shown, deadline)
            if changed and self.waiter.clock() < deadline:
                continue
            if not changed and needed <= left:
                self._remember(place, shown, compared)
            return shown

    def _compared(self, place: str, pane: Node) -> Compared:
        before = self._seen.get(place)
        if not before:
            return Compared.UNKNOWN
        shown = frozenset(shown_message_ids(pane))
        if before <= shown:
            return Compared.ALL_SEEN_BEFORE
        return Compared.LESS_THAN_BEFORE if shown < before else Compared.UNKNOWN

    def _remember(self, place: str, pane: Node, compared: Compared) -> None:
        if compared is Compared.LESS_THAN_BEFORE:
            del self._seen[place]
            return
        self._seen[place] = frozenset(shown_message_ids(pane))

    def _changes_within(self, pane: Node, seconds: float) -> bool:
        keen = replace(self.waiter, poll=COUNT_POLL)
        count = len(pane.children)
        return bool(keen.until(lambda: self.count_children(pane) != count, seconds))

    def _header_now(self, header: Node) -> tuple[str, str]:
        now = self.gateway.look(header)
        return now.dom_id, header_name(now)

    def _pane_now(self, pane: Node, deadline: float) -> Node:
        shown = message_pane(self.gateway.look(pane)) or message_pane(self.gateway.snapshot())
        if shown is not None:
            return shown
        left = max(0.0, deadline - self.waiter.clock())
        return self.waiter.require(
            lambda: message_pane(self.gateway.snapshot()),
            lambda: UiTimeoutError(PANE_GONE),
            left,
        )
