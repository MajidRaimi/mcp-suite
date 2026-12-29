from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass, replace

from office_mcp.features.teams.gateway import TeamsGateway
from office_mcp.features.teams.header import (
    chat_header,
    header_names,
    header_names_another,
    open_thread_id,
)
from office_mcp.features.teams.looks import grafted
from office_mcp.features.teams.ready import RENEWAL_GRACE
from office_mcp.shared.node import Node
from office_mcp.shared.waiting import Waiter

SECOND_LOOK_AFTER = 1.0
TURN_WAIT = 0.6
TURN_POLL = 0.03


def already_fresh() -> None:
    return None


@dataclass(frozen=True)
class ThreadIdentity:
    gateway: TeamsGateway
    waiter: Waiter
    renew: Callable[[], None] = already_fresh

    def confirm(
        self,
        thread_id: str,
        name: str,
        shown: Callable[[Node], str | None] = open_thread_id,
    ) -> Node | None:
        root = self._renewed()
        if shown(root) == thread_id and header_names(root, name):
            return root
        self.waiter.sleep(SECOND_LOOK_AFTER)
        root = self._renewed()
        if shown(root) != thread_id or header_names_another(root, thread_id, name):
            return None
        return root

    def confirm_switch(self, root: Node, thread_id: str, name: str) -> Node | None:
        header = chat_header(root)
        if header is None:
            return None
        turned = self._turned(header, thread_id)
        if turned is None:
            self.renew()
            turned = self._turned(header, thread_id)
        if turned is None or header_names_another(turned, thread_id, name):
            return None
        return grafted(root, header, turned)

    def _turned(self, header: Node, thread_id: str) -> Node | None:
        def now() -> Node | None:
            fresh = self.gateway.look(header)
            return fresh if open_thread_id(fresh) == thread_id else None

        return replace(self.waiter, poll=TURN_POLL).until(now, TURN_WAIT)

    def _renewed(self) -> Node:
        self.renew()
        self.waiter.sleep(RENEWAL_GRACE)
        return self.gateway.snapshot()
