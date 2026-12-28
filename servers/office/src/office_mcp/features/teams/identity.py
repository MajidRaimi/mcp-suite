from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass

from office_mcp.features.teams.gateway import TeamsGateway
from office_mcp.features.teams.header import header_names, header_names_another, open_thread_id
from office_mcp.shared.node import Node
from office_mcp.shared.waiting import Waiter

SECOND_LOOK_AFTER = 1.0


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

    def _renewed(self) -> Node:
        self.renew()
        return self.gateway.snapshot()
