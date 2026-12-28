from __future__ import annotations

from collections.abc import Callable

from office_mcp.features.calendar.compose.gateway import FormGateway
from office_mcp.shared.events import Key, Shortcut
from office_mcp.shared.node import Node

NUDGE = " "


def write_noticed(
    gateway: FormGateway,
    field: Node,
    text: str,
    require_shown: Callable[[], None],
    require_set: Callable[[], None] | None = None,
) -> None:
    gateway.set_text(field, text)
    (require_set or require_shown)()
    gateway.type_in(field, NUDGE)
    gateway.press_in(field, Shortcut(Key.DELETE))
    require_shown()
