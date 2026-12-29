from __future__ import annotations

from contextlib import suppress
from typing import Protocol

from office_mcp.features.calendar.forms import PageCloser, event_page
from office_mcp.features.calendar.grid import area_owner, calendar_area
from office_mcp.features.calendar.layout import WindowNudge
from office_mcp.features.calendar.nudge import TextNudge
from office_mcp.features.calendar.parse import parse_event_title
from office_mcp.features.calendar.peek import find_peek
from office_mcp.features.teams.gateway import TeamsGateway
from office_mcp.shared.ax import AxApp
from office_mcp.shared.drafts import written_exactly
from office_mcp.shared.errors import ForbiddenActionError, MenuStuckError, OfficeError
from office_mcp.shared.events import Key, Shortcut
from office_mcp.shared.menus import is_forbidden
from office_mcp.shared.node import Node
from office_mcp.shared.text import normalize
from office_mcp.shared.waiting import Waiter

ESCAPE = Shortcut(Key.ESCAPE)
CLOSE_WAIT = 2.0
TEXT_WAIT = 3.0
TABLE_COLUMN = "AXColumn"
LINK_TARGET = "AXURL"
FOCUS_ROLES = frozenset({"AXButton", "AXCheckBox", "AXTextArea", "AXLink"})
NEVER_PRESSED = frozenset(
    {
        "join",
        "chat",
        "chat with participants",
        "meet now",
        "join with an id",
        "start an instant teams meeting.",
        "start an instant teams meeting",
        "create a new event.",
        "create a new event",
    }
)


class TextPort(Protocol):
    def read(self, element: object, placeholder: str = "") -> str: ...

    def set_value(self, element: object, text: str) -> None: ...


def refuse_unsafe(node: Node) -> None:
    label = node.label()
    if parse_event_title(label) is not None:
        return
    if normalize(label) in NEVER_PRESSED or is_forbidden((label,)):
        raise ForbiddenActionError(f"office-mcp never presses {label[:60]!r} in the Teams calendar")


def repeats_table_rows(node: Node) -> bool:
    return node.role == TABLE_COLUMN


class CalendarAreaReader:
    def __init__(self, app: AxApp) -> None:
        self._app = app
        self._area: object | None = None

    def remember(self, area: Node) -> None:
        self._area = area.handle

    def read(self) -> Node | None:
        if self._area is None:
            return None
        if area_owner(self._app.text(self._area, "AXTitle")) is None:
            self._area = None
            return None
        page = self._app.snapshot(self._area, prune=repeats_table_rows)
        return page if page.children else None

    def link_target(self, element: object) -> str:
        found = self._app.attribute(element, LINK_TARGET)
        return "" if found is None else str(found)


class AxCalendar:
    def __init__(
        self,
        teams: TeamsGateway,
        text: TextPort,
        waiter: Waiter,
        pages: CalendarAreaReader | None = None,
        window: WindowNudge | None = None,
        nudge: TextNudge | None = None,
    ) -> None:
        self._teams = teams
        self._text = text
        self._waiter = waiter
        self._pages = pages
        self._window = window
        self._nudge = nudge
        self._closer = PageCloser(self, waiter)

    def snapshot(self) -> Node:
        page = self._pages.read() if self._pages is not None else None
        if page is not None:
            return page
        root = self._teams.snapshot()
        area = calendar_area(root)
        if area is None:
            return root
        if self._pages is not None:
            self._pages.remember(area)
        return area

    def focus(self, node: Node) -> None:
        self._teams.focus(node)

    def press_key(self, shortcut: Shortcut) -> None:
        self._teams.press_key(shortcut)

    def scroll_into_view(self, node: Node) -> None:
        self._teams.scroll_into_view(node)

    def link_target(self, node: Node) -> str:
        if self._pages is None:
            return ""
        return self._pages.link_target(self._teams.element(node))

    def close_page(self) -> bool:
        return self._closer.close()

    def unfold_toolbar(self) -> bool:
        if self._window is None:
            return False
        return self._window.nudge(self._teams.element(self.snapshot()))

    def press(self, node: Node) -> None:
        refuse_unsafe(node)
        self._teams.press(node)

    def close_popups(self) -> int:
        if event_page(self.snapshot()) is not None:
            return 0
        closed = self._teams.close_popups()
        peek = find_peek(self.snapshot())
        if peek is None:
            return closed
        self._escape(peek)
        if self._waiter.until(self._peek_gone, CLOSE_WAIT) is None:
            raise MenuStuckError("the Teams event card did not close")
        return closed + 1

    def write_text(self, node: Node, text: str) -> None:
        box = self._teams.element(node)
        self._text.set_value(box, text)
        self._await_text(box, text)
        if self._nudge is not None:
            self._nudge.touch(box)
            self._await_text(box, text)

    def _await_text(self, box: object, text: str) -> None:
        self._waiter.until(lambda: written_exactly(text, self._text.read(box)), TEXT_WAIT)

    def read_text(self, node: Node, placeholder: str) -> str:
        return self._text.read(self._teams.element(node), placeholder)

    def clear_text(self, node: Node, inserted: str, placeholder: str) -> bool:
        if not written_exactly(inserted, self.read_text(node, placeholder)):
            return False
        self._text.set_value(self._teams.element(node), "")
        emptied = self._waiter.until(
            lambda: not self.read_text(node, placeholder).strip(), TEXT_WAIT
        )
        return emptied is True

    def _escape(self, peek: Node) -> None:
        target = peek.find(lambda node: node is not peek and node.role in FOCUS_ROLES) or peek
        with suppress(OfficeError):
            self._teams.focus(target)
        self._teams.press_key(ESCAPE)

    def _peek_gone(self) -> bool:
        return find_peek(self.snapshot()) is None
