from __future__ import annotations

from contextlib import suppress
from typing import Protocol

from office_mcp.features.calendar.grid import calendar_area, starts_with_words
from office_mcp.features.calendar.peek import find_peek, message_area
from office_mcp.shared.errors import ComposeBusyError, MenuStuckError, OfficeError
from office_mcp.shared.events import Key, Shortcut
from office_mcp.shared.node import STATIC_TEXT, Node
from office_mcp.shared.text import normalize
from office_mcp.shared.waiting import Waiter

DIALOG = "AXApplicationDialog"
ESCAPE = Shortcut(Key.ESCAPE)
FORM_FIELD_PREFIX = "EVENT_CalendarCompose_"
COMMIT_WORDS = ("save", "send")
CLOSE = "close"
DISCARD_MARK = "discard"
HEADING = "AXHeading"
TEXT_ROLES = frozenset({"AXTextField", "AXTextArea", "AXComboBox"})
BLANK = str.maketrans({"\u200b": None, "\ufffc": None, "\u00a0": " "})
PAGE_CLOSE_WAIT = 5.0
QUESTION_LEFT = "Teams now asks whether to discard them: answer that in Teams, then try again."
LEFT_UNTOUCHED = "Nothing was changed. Finish or close it in Teams, then try again."


class OpenWorkError(ComposeBusyError):
    pass


class PagePort(Protocol):
    def snapshot(self) -> Node: ...

    def press(self, node: Node) -> None: ...

    def focus(self, node: Node) -> None: ...

    def press_key(self, shortcut: Shortcut) -> None: ...


def is_dialog(node: Node) -> bool:
    return DIALOG in (node.role, node.subrole)


def open_dialog(root: Node) -> Node | None:
    area = calendar_area(root)
    return area.find(is_dialog) if area is not None else None


def form_field(page: Node, name: str) -> Node | None:
    return page.find(
        lambda node: (
            node.dom_id.startswith(FORM_FIELD_PREFIX) and node.dom_id.rsplit("_", 1)[-1] == name
        )
    )


def has_form_fields(dialog: Node) -> bool:
    return dialog.find(lambda node: node.dom_id.startswith(FORM_FIELD_PREFIX)) is not None


def event_page(root: Node) -> Node | None:
    dialog = open_dialog(root)
    return dialog if dialog is not None and has_form_fields(dialog) else None


def can_be_saved(page: Node) -> bool:
    return page.find(is_commit_button) is not None


def is_commit_button(node: Node) -> bool:
    return node.role == "AXButton" and any(starts_with_words(node, word) for word in COMMIT_WORDS)


def typed_text(form: Node) -> str:
    for node in form.walk():
        if node.role not in TEXT_ROLES:
            continue
        text = " ".join(node.value.translate(BLANK).split())
        if text and normalize(text) != normalize(node.title or node.description):
            return text
    return ""


def dialog_name(dialog: Node) -> str:
    named = dialog.title or dialog.description
    if named:
        return named
    first = dialog.find(lambda node: node.role in (HEADING, STATIC_TEXT) and bool(node.label()))
    return first.label() if first is not None else "without a title"


def unfinished_work(root: Node) -> str | None:
    dialog = open_dialog(root)
    if dialog is None:
        return unsent_reply(root)
    if not has_form_fields(dialog):
        return f"the dialog {dialog_name(dialog)[:80]!r} is open in the Teams calendar"
    if can_be_saved(dialog) and typed_text(dialog):
        return "an unsaved event form is open in the Teams calendar"
    return None


def unsent_reply(root: Node) -> str | None:
    area = calendar_area(root)
    card = find_peek(area) if area is not None else None
    message = message_area(card) if card is not None else None
    if message is None:
        return None
    text = normalize(message.value.translate(BLANK))
    if not text or text == normalize(message.label()):
        return None
    return "an event card with a typed reply is open in the Teams calendar"


def is_plain_dialog(dialog: Node) -> bool:
    asks_to_discard = DISCARD_MARK in normalize(dialog_name(dialog))
    return not has_form_fields(dialog) and not asks_to_discard


def typed_work(root: Node) -> str | None:
    dialog = open_dialog(root)
    if dialog is not None and is_plain_dialog(dialog):
        return None
    return unfinished_work(root)


def refuse_unfinished_work(root: Node) -> None:
    refuse_open_work(unfinished_work(root))


def refuse_typed_work(root: Node) -> None:
    refuse_open_work(typed_work(root))


def refuse_open_work(found: str | None) -> None:
    if found is not None:
        raise OpenWorkError(f"{found}. {LEFT_UNTOUCHED}")


def header_close(page: Node) -> Node | None:
    return page.find(lambda node: node.role == "AXButton" and normalize(node.label()) == CLOSE)


class PageCloser:
    def __init__(self, port: PagePort, waiter: Waiter) -> None:
        self._port = port
        self._waiter = waiter

    def close(self) -> bool:
        page = event_page(self._port.snapshot())
        if page is None:
            return False
        button = header_close(page)
        if button is not None:
            with suppress(OfficeError):
                self._port.focus(button)
        self._port.press_key(ESCAPE)
        if self._waiter.until(self._page_gone, PAGE_CLOSE_WAIT) is None:
            raise MenuStuckError("the Teams event page did not close")
        return True

    def _page_gone(self) -> bool:
        root = self._port.snapshot()
        dialog = open_dialog(root)
        if dialog is None:
            return True
        if DISCARD_MARK in normalize(dialog_name(dialog)):
            self._keep_editing()
        return False

    def _keep_editing(self) -> None:
        self._port.press_key(ESCAPE)
        kept = self._waiter.until(lambda: event_page(self._port.snapshot()), PAGE_CLOSE_WAIT)
        state = LEFT_UNTOUCHED if kept is not None else QUESTION_LEFT
        raise OpenWorkError(f"the event page in the Teams calendar has unsaved changes. {state}")
