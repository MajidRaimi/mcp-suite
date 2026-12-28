from __future__ import annotations

from collections.abc import Callable

from office_mcp.features.calendar.compose.editor import EventForm
from office_mcp.features.calendar.compose.gateway import FormGateway
from office_mcp.features.calendar.compose.page import (
    BUTTON,
    PRIMARY_ACTION,
    TEXT_AREA,
    TEXT_FIELD,
    Section,
    Stage,
    attendee_field,
    command_buttons,
    dialogs,
    folded,
    form_dialog,
    stage_of,
    title_field,
    visible_labels,
)
from office_mcp.features.calendar.compose.rich_text import write_noticed
from office_mcp.features.calendar.peek import MESSAGE_PLACEHOLDER
from office_mcp.shared.drafts import written_exactly
from office_mcp.shared.errors import (
    ActionNotVerifiedError,
    SendRefusedError,
    TextEntryError,
)
from office_mcp.shared.node import Node
from office_mcp.shared.text import normalize
from office_mcp.shared.waiting import Waiter

CANCEL_LABELS = frozenset({"cancel"})
CONFIRM_LABELS = frozenset({"send", "send cancellation", "cancel event", "cancel meeting"})
STAGE_WAIT = 8.0
WRITE_WAIT = 4.0


def is_blank(box: Node) -> bool:
    return normalize(box.value) in ("", normalize(MESSAGE_PLACEHOLDER))


class CancelStage:
    def __init__(self, gateway: FormGateway, waiter: Waiter, form: EventForm) -> None:
        self._gateway = gateway
        self._waiter = waiter
        self._form = form

    def require_button(self) -> Node:
        found = command_buttons(self._form.current(), CANCEL_LABELS)
        if len(found) != 1:
            raise SendRefusedError(
                "the event form has no Cancel button, so the event cannot be canceled here; "
                "nothing was sent"
            )
        return found[0]

    def open(self) -> None:
        button = self.require_button()
        early = [node.label() for node in self._confirm_buttons()]
        if early:
            raise SendRefusedError(
                f"the event already shows {early} before Cancel was pressed, so the confirmation "
                "could not be told apart; nothing was sent"
            )
        self._form.uncertain = True
        self._gateway.commit(button, CANCEL_LABELS)
        self._waiter.until(lambda: self._closed() or self._confirm_button(), STAGE_WAIT)
        if self._closed():
            self._form.committed = True
            raise ActionNotVerifiedError("Teams closed the event as soon as Cancel was pressed")
        if self._confirm_button() is None:
            raise ActionNotVerifiedError(
                "Cancel was pressed but Teams did not show a cancellation message with one Send "
                f"button (it shows: {visible_labels(self._gateway.page())}), so it is not known "
                "whether the event was canceled"
            )
        self._form.uncertain = False

    def write(self, message: str) -> None:
        if not message:
            return
        box = self._message_box()
        if box is None or not is_blank(box):
            raise SendRefusedError(
                "the cancellation has no empty message box, so the message could not be added; "
                "nothing was sent"
            )
        write_noticed(
            self._gateway,
            box,
            message,
            require_shown=lambda: self._require(lambda: self._shows(message)),
            require_set=lambda: self._require(lambda: self._holds(message)),
        )

    def send(self) -> None:
        button = self._confirm_button()
        if button is None:
            raise SendRefusedError("the cancellation button disappeared; nothing was sent")
        self._form.committed = True
        self._gateway.commit(button, CONFIRM_LABELS)

    def _closed(self) -> bool:
        return stage_of(self._gateway.page()) is Stage.GRID

    def _require(self, ready: Callable[[], bool]) -> None:
        self._waiter.require(
            ready,
            lambda: TextEntryError(
                "the cancellation message did not take the text; nothing was sent"
            ),
            WRITE_WAIT,
        )

    def _holds(self, message: str) -> bool:
        box = self._message_box()
        return box is not None and written_exactly(
            message, box.value.lstrip().removeprefix(MESSAGE_PLACEHOLDER)
        )

    def _shows(self, message: str) -> bool:
        box = self._message_box()
        return box is not None and written_exactly(message, box.value)

    def _confirm_buttons(self) -> list[Node]:
        return [
            node
            for dialog in dialogs(self._gateway.page())[:1]
            for node in dialog.walk()
            if node.role == BUTTON and folded(node) in CONFIRM_LABELS and node.enabled is not False
        ]

    def _confirm_button(self) -> Node | None:
        found = self._confirm_buttons()
        primary = [node for node in found if node.dom_id.endswith(PRIMARY_ACTION)]
        if len(primary) == 1:
            return primary[0]
        return found[0] if len(found) == 1 else None

    def _message_box(self) -> Node | None:
        page = self._gateway.page()
        form = form_dialog(page)
        known = (
            [title_field(form), *(attendee_field(form, name) for name in Section)]
            if form is not None
            else []
        )
        boxes = [
            node
            for dialog in dialogs(page)[:1]
            for node in dialog.walk()
            if node.role in (TEXT_AREA, TEXT_FIELD) and not any(node is item for item in known)
        ]
        return boxes[0] if len(boxes) == 1 else None
