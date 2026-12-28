from __future__ import annotations

from office_mcp.features.calendar.compose.editor import EventForm
from office_mcp.features.calendar.compose.gateway import FormGateway
from office_mcp.features.calendar.compose.page import (
    BUTTON,
    Stage,
    command_buttons,
    dialogs,
    folded,
    form_dialog,
    stage_of,
    visible_labels,
)
from office_mcp.shared.errors import ActionNotVerifiedError, SendRefusedError
from office_mcp.shared.node import Node
from office_mcp.shared.text import normalize
from office_mcp.shared.waiting import Waiter

DELETE_LABELS = frozenset({"delete"})
MEETING_LABELS = frozenset({"cancel", "send", "send update"})
CONFIRM_LABELS = frozenset({"delete", "delete event", "ok"})
DECLINE_LABELS = frozenset({"cancel", "no", "close"})
PLAIN_QUESTION = "are you sure you want to delete this event?"
PLAIN_TEXTS = frozenset({"delete event", PLAIN_QUESTION})
HEADING = "AXHeading"
CONFIRM_WAIT = 8.0
MAX_QUESTION = 200
NO_BUTTON = (
    "the event form does not show one Delete button of an event of the owner without attendees, "
    "so nothing was deleted"
)


class DeleteStage:
    def __init__(self, gateway: FormGateway, waiter: Waiter, form: EventForm) -> None:
        self._gateway = gateway
        self._waiter = waiter
        self._form = form
        self.asked = ""

    def require_button(self) -> Node:
        current = self._form.current()
        found = command_buttons(current, DELETE_LABELS)
        if len(found) != 1 or command_buttons(current, MEETING_LABELS):
            raise SendRefusedError(NO_BUTTON)
        return found[0]

    def delete(self) -> None:
        button = self.require_button()
        self._form.uncertain = True
        self._gateway.commit(button, DELETE_LABELS)
        self._waiter.until(lambda: self._closed() or self._question(), CONFIRM_WAIT)
        if self._closed():
            self._form.committed = True
            return
        self._refuse_other_question()
        confirm = self._confirm_button()
        if confirm is None:
            raise ActionNotVerifiedError(
                "Delete was pressed but Teams neither closed the event nor asked with one Delete "
                f"button (it shows: {visible_labels(self._gateway.page())})"
            )
        self._form.committed = True
        self._gateway.commit(confirm, CONFIRM_LABELS)

    def _refuse_other_question(self) -> None:
        question = self._question()
        if question is None:
            return
        texts = question_texts(question)
        self.asked = " ".join(texts)[:MAX_QUESTION]
        if is_plain_question(texts):
            return
        decline = [node for node in buttons_of(question) if folded(node) in DECLINE_LABELS]
        if len(decline) != 1:
            raise ActionNotVerifiedError(
                f"Delete was pressed and Teams asked {self.asked!r}, which was left unanswered"
            )
        self._gateway.commit(decline[0], DECLINE_LABELS)
        if not self._waiter.until(self._back_on_form, CONFIRM_WAIT):
            raise ActionNotVerifiedError(
                f"Delete was pressed, Teams asked {self.asked!r} and the answer was "
                f"{decline[0].label()!r}, but the event form did not come back"
            )
        self._form.uncertain = False
        raise SendRefusedError(
            f"Teams asked {self.asked!r}, which is not the plain question for one event, so it was "
            "answered with no and nothing was deleted"
        )

    def _back_on_form(self) -> bool:
        return stage_of(self._gateway.page()) is Stage.FORM and self._question() is None

    def _closed(self) -> bool:
        return stage_of(self._gateway.page()) is Stage.GRID

    def _question(self) -> Node | None:
        page = self._gateway.page()
        form = form_dialog(page)
        return next((node for node in dialogs(page) if node is not form), None)

    def _confirm_button(self) -> Node | None:
        question = self._question()
        if question is None:
            return None
        found = [
            node
            for node in buttons_of(question)
            if folded(node) in CONFIRM_LABELS and node.enabled is not False
        ]
        return found[0] if len(found) == 1 else None


def buttons_of(question: Node) -> list[Node]:
    return [node for node in question.walk() if node.role == BUTTON]


def question_texts(question: Node) -> list[str]:
    pieces = (
        " ".join(text.split())
        for node in question.walk()
        if node.role != BUTTON
        for text in (node.title, node.description, "" if node.role == HEADING else node.value)
    )
    return [piece for piece in dict.fromkeys(pieces) if piece]


def is_plain_question(texts: list[str]) -> bool:
    shown = {normalize(text) for text in texts}
    return PLAIN_QUESTION in shown and shown <= PLAIN_TEXTS
