from __future__ import annotations

from collections.abc import Callable, Sequence
from dataclasses import dataclass
from enum import StrEnum

from office_mcp.features.calendar.cards import EventCards
from office_mcp.features.calendar.gateway import CalendarGateway
from office_mcp.features.calendar.identity import Likeness
from office_mcp.features.calendar.loading import AbsenceWatch
from office_mcp.features.calendar.locations import require_event_id
from office_mcp.features.calendar.models import (
    CalendarEvent,
    MyResponse,
    RsvpOutcome,
    RsvpRequest,
    RsvpResponse,
)
from office_mcp.features.calendar.pages import EventPages
from office_mcp.features.calendar.peek import (
    ACCEPT_ID,
    DECLINE_ID,
    MESSAGE_PLACEHOLDER,
    MORE_ID,
    TENTATIVE_ITEM,
    by_dom_id,
    checkbox_state,
    email_checkbox,
    find_peek,
    message_area,
    my_response,
    respond_form,
    response_button,
    series_prompt,
)
from office_mcp.shared.cleanup import CleanupStack
from office_mcp.shared.drafts import Channel, Draft, Review, TextGuard
from office_mcp.shared.errors import (
    ActionNotVerifiedError,
    ComposeBusyError,
    ElementNotFoundError,
    OfficeError,
    RecipientNotAllowedError,
    SendRefusedError,
    TargetError,
    TextEntryError,
    UiTimeoutError,
    error_text,
)
from office_mcp.shared.menus import find_item
from office_mcp.shared.node import Node
from office_mcp.shared.recipients import RecipientGuard
from office_mcp.shared.runner import Deadline
from office_mcp.shared.text import normalize
from office_mcp.shared.waiting import Waiter

MAX_COMMENT = 2000
CONTROLS_WAIT = 5.0
SHOWN_WAIT = 2.0
VERIFY_BUDGET = 20.0
SERIES_WAIT = 1.0
GONE_WAIT = 3.0
DECLINED_WAIT = 12.0
CHECK_RESERVE = 30.0
OUT_OF_TIME = (
    "opening the event took too long to still check the answer afterwards; nothing was sent, "
    "try again"
)
NOTHING_SENT = "nothing was sent"
CLEAR_MESSAGE = "clear the message typed on the Teams event card"
MENU_ROLES = frozenset({"AXMenu", "AXList", "AXListBox"})
ALLOWLIST_REFUSAL = (
    "Not sent: OFFICE_MCP_SEND_ONLY_TO is active and the organizer's address cannot be checked "
    "from the Teams calendar, so calendar_respond only works with notify=false. Nothing was sent."
)
NO_FORM = "this event has no response buttons (it is not an invitation to you); nothing was sent"
UNCONFIRMED = (
    "the response was submitted but the event card did not confirm it; check the event in "
    "Teams before retrying"
)
DRY_RUN_DETAIL = (
    "dry run: the event card was opened and its response buttons were checked; nothing was "
    "changed or sent"
)
NO_SCOPE = (
    "this event repeats, but its card does not show whether the answer goes to this event or to "
    "the whole series; nothing was sent. Answer it in Teams."
)
SERIES_REFUSAL = (
    "Teams asked whether to answer one occurrence or the whole series; nothing was sent. "
    "Answer this one in Teams."
)
OWN_EVENT = (
    "the owner organizes this event, so there is no invitation to answer; change it with "
    "calendar_update or cancel it with calendar_cancel. Nothing was sent."
)
MORE_OPTIONS = "more options"
SCOPE_PREFIX = "rsvp to "
POPUP_ROLES = frozenset({"AXPopUpButton", "AXMenuButton", "AXButton"})


class RsvpScope(StrEnum):
    OCCURRENCE = "occurrence"
    SERIES = "series"


SCOPE_LABELS: dict[RsvpScope, str] = {
    RsvpScope.OCCURRENCE: "rsvp to this event",
    RsvpScope.SERIES: "rsvp to this series",
}
SCOPE_ITEMS: dict[RsvpScope, str] = {
    RsvpScope.OCCURRENCE: "This event",
    RsvpScope.SERIES: "All events in the series",
}
RESPONSE_NAMES: dict[RsvpResponse, str] = {
    RsvpResponse.ACCEPT: ACCEPT_ID,
    RsvpResponse.DECLINE: DECLINE_ID,
}


@dataclass(frozen=True)
class ScopedRsvp(RsvpRequest):
    scope: RsvpScope = RsvpScope.OCCURRENCE


def rsvp_request(
    event: str,
    response: str,
    notify: bool,
    comment: str | None,
    dry_run: bool,
    scope: str = RsvpScope.OCCURRENCE.value,
) -> ScopedRsvp:
    event_id = require_event_id(event)
    try:
        choice = RsvpResponse(response)
    except ValueError as error:
        raise TargetError("response must be accept, tentative or decline") from error
    try:
        reach = RsvpScope(scope)
    except ValueError as error:
        raise TargetError("scope must be occurrence or series") from error
    text = comment or ""
    if len(text) > MAX_COMMENT:
        raise TargetError(f"the comment is longer than {MAX_COMMENT} characters")
    if text.strip() and not notify:
        raise TargetError("a comment only reaches the organizer with notify=true")
    return ScopedRsvp(event_id, choice, notify, text if text.strip() else "", dry_run, reach)


def scope_of(request: RsvpRequest) -> RsvpScope:
    return request.scope if isinstance(request, ScopedRsvp) else RsvpScope.OCCURRENCE


class RsvpPolicy:
    def __init__(self, recipients: RecipientGuard, guard: TextGuard) -> None:
        self._recipients = recipients
        self._guard = guard

    def review(self, request: RsvpRequest) -> Review | None:
        if self._recipients.active and request.notify:
            raise RecipientNotAllowedError(ALLOWLIST_REFUSAL)
        if not request.comment:
            return None
        return self._guard.require_clean(Draft(channel=Channel.RSVP, body=request.comment))


def done_detail(target: MyResponse, notify: bool) -> str:
    if notify:
        return f"{target.value}; the organizer was emailed"
    return f"{target.value} without emailing the organizer"


class Responder:
    def __init__(
        self,
        gateway: CalendarGateway,
        waiter: Waiter,
        cards: EventCards,
        guard: TextGuard,
        event: CalendarEvent,
        seen: Sequence[CalendarEvent],
        deadline: Deadline,
        reopen: Callable[[], Node | None],
    ) -> None:
        self._seen = seen
        self._deadline = deadline
        self._gateway = gateway
        self._event = event
        self._waiter = waiter
        self._cards = cards
        self._guard = guard
        self._reopen = reopen
        self._committed = False

    def respond(
        self, cleanup: CleanupStack, peek: Node, request: RsvpRequest, review: Review | None
    ) -> RsvpOutcome:
        target = request.response.state
        peek = self._ready_card(peek)
        if my_response(peek) is target:
            return RsvpOutcome(False, True, f"already {target.value}; {NOTHING_SENT}")
        if respond_form(peek) is None:
            return self._answered_before(cleanup, peek, target)
        self._choose_scope(scope_of(request))
        peek = self._set_notify(request.notify)
        if request.notify:
            self._fill_message(cleanup, peek, review)
        self._require_scope(scope_of(request))
        commit = self._commit_target(self._card(), request.response)
        if self._deadline.remaining() < CHECK_RESERVE:
            raise UiTimeoutError(OUT_OF_TIME)
        self._committed = True
        return self._commit(cleanup, commit, target, request.notify)

    def rehearse(
        self, cleanup: CleanupStack, peek: Node, request: RsvpRequest, review: Review | None
    ) -> RsvpOutcome:
        target = request.response.state
        peek = self._ready_card(peek)
        if my_response(peek) is target:
            return RsvpOutcome(False, True, f"already {target.value}; {NOTHING_SENT}")
        if respond_form(peek) is None:
            return self._answered_before(cleanup, peek, target)
        self._scope_popup(scope_of(request))
        self._notify_box(self._card())
        if request.notify:
            self._empty_message_box(self._card(), review)
        self._final_control(self._card(), request.response)
        return RsvpOutcome(changed=False, verified=False, detail=DRY_RUN_DETAIL)

    def _ready_card(self, peek: Node) -> Node:
        peek = self._waiter.until(self._answerable_card, CONTROLS_WAIT) or peek
        self._cards.require_same(peek, self._event)
        if my_response(peek) is MyResponse.ORGANIZER:
            raise TargetError(OWN_EVENT)
        return peek

    def _commit(
        self, cleanup: CleanupStack, button: Node, target: MyResponse, notify: bool
    ) -> RsvpOutcome:
        try:
            self._gateway.press(button)
            self._refuse_series_prompt()
            verified = self._verify(cleanup, target)
        except SendRefusedError:
            raise
        except OfficeError as failure:
            return RsvpOutcome(True, False, f"{UNCONFIRMED} ({error_text(failure)})")
        if not verified:
            return RsvpOutcome(True, False, UNCONFIRMED)
        return RsvpOutcome(True, True, done_detail(target, notify))

    def _card(self) -> Node:
        card = self._cards.current()
        if card is None:
            raise ElementNotFoundError(f"the Teams event card closed; {NOTHING_SENT}")
        return self._cards.require_same(card, self._event)

    def _answerable_card(self) -> Node | None:
        card = self._cards.like(self._event, Likeness.SAME)
        if card is None:
            return None
        settled = my_response(card) not in (MyResponse.UNKNOWN, MyResponse.NOT_RESPONDED)
        ready = response_button(card, DECLINE_ID) is not None and more_button(card) is not None
        return card if settled or ready else None

    def _answered_before(
        self, cleanup: CleanupStack, peek: Node, target: MyResponse
    ) -> RsvpOutcome:
        shown = self._page_response(cleanup, peek)
        if shown is target:
            return RsvpOutcome(False, True, f"already {target.value}; {NOTHING_SENT}")
        if shown in (MyResponse.ACCEPTED, MyResponse.TENTATIVE, MyResponse.DECLINED):
            raise TargetError(
                f"this event was already answered ({shown.value}) and its card offers no way to "
                f"change that; change it in Teams. {NOTHING_SENT.capitalize()}."
            )
        raise TargetError(NO_FORM)

    def _page_response(self, cleanup: CleanupStack, card: Node) -> MyResponse:
        deadline = Deadline.after(self._waiter.clock, VERIFY_BUDGET)
        pages = EventPages(self._gateway, self._waiter, deadline)
        return pages.read(cleanup, card, recurring=False).my_response

    def _scope_popup(self, scope: RsvpScope) -> Node | None:
        patience = CONTROLS_WAIT if self._event.recurring else 0.0
        popup = self._waiter.until(lambda: scope_popup(self._card()), patience)
        if popup is None and self._event.recurring:
            raise SendRefusedError(NO_SCOPE)
        if popup is None and scope is RsvpScope.SERIES:
            raise TargetError(f"this event is not part of a series; {NOTHING_SENT}")
        return popup

    def _choose_scope(self, scope: RsvpScope) -> None:
        popup = self._scope_popup(scope)
        if popup is None or normalize(popup.label()) == SCOPE_LABELS[scope]:
            return
        self._gateway.press(popup)
        item = self._waiter.require(
            lambda: menu_choice(self._gateway.snapshot(), SCOPE_ITEMS[scope]),
            lambda: ElementNotFoundError(
                f"Teams offers no {SCOPE_ITEMS[scope]!r} choice for this event; {NOTHING_SENT}"
            ),
        )
        self._gateway.press(item)
        self._waiter.require(
            lambda: self._has_scope(scope),
            lambda: ActionNotVerifiedError(
                f"the event card did not switch to {SCOPE_ITEMS[scope]!r}; {NOTHING_SENT}"
            ),
        )

    def _has_scope(self, scope: RsvpScope) -> bool:
        card = self._cards.current()
        popup = scope_popup(card) if card is not None else None
        return popup is not None and normalize(popup.label()) == SCOPE_LABELS[scope]

    def _require_scope(self, scope: RsvpScope) -> None:
        expected = self._event.recurring or scope_popup(self._card()) is not None
        if expected and not self._has_scope(scope):
            raise ActionNotVerifiedError(
                f"the event card does not answer for the {scope.value} any more; {NOTHING_SENT}"
            )

    def _set_notify(self, notify: bool) -> Node:
        peek = self._card()
        box, state = self._notify_box(peek)
        if state == notify:
            return peek
        self._gateway.press(box)
        return self._waiter.require(
            lambda: self._peek_with_notify(notify),
            lambda: ActionNotVerifiedError(
                f"the Email organizer box did not change; {NOTHING_SENT}"
            ),
        )

    def _notify_box(self, peek: Node) -> tuple[Node, bool]:
        box = email_checkbox(peek)
        if box is None:
            raise ElementNotFoundError(f"the event card has no Email organizer box; {NOTHING_SENT}")
        state = checkbox_state(box)
        if state is None:
            raise ActionNotVerifiedError(
                f"could not read the Email organizer box on the event card; {NOTHING_SENT}"
            )
        return box, state

    def _peek_with_notify(self, notify: bool) -> Node | None:
        peek = find_peek(self._gateway.snapshot())
        box = email_checkbox(peek) if peek is not None else None
        if box is None or checkbox_state(box) != notify:
            return None
        return peek

    def _fill_message(self, cleanup: CleanupStack, peek: Node, review: Review | None) -> None:
        area = self._empty_message_box(peek, review)
        if area is None or review is None:
            return
        text = review.draft.body
        cleanup.push(CLEAR_MESSAGE, lambda: self._clear(area, text))
        self._gateway.write_text(area, text)
        written = self._gateway.read_text(area, MESSAGE_PLACEHOLDER)
        self._guard.verify_written(review.draft, written, "")

    def _empty_message_box(self, peek: Node, review: Review | None) -> Node | None:
        area = message_area(peek)
        if area is None:
            if review is None:
                return None
            raise ElementNotFoundError(f"the event card has no message box; {NOTHING_SENT}")
        if self._gateway.read_text(area, MESSAGE_PLACEHOLDER).strip():
            raise ComposeBusyError(
                f"the message box on the Teams event card already has text; {NOTHING_SENT}"
            )
        return area

    def _clear(self, area: Node, text: str) -> None:
        if self._committed or not self._gateway.read_text(area, MESSAGE_PLACEHOLDER).strip():
            return
        if not self._gateway.clear_text(area, text, MESSAGE_PLACEHOLDER):
            raise TextEntryError("the message typed on the Teams event card could not be removed")

    def _commit_target(self, peek: Node, response: RsvpResponse) -> Node:
        control = self._final_control(peek, response)
        return self._tentative_item(control) if response is RsvpResponse.TENTATIVE else control

    def _final_control(self, peek: Node, response: RsvpResponse) -> Node:
        if response is RsvpResponse.TENTATIVE:
            more = more_button(peek)
            if more is None:
                raise ElementNotFoundError(
                    f"the event card has no More options button; {NOTHING_SENT}"
                )
            return more
        button = response_button(peek, RESPONSE_NAMES[response])
        if button is None:
            raise ElementNotFoundError(
                f"the event card has no {response.value} button; {NOTHING_SENT}"
            )
        return button

    def _tentative_item(self, more: Node) -> Node:
        self._gateway.press(more)
        return self._waiter.require(
            lambda: menu_choice(self._gateway.snapshot(), TENTATIVE_ITEM),
            lambda: ElementNotFoundError(
                f"no Tentative option appeared under More options; {NOTHING_SENT}"
            ),
        )

    def _refuse_series_prompt(self) -> None:
        if self._waiter.until(lambda: series_prompt(self._gateway.snapshot()), SERIES_WAIT):
            self._gateway.close_popups()
            raise SendRefusedError(SERIES_REFUSAL)

    def _verify(self, cleanup: CleanupStack, target: MyResponse) -> bool:
        if self._waiter.until(lambda: self._shows(target), SHOWN_WAIT):
            return True
        card = self._waiter.until(self._reopen, GONE_WAIT)
        if card is None:
            return target is MyResponse.DECLINED and self._left_the_calendar()
        return my_response(card) is target or self._page_response(cleanup, card) is target

    def _left_the_calendar(self) -> bool:
        watch = AbsenceWatch(self._event, self._seen, self._waiter.clock)
        gone = self._waiter.until(lambda: watch.gone(self._gateway.snapshot()), DECLINED_WAIT)
        return bool(gone)

    def _shows(self, target: MyResponse) -> bool:
        peek = self._cards.current()
        return peek is not None and my_response(peek) is target


def scope_popup(card: Node) -> Node | None:
    return card.find(
        lambda node: node.role in POPUP_ROLES and normalize(node.label()).startswith(SCOPE_PREFIX)
    )


def more_button(card: Node) -> Node | None:
    return by_dom_id(card, MORE_ID) or card.find(
        lambda node: node.role in POPUP_ROLES and normalize(node.label()) == MORE_OPTIONS
    )


def menu_choice(root: Node, title: str) -> Node | None:
    for menu in (node for node in root.walk() if node.role in MENU_ROLES):
        item = find_item(menu, (title,))
        if item is not None:
            return item
    return None
