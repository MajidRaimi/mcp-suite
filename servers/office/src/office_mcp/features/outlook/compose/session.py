from __future__ import annotations

from collections.abc import Callable, Sequence
from dataclasses import dataclass
from types import TracebackType

from office_mcp.features.outlook.compose.blank import is_blank_mail
from office_mcp.features.outlook.compose.gateway import (
    AlertSheet,
    ComposeGateway,
    ComposeSurface,
    RecipientField,
    RecipientRead,
)
from office_mcp.features.outlook.compose.labels import LabelChoice, LabelError, LabelSource
from office_mcp.features.outlook.compose.recipients import token_addresses
from office_mcp.features.outlook.compose.sensitivity import (
    LabelPath,
    names_a_label,
    require_label,
    same_path,
    shown_path,
)
from office_mcp.features.outlook.compose.signature import (
    changed_baseline,
    is_stock_signature,
    settled_baseline,
    signature_lines,
)
from office_mcp.features.outlook.compose.untitled import UntitledDrafts
from office_mcp.features.outlook.compose.verify import (
    SignatureChangedError,
    require_free_body,
    safe_alert_button,
    written_part,
)
from office_mcp.shared.errors import (
    CleanupError,
    ComposeBusyError,
    ComposeError,
    OfficeError,
    SendRefusedError,
    error_text,
)
from office_mcp.shared.focus import FocusOutcome
from office_mcp.shared.scope import ScopeFactory, ScopeOptions, UiScope
from office_mcp.shared.text import normalize
from office_mcp.shared.waiting import Waiter

AFTER_OPEN = "after_open"
AFTER_RECIPIENTS = "after_recipients"
AFTER_SUBJECT = "after_subject"
AFTER_BODY = "after_body"
BEFORE_SEND = "before_send"
FAIL_POINTS = (AFTER_OPEN, AFTER_RECIPIENTS, AFTER_SUBJECT, AFTER_BODY, BEFORE_SEND)
CLOSE_TIMEOUT = 10.0
CARRIED_TIMEOUT = 1.0
DISCARDED_NOTE = "nothing was sent; the unsent draft was discarded and a copy is in Deleted Items"
NOT_DISCARDED_NOTE = (
    "nothing was sent, but the unsent draft could not be discarded ({reason}); close it in "
    "Outlook without sending"
)
GONE_NOTE = (
    "Send was not pressed, but the unsent draft was not found where it was opened, so it was not "
    "discarded; look for it in Outlook and in Drafts and close it without sending"
)
OWNED_ELSEWHERE_NOTE = (
    "nothing was sent; the saved draft was not discarded and should still be in Drafts"
)
KEPT_NOTE = (
    "nothing was sent and nothing was typed; the compose was left open so its existing text is kept"
)
SIGNATURE_UNPROVEN = (
    "the text of the mail did not change after the signature {name!r} was chosen, so it is not "
    "proven that the mail carries it and nothing was sent; leave signature out if it is the usual "
    "one"
)
STILL_PENDING_NOTE = (
    "OK was pressed, but Outlook's own window for it was still open; look at it on the Mac"
)
OWNER_DRAFT = (
    "the mail that opened holds the text of an untitled draft that was already in Drafts, so it "
    "may be the owner's and nothing was written into it; give that draft a subject, finish it or "
    "delete it in Outlook first"
)
ALERT_LEFT_OPEN = "Outlook's alert is still open; close it in Outlook without sending"
FOREIGN_ALERT_NOTE = (
    "an Outlook alert that this send did not open is showing; it was left untouched"
)
STRAY_LEFT_NOTE = (
    "a compose that opened late was left open because it could not be proven to be this "
    "server's; check it in Outlook and close it without sending if it is not yours"
)


@dataclass(frozen=True)
class Scoped[T]:
    value: T
    focus: FocusOutcome
    notes: tuple[str, ...]


def run_scoped[T](
    scope: ScopeFactory, options: ScopeOptions, work: Callable[[UiScope], T]
) -> Scoped[T]:
    scopes: list[UiScope] = []
    values: list[T] = []
    try:
        with scope(options) as ui:
            scopes.append(ui)
            values.append(work(ui))
    except CleanupError as error:
        if not values:
            raise
        return Scoped(values[0], scopes[0].focus, (error_text(error),))
    return Scoped(values[0], scopes[0].focus, ())


@dataclass(frozen=True)
class Observation:
    closed: bool
    notes: tuple[str, ...] = ()


class ComposeSession:
    def __init__(
        self,
        gateway: ComposeGateway,
        open_surface: Callable[[], ComposeSurface],
        waiter: Waiter,
        fail_at: str | None = None,
        owned: bool = True,
        untitled: UntitledDrafts | None = None,
    ) -> None:
        if fail_at is not None and fail_at not in FAIL_POINTS:
            raise ComposeError(f"fail_at must be one of {', '.join(FAIL_POINTS)}")
        self._gateway = gateway
        self._open_surface = open_surface
        self._waiter = waiter
        self._fail_at = fail_at
        self._owned = owned
        self._untitled = untitled
        self._surface: ComposeSurface | None = None
        self._baseline = ""
        self._checked: str | None = None
        self._committed = False
        self._press_note = ""
        self._pending: Callable[[], bool] = never

    def __enter__(self) -> ComposeSession:
        before = self._gateway.surfaces()
        try:
            self._surface = self._open_surface()
        except OfficeError as error:
            self._discard_strays(before, error)
            raise
        try:
            self._gateway.dismiss_popovers()
            self.checkpoint(AFTER_OPEN)
        except BaseException as error:
            self._discard_after(error)
            raise
        return self

    def __exit__(
        self,
        kind: type[BaseException] | None,
        error: BaseException | None,
        tb: TracebackType | None,
    ) -> None:
        if error is None or self._committed:
            return
        if isinstance(error, ComposeBusyError):
            error.add_note(KEPT_NOTE)
            return
        self._discard_after(error)

    @property
    def surface(self) -> ComposeSurface:
        if self._surface is None:
            raise ComposeError("the compose window is not open")
        return self._surface

    @property
    def committed(self) -> bool:
        return self._committed

    def checkpoint(self, name: str) -> None:
        if name == self._fail_at:
            raise ComposeError(f"stopped on purpose at {name}")

    @property
    def signature_missing(self) -> bool:
        return is_stock_signature(self._baseline)

    @property
    def baseline(self) -> str:
        return self._baseline

    def require_empty_body(self) -> None:
        require_free_body(self._gateway.body(self.surface))
        baseline = settled_baseline(lambda: self._gateway.body(self.surface), self._waiter)
        require_free_body(baseline)
        if self._untitled is not None:
            if self._untitled.may_hold(baseline, self._gateway.sender(self.surface)):
                raise ComposeBusyError(OWNER_DRAFT)
            self._untitled.learn(baseline)
            self._untitled = None
        self._baseline = baseline

    def _may_be_the_owners(self, surface: ComposeSurface) -> bool:
        if self._untitled is None:
            return False
        try:
            body, sender = self._gateway.body(surface), self._gateway.sender(surface)
        except OfficeError:
            return self._gateway.is_open(surface)
        return self._untitled.may_hold(body, sender)

    def adopt_baseline(self, baseline: str) -> None:
        self._baseline = baseline

    def change_signature(self, name: str, choose: Callable[[], None]) -> None:
        before = self._baseline
        choose()
        baseline = changed_baseline(lambda: self._gateway.body(self.surface), before, self._waiter)
        if baseline == before and normalize(name) not in signature_lines(baseline):
            raise ComposeError(SIGNATURE_UNPROVEN.format(name=name[:80]))
        require_free_body(baseline)
        self._baseline = baseline

    def body(self) -> str:
        return self._gateway.body(self.surface)

    def replace_recipients(self, field: RecipientField, addresses: tuple[str, ...]) -> None:
        self._gateway.clear_recipients(self.surface, field)
        self.add_recipients(field, addresses)

    def replace_text(self, old: str, new: str) -> None:
        self._gateway.replace_text(self.surface, old, new)

    def save(self) -> None:
        self.refuse_open_alert()
        self._owned = False
        self._gateway.save(self.surface)

    def fill(
        self, recipients: Sequence[tuple[RecipientField, tuple[str, ...]]], subject: str, body: str
    ) -> None:
        for field, addresses in recipients:
            self.add_recipients(field, addresses)
        self.checkpoint(AFTER_RECIPIENTS)
        if subject:
            self.set_subject(subject)
        self.checkpoint(AFTER_SUBJECT)
        self.insert_body(body)
        self.checkpoint(AFTER_BODY)

    def add_recipients(self, field: RecipientField, addresses: tuple[str, ...]) -> None:
        for address in addresses:
            self._gateway.add_recipient(self.surface, field, address)

    def recipients(self, field: RecipientField) -> RecipientRead:
        return self._gateway.recipients(self.surface, field)

    def addresses(self) -> tuple[str, ...]:
        return tuple(
            address
            for field in RecipientField
            for address in token_addresses(field, self.recipients(field))
        )

    def set_subject(self, text: str) -> None:
        self._gateway.set_subject(self.surface, text)

    def subject(self) -> str:
        return self._gateway.subject(self.surface)

    def insert_body(self, text: str) -> None:
        if text:
            self._gateway.insert_body(self.surface, text)

    def offered_labels(self) -> tuple[LabelPath, ...] | None:
        return self._gateway.offered_labels(self.surface)

    def shown_label(self, offered: Sequence[LabelPath]) -> LabelPath:
        return shown_path(self._gateway.shown_texts(self.surface), offered)

    def carried_label(self, offered: Sequence[LabelPath]) -> LabelPath:
        self._waiter.until(lambda: bool(self._label_texts(offered)), CARRIED_TIMEOUT)
        carried = self.shown_label(offered)
        unclear = self._label_texts(offered)
        if carried or not unclear:
            return carried
        raise LabelError(
            f"this mail already carries the label {unclear[0][:120]!r}, which does not match "
            "exactly one label Outlook offers, so no default was put over it and nothing was "
            "sent. Pass sensitivity with the label the owner wants"
        )

    def _label_texts(self, offered: Sequence[LabelPath]) -> list[str]:
        named = [
            text for text in self._gateway.shown_texts(self.surface) if names_a_label(text, offered)
        ]
        return [*named, *self._gateway.label_texts(self.surface)]

    def apply_label(
        self, choice: LabelChoice, carried: LabelPath, keep_carried: bool
    ) -> LabelChoice:
        if carried and not choice.path:
            return LabelChoice(carried, LabelSource.KEPT)
        if carried and keep_carried and choice.source is LabelSource.DEFAULT:
            return LabelChoice(carried, LabelSource.KEPT)
        if not choice.path or same_path(carried, choice.path):
            return choice
        self._gateway.set_sensitivity(self.surface, choice.path)
        return choice

    def require_sensitivity(self, path: LabelPath) -> None:
        if path:
            require_label(self._gateway.shown_texts(self.surface), path)

    def written_body(self) -> str:
        full = self._gateway.body(self.surface)
        self._checked = full
        return written_part(full, self._baseline)

    def commit(
        self, press: Callable[[], None] | None = None, pending: Callable[[], bool] | None = None
    ) -> None:
        if self._committed:
            raise ComposeError("Send was already pressed for this message")
        self.checkpoint(BEFORE_SEND)
        button = self._gateway.send_button(self.surface)
        if press is None:
            self.refuse_open_alert()
        self._require_checked_body()
        self._pending = pending or never
        self._committed = True
        try:
            if press is None:
                self._gateway.press_send(button)
            else:
                press()
        except OfficeError as error:
            self._press_note = f"pressing Send reported: {error_text(error)}"

    def observe(self, timeout: float = CLOSE_TIMEOUT) -> Observation:
        if not self._committed:
            raise ComposeError("Send was not pressed")
        notes = (self._press_note,) if self._press_note else ()
        self._waiter.until(self._settled, timeout)
        refusal = self._refusal()
        if refusal is not None:
            self._refuse(refusal)
        if self._pending():
            return Observation(closed=False, notes=(*notes, STILL_PENDING_NOTE))
        if self._gateway.is_open(self.surface):
            return Observation(closed=False, notes=notes)
        if self._new_alert() is not None:
            notes = (*notes, FOREIGN_ALERT_NOTE)
        return Observation(closed=True, notes=notes)

    def discard(self) -> bool:
        return self._gateway.discard(self.surface)

    def _require_checked_body(self) -> None:
        if self._checked is not None and self._gateway.body(self.surface) != self._checked:
            raise SignatureChangedError(
                "the text of the mail changed after it was checked, so Send was not pressed"
            )

    def refuse_open_alert(self) -> None:
        shown = self._gateway.alerts(self.surface.window)
        if shown:
            raise ComposeError(
                "Outlook shows an alert over the compose, so Send was not pressed and nothing was "
                f"sent: {shown[0].text[:200]!r}"
            )

    def _settled(self) -> bool:
        return self._refusal() is not None or not self._gateway.is_open(self.surface)

    def _new_alert(self) -> AlertSheet | None:
        return self._gateway.new_alert(self.surface.window, ())

    def _refusal(self) -> AlertSheet | None:
        alert = self._new_alert()
        if alert is None or not self._gateway.is_open(self.surface) or self._pending():
            return None
        return alert

    def _refuse(self, alert: AlertSheet) -> None:
        refusal = SendRefusedError(
            f"Outlook stopped the send with an alert, so nothing was sent: {alert.text[:300]!r}"
        )
        choice = safe_alert_button(alert.buttons)
        if choice is None:
            refusal.add_note(ALERT_LEFT_OPEN)
            raise refusal
        try:
            self._gateway.press_alert(alert, choice)
            discarded = self.discard() if self._owned else None
        except OfficeError as failure:
            refusal.add_note(NOT_DISCARDED_NOTE.format(reason=error_text(failure)))
            raise refusal from failure
        if discarded is None:
            refusal.add_note(OWNED_ELSEWHERE_NOTE)
        else:
            refusal.add_note(DISCARDED_NOTE if discarded else GONE_NOTE)
        raise refusal

    def _discard_after(self, error: BaseException) -> None:
        if self._surface is None:
            return
        if not self._owned:
            error.add_note(OWNED_ELSEWHERE_NOTE)
            return
        if self._may_be_the_owners(self._surface):
            error.add_note(STRAY_LEFT_NOTE)
            return
        try:
            discarded = self.discard()
        except OfficeError as failure:
            error.add_note(NOT_DISCARDED_NOTE.format(reason=error_text(failure)))
            return
        error.add_note(DISCARDED_NOTE if discarded else GONE_NOTE)

    def _discard_strays(self, before: list[ComposeSurface], error: OfficeError) -> None:
        strays = self._gateway.stray_surfaces(before)
        own = len(strays) == 1 and not strays[0].inline and is_blank_mail(self._gateway, strays[0])
        if self._owned and own:
            self._surface = strays[0]
            self._discard_after(error)
            self._surface = None
            return
        if strays:
            error.add_note(STRAY_LEFT_NOTE)


def never() -> bool:
    return False
