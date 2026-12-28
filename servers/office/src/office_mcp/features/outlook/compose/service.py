from __future__ import annotations

from contextlib import suppress
from dataclasses import replace

from office_mcp.features.outlook.compose.cancel import CancelScheduled
from office_mcp.features.outlook.compose.delivery import (
    CLOSE_SECONDS,
    DRY_RUN_NOTE,
    IN_DRAFTS_NOTE,
    KEPT_LABEL_NOTE,
    MIN_SECONDS_TO_SEND,
    UNSURE_DRAFT_NOTE,
    Delivery,
    KnownRows,
    Tracker,
)
from office_mcp.features.outlook.compose.deps import ComposeDeps
from office_mcp.features.outlook.compose.guard import SentRecord
from office_mcp.features.outlook.compose.labels import LabelSource
from office_mcp.features.outlook.compose.mails import ForwardMail, NewMail, ReplyMail
from office_mcp.features.outlook.compose.planning import Planner, SendPlan
from office_mcp.features.outlook.compose.session import (
    DISCARDED_NOTE,
    ComposeSession,
    Observation,
    run_scoped,
)
from office_mcp.features.outlook.compose.signature import SIGNATURE_MISSING_NOTE
from office_mcp.features.outlook.compose.undo import CancelResult, UndoResult, UndoSend
from office_mcp.features.outlook.compose.verify import SignatureChangedError
from office_mcp.features.outlook.compose.waiting_mail import Outgoing
from office_mcp.features.outlook.compose.writer import (
    SEND_SCOPE,
    LabelChooser,
    MailWriter,
    SignatureLook,
    Written,
)
from office_mcp.shared.drafts import Channel
from office_mcp.shared.errors import (
    OfficeError,
    SendRefusedError,
    UiTimeoutError,
    error_text,
)
from office_mcp.shared.focus import FocusOutcome
from office_mcp.shared.results import SendResult, SendStatus
from office_mcp.shared.runner import Deadline
from office_mcp.shared.scope import UiScope

RETRY_SECONDS = 40.0
FIRST_COPY_NOTE = (
    "the signature changed while the mail was written, so it was written a second time; the first "
    "copy was not sent, but it could not be discarded and may still be open in Outlook or in "
    "Drafts, so close or delete it without sending"
)


class Dispatcher:
    def __init__(self, deps: ComposeDeps) -> None:
        self._deps = deps
        self.tracker = Tracker(deps)
        self.labels = LabelChooser(deps)
        self.writer = MailWriter(deps)

    def press(
        self,
        ui: UiScope,
        session: ComposeSession,
        plan: SendPlan,
        subject: str,
        deadline: Deadline,
    ) -> Observation:
        require_time(deadline)
        ui.ensure_front()
        entry = self._commit(session, plan, subject)
        try:
            return self._observe(session, deadline)
        except SendRefusedError:
            self._deps.sends.forget(entry)
            raise

    def result(
        self, plan: SendPlan, delivery: Delivery, focus: FocusOutcome, notes: tuple[str, ...]
    ) -> SendResult:
        return SendResult(
            status=delivery.status,
            channel=Channel.EMAIL,
            targets=plan.expected.everyone(),
            subject=delivery.subject,
            message_ref=delivery.message_ref,
            verified=delivery.verified,
            review=plan.review,
            focus=focus,
            notes=(
                *((SIGNATURE_MISSING_NOTE,) if delivery.signature_missing else ()),
                *((KEPT_LABEL_NOTE,) if delivery.label.source is LabelSource.KEPT else ()),
                *delivery.notes,
                *notes,
                *self._deps.notices.take(),
            ),
            extra={**plan.extra, **delivery.label.to_record()},
            scheduled_for=delivery.scheduled_for,
        )

    def _commit(self, session: ComposeSession, plan: SendPlan, subject: str) -> SentRecord:
        try:
            self._press_send(session, plan)
        except BaseException:
            if session.committed:
                self._record(plan, subject)
            raise
        return self._record(plan, subject)

    def _record(self, plan: SendPlan, subject: str) -> SentRecord:
        when = plan.send_at
        waits = (when - self._deps.now()).total_seconds() if when is not None else 0.0
        return self._deps.sends.record(plan.fingerprint, subject, waits)

    def _press_send(self, session: ComposeSession, plan: SendPlan) -> None:
        when = plan.send_at
        if when is None:
            session.commit()
            return
        schedule = self._deps.schedule
        session.refuse_open_alert()
        try:
            dialog = schedule.prepare(session.surface, when)
            session.commit(
                lambda: schedule.confirm(dialog), lambda: schedule.is_open(session.surface)
            )
        except OfficeError:
            with suppress(OfficeError):
                schedule.cancel(session.surface)
            raise

    def _observe(self, session: ComposeSession, deadline: Deadline) -> Observation:
        try:
            return session.observe(min(CLOSE_SECONDS, deadline.remaining()))
        except SendRefusedError:
            raise
        except OfficeError as error:
            return Observation(
                closed=False,
                notes=(f"could not watch the compose after Send: {error_text(error)}",),
            )


class ComposeService:
    def __init__(self, deps: ComposeDeps) -> None:
        self._deps = deps
        self._planner = Planner(deps)
        self._dispatcher = Dispatcher(deps)
        self._cancel = CancelScheduled(deps, self._dispatcher.tracker)
        self._undo = UndoSend(
            deps.gateway,
            deps.scope,
            deps.sends,
            deps.waiter,
            self._dispatcher.tracker.outgoing_rows,
            deps.now,
            deps.notices,
        )

    @property
    def planner(self) -> Planner:
        return self._planner

    @property
    def dispatcher(self) -> Dispatcher:
        return self._dispatcher

    @property
    def deps(self) -> ComposeDeps:
        return self._deps

    def send(self, mail: NewMail, deadline: Deadline, fail_at: str | None = None) -> SendResult:
        self._deps.notices.take()
        return self._deliver(self._planner.new(mail), deadline, fail_at)

    def reply(self, mail: ReplyMail, deadline: Deadline, fail_at: str | None = None) -> SendResult:
        self._deps.notices.take()
        return self._deliver(self._planner.reply(mail), deadline, fail_at)

    def forward(
        self, mail: ForwardMail, deadline: Deadline, fail_at: str | None = None
    ) -> SendResult:
        self._deps.notices.take()
        return self._deliver(self._planner.forward(mail), deadline, fail_at)

    def undo_send(self) -> UndoResult:
        return self._undo.undo()

    def cancel_scheduled(self, key: str) -> CancelResult:
        return self._cancel.cancel(key)

    def _deliver(self, plan: SendPlan, deadline: Deadline, fail_at: str | None) -> SendResult:
        plan = self._planner.finish(plan)
        self._deps.recipients.require_emails(plan.expected.everyone())
        if not plan.allow_duplicate:
            self._deps.sends.check(plan.fingerprint)
        labels = self._dispatcher.labels
        label, look = labels.choose(plan)
        plan = replace(plan, label=label)
        if plan.dry_run:
            delivery = dry_run_delivery(plan, look or labels.try_look())
            return self._dispatcher.result(plan, delivery, FocusOutcome.NOT_NEEDED, ())
        scoped = run_scoped(
            self._deps.scope,
            SEND_SCOPE,
            lambda ui: self._send_in_scope(ui, plan, deadline, fail_at),
        )
        return self._dispatcher.result(plan, scoped.value, scoped.focus, scoped.notes)

    def _send_in_scope(
        self, ui: UiScope, plan: SendPlan, deadline: Deadline, fail_at: str | None
    ) -> Delivery:
        known = self._dispatcher.tracker.known_rows(
            Outgoing(plan.match_subject, plan.review.draft.body, plan.expected.to),
            plan.allow_duplicate,
        )
        try:
            return self._write_and_send(ui, plan, known, deadline, fail_at)
        except SignatureChangedError as error:
            if deadline.remaining() < RETRY_SECONDS:
                raise
            left_behind = DISCARDED_NOTE not in getattr(error, "__notes__", ())
        try:
            delivery = self._write_and_send(ui, plan, known, deadline, fail_at)
        except OfficeError as error:
            if left_behind:
                error.add_note(FIRST_COPY_NOTE)
            raise
        return with_first_copy(delivery) if left_behind else delivery

    def _write_and_send(
        self,
        ui: UiScope,
        plan: SendPlan,
        known: KnownRows,
        deadline: Deadline,
        fail_at: str | None,
    ) -> Delivery:
        writer = self._dispatcher.writer
        with ComposeSession(
            self._deps.gateway,
            writer.opener(plan),
            self._deps.waiter,
            fail_at,
            untitled=known.untitled if plan.kind is None else None,
        ) as session:
            session.require_empty_body()
            writer.fill(session, plan)
            attached = writer.attach_planned(session, plan)
            label = self._dispatcher.labels.apply(session, plan, plan.kind is not None)
            writer.finish(session, plan)
            subject = writer.check(session, plan, Written(label, attached))
            self._require_allowed(session)
            observation = self._dispatcher.press(ui, session, plan, subject, deadline)
        delivery = self._dispatcher.tracker.confirm(plan, subject, observation, known, deadline)
        return replace(delivery, label=label, signature_missing=session.signature_missing)

    def _require_allowed(self, session: ComposeSession) -> None:
        self._deps.recipients.require_emails(session.addresses())


def with_first_copy(delivery: Delivery) -> Delivery:
    noted = replace(delivery, notes=(*delivery.notes, FIRST_COPY_NOTE))
    if delivery.status is not SendStatus.NOT_SENT:
        return noted
    return replace(
        noted,
        status=SendStatus.UNCONFIRMED,
        verified=False,
        message_ref="",
        notes=(*(note for note in noted.notes if note != IN_DRAFTS_NOTE), UNSURE_DRAFT_NOTE),
    )


def dry_run_delivery(plan: SendPlan, look: SignatureLook) -> Delivery:
    notes = (DRY_RUN_NOTE, *((look.note,) if look.note else ()))
    return Delivery(
        SendStatus.DRY_RUN,
        plan.match_subject,
        False,
        "",
        notes,
        plan.label,
        signature_missing=look.missing,
    )


def require_time(deadline: Deadline) -> None:
    if deadline.remaining() < MIN_SECONDS_TO_SEND:
        raise UiTimeoutError("the send ran out of time, so it was stopped before pressing Send")
