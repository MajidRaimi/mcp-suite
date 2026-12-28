from __future__ import annotations

from collections.abc import Callable, Sequence
from dataclasses import dataclass

from office_mcp.features.outlook.compose.attachments import (
    UploadFile,
    attach_files,
    carried_files,
    require_attachments,
)
from office_mcp.features.outlook.compose.deps import ComposeDeps
from office_mcp.features.outlook.compose.gateway import (
    ComposeSurface,
    RecipientField,
    ReplyKind,
)
from office_mcp.features.outlook.compose.labels import (
    LABELS_UNREAD,
    LabelChoice,
    LabelError,
    LabelNotOfferedError,
    LabelRequest,
    LabelSource,
    choose_label,
)
from office_mcp.features.outlook.compose.options import apply_options, require_options
from office_mcp.features.outlook.compose.places import all_drafts, leave_drafts
from office_mcp.features.outlook.compose.planning import SendPlan
from office_mcp.features.outlook.compose.recipients import (
    ExpectedRecipients,
    require_tokens,
    token_addresses,
)
from office_mcp.features.outlook.compose.sensitivity import LabelPath
from office_mcp.features.outlook.compose.session import ComposeSession, run_scoped
from office_mcp.features.outlook.compose.signature import SIGNATURE_UNSEEN_NOTE
from office_mcp.features.outlook.compose.untitled import UntitledDrafts
from office_mcp.features.outlook.compose.verify import (
    require_attached_subject,
    require_subject,
)
from office_mcp.shared.drafts import canonical_text
from office_mcp.shared.errors import AttachmentError, OfficeError, TextEntryError, error_text
from office_mcp.shared.scope import ScopeOptions

SEND_SCOPE = ScopeOptions(foreground=True)


@dataclass(frozen=True)
class SignatureLook:
    text: str = ""
    missing: bool = False
    note: str = ""


@dataclass(frozen=True)
class Written:
    label: LabelChoice
    attachments: tuple[str, ...]


class LabelChooser:
    def __init__(self, deps: ComposeDeps) -> None:
        self._deps = deps

    def choose(self, plan: SendPlan) -> tuple[LabelChoice, SignatureLook | None]:
        request = self._request(plan)
        look = self.look() if self._deps.labels.offered() is None else None
        try:
            return choose_label(request, self._known()), look
        except LabelNotOfferedError:
            if look is not None:
                raise
        look = self.look()
        return choose_label(request, self._known()), look

    def apply(self, session: ComposeSession, plan: SendPlan, keep_carried: bool) -> LabelChoice:
        offered = self._deps.labels.learn(session.offered_labels())
        known = offered or self._deps.labels.offered() or ()
        if keep_carried and not plan.sensitivity:
            carried = session.carried_label(known)
        else:
            carried = session.shown_label(known)
        kept = keep_carried and bool(carried)
        choice = plan.label if kept else self._fresh_choice(plan, offered)
        return session.apply_label(choice, carried, keep_carried=keep_carried)

    def apply_asked(self, session: ComposeSession, asked: LabelPath) -> LabelChoice:
        if not asked:
            return LabelChoice()
        known = self._deps.labels.learn(session.offered_labels()) or ()
        choice = choose_label(LabelRequest(asked, (), (), None), known)
        return session.apply_label(choice, session.shown_label(known), keep_carried=False)

    def look(self) -> SignatureLook:
        scoped = run_scoped(self._deps.scope, SEND_SCOPE, lambda _ui: self.look_in_scope())
        return scoped.value

    def look_in_scope(self) -> SignatureLook:
        gateway = self._deps.gateway
        untitled = UntitledDrafts.among(all_drafts(self._deps.rows), self._deps.cards)
        leave_drafts(self._deps.rows)
        with ComposeSession(
            gateway, gateway.open_new, self._deps.waiter, untitled=untitled
        ) as session:
            session.require_empty_body()
            self._deps.labels.learn(session.offered_labels())
            session.discard()
        return SignatureLook(session.baseline, session.signature_missing)

    def try_look(self) -> SignatureLook:
        try:
            return self.look()
        except OfficeError as error:
            return SignatureLook(note=SIGNATURE_UNSEEN_NOTE.format(reason=error_text(error)))

    def _request(self, plan: SendPlan) -> LabelRequest:
        return LabelRequest(
            asked=plan.sensitivity,
            default=self._deps.default_label,
            recipients=plan.expected.everyone(),
            owner=self._deps.owner_email(),
        )

    def _known(self) -> tuple[LabelPath, ...]:
        known = self._deps.labels.offered()
        if known is None:
            raise LabelError(LABELS_UNREAD)
        return known

    def _fresh_choice(self, plan: SendPlan, offered: tuple[LabelPath, ...] | None) -> LabelChoice:
        if offered is not None:
            return choose_label(self._request(plan), offered)
        if plan.label.source is LabelSource.EXPLICIT:
            return plan.label
        raise LabelError(LABELS_UNREAD)


class MailWriter:
    def __init__(self, deps: ComposeDeps) -> None:
        self._deps = deps

    def opener(self, plan: SendPlan) -> Callable[[], ComposeSurface]:
        gateway = self._deps.gateway
        kind, original = plan.kind, plan.original
        if kind is None or original is None:
            return gateway.open_new
        rows = self._deps.rows
        row = rows.refresh(plan.key, rows.locator_for(plan.key, plan.folder))
        if plan.as_attachment:
            return lambda: gateway.open_as_attachment(row.node, original)
        return lambda: gateway.open_reply(row.node, kind, original)

    def fill(self, session: ComposeSession, plan: SendPlan) -> None:
        typed = plan.typed
        signature = plan.options.signature
        if signature:
            session.change_signature(
                signature,
                lambda: self._deps.options.choose_signature(session.surface, signature),
            )
        session.fill(
            (
                (RecipientField.TO, typed.to),
                (RecipientField.CC, typed.cc),
                (RecipientField.BCC, typed.bcc),
            ),
            plan.review.draft.subject if plan.kind is None else "",
            plan.review.draft.body,
        )

    def attach_planned(self, session: ComposeSession, plan: SendPlan) -> tuple[str, ...]:
        if plan.kind is not ReplyKind.FORWARD:
            return self.attach(session, plan.files)
        files = plan.original.files if plan.original is not None else 0
        least = 1 if plan.as_attachment else files
        carried = carried_files(self._deps.attachments, session.surface, least, self._deps.waiter)
        if plan.as_attachment and len(carried) != 1:
            raise AttachmentError(
                f"the forward shows {len(carried)} attachments instead of the one mail, so "
                "nothing was sent"
            )
        return self.attach(session, plan.files) if plan.files else carried

    def attach(self, session: ComposeSession, files: Sequence[UploadFile]) -> tuple[str, ...]:
        if not files:
            return self._deps.attachments.attached(session.surface)
        return attach_files(self._deps.attachments, session.surface, files, self._deps.waiter)

    def finish(self, session: ComposeSession, plan: SendPlan) -> None:
        apply_options(self._deps.options, session.surface, plan.options)

    def check(self, session: ComposeSession, plan: SendPlan, written: Written) -> str:
        body = session.written_body()
        subject = session.subject()
        if plan.kind is None:
            self._deps.guard.verify_written(plan.review.draft, body, subject)
        else:
            original = plan.original.subject if plan.original is not None else ""
            if plan.as_attachment:
                require_attached_subject(original, subject)
            else:
                require_subject(plan.kind, original, subject)
            if plan.review.draft.body:
                self._deps.guard.verify_written(plan.review.draft, body, "")
            elif canonical_text(body):
                raise TextEntryError("the forward body should be empty but holds text")
        self.check_recipients(session, plan.expected)
        self.check_parts(session, plan, written)
        return subject

    def check_parts(self, session: ComposeSession, plan: SendPlan, written: Written) -> None:
        session.require_sensitivity(written.label.path)
        require_options(self._deps.options, session.surface, plan.options)
        require_attachments(self._deps.attachments.attached(session.surface), written.attachments)

    def check_recipients(self, session: ComposeSession, expected: ExpectedRecipients) -> None:
        to = token_addresses(RecipientField.TO, session.recipients(RecipientField.TO))
        cc = token_addresses(RecipientField.CC, session.recipients(RecipientField.CC))
        bcc = token_addresses(RecipientField.BCC, session.recipients(RecipientField.BCC))
        if expected.merge_to_cc:
            require_tokens("To and Cc", (*to, *cc), (*expected.to, *expected.cc))
        else:
            require_tokens("To", to, expected.to)
            require_tokens("Cc", cc, expected.cc)
        require_tokens("Bcc", bcc, expected.bcc)
