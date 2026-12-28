from __future__ import annotations

from dataclasses import dataclass

from office_mcp.features.outlook.compose.attachments import same_names
from office_mcp.features.outlook.compose.delivery import Tracker
from office_mcp.features.outlook.compose.deps import ComposeDeps
from office_mcp.features.outlook.compose.gateway import RecipientField
from office_mcp.features.outlook.compose.mails import ForwardMail, NewMail, ReplyMail
from office_mcp.features.outlook.compose.options import MailOptions
from office_mcp.features.outlook.compose.planning import (
    Planner,
    SendPlan,
    require_key,
    validate_body,
    validate_subject,
)
from office_mcp.features.outlook.compose.recipients import (
    ExpectedRecipients,
    require_distinct,
    validate_addresses,
)
from office_mcp.features.outlook.compose.session import ComposeSession, run_scoped
from office_mcp.features.outlook.compose.signature import (
    SIGNATURE_MISSING_NOTE,
    DraftText,
    own_text,
    shows_stock_signature,
)
from office_mcp.features.outlook.compose.writer import (
    SEND_SCOPE,
    LabelChooser,
    MailWriter,
    Written,
)
from office_mcp.features.outlook.drafts.desk import DraftDesk
from office_mcp.features.outlook.drafts.models import (
    DraftKind,
    DraftPage,
    DraftRequest,
    SavedDraft,
)
from office_mcp.shared.drafts import Channel, Draft, Review
from office_mcp.shared.errors import ComposeError, RecipientNotAllowedError

NOTHING_TO_FIND = "a new draft needs a recipient or a subject, so that it can be found again"
NOTHING_TO_EDIT = "name at least one field to change in the draft"
NOT_ALLOWED_NOTE = "this server may not send this draft: {reason}"


@dataclass(frozen=True)
class NewText:
    shown: DraftText
    review: Review


class DraftWriter:
    def __init__(
        self,
        deps: ComposeDeps,
        planner: Planner,
        tracker: Tracker,
        labels: LabelChooser,
        writer: MailWriter,
        desk: DraftDesk,
    ) -> None:
        self._deps = deps
        self._planner = planner
        self._tracker = tracker
        self._labels = labels
        self._writer = writer
        self._desk = desk

    def save(self, request: DraftRequest) -> SavedDraft:
        self._deps.notices.take()
        if request.kind is DraftKind.EDIT:
            return self._edit(request)
        plan = self._planner.finish(self._plan(request))
        scoped = run_scoped(self._deps.scope, SEND_SCOPE, lambda _ui: self._write(plan))
        page, missing = scoped.value
        return SavedDraft(
            page=page,
            replaces="",
            text=plan.review.draft.body,
            focus=scoped.focus,
            notes=(*self._notes(page, missing), *scoped.notes, *self._deps.notices.take()),
        )

    def _plan(self, request: DraftRequest) -> SendPlan:
        options = MailOptions(attachments=request.attachments)
        to, cc, bcc = request.to or (), request.cc or (), request.bcc or ()
        body = request.body or ""
        if request.kind is DraftKind.NEW:
            if request.ref:
                raise ComposeError("ref is not used for a new draft")
            if not to and not (request.subject or "").strip():
                raise ComposeError(NOTHING_TO_FIND)
            return self._planner.new(
                NewMail(
                    to=to,
                    subject=request.subject or "",
                    body=body,
                    cc=cc,
                    bcc=bcc,
                    sensitivity=request.sensitivity,
                    options=options,
                ),
                partial=True,
            )
        if request.subject is not None:
            raise ComposeError("Outlook sets the subject of a reply or forward; leave subject out")
        if request.kind is DraftKind.FORWARD:
            return self._planner.forward(
                ForwardMail(
                    key=request.ref,
                    to=to,
                    body=body,
                    cc=cc,
                    bcc=bcc,
                    folder=request.folder,
                    sensitivity=request.sensitivity,
                    options=options,
                )
            )
        if request.to is not None:
            raise ComposeError("a reply goes to the sender; add others with cc or bcc")
        return self._planner.reply(
            ReplyMail(
                key=request.ref,
                body=body,
                reply_all=request.kind is DraftKind.REPLY_ALL,
                cc=cc,
                bcc=bcc,
                folder=request.folder,
                sensitivity=request.sensitivity,
                options=options,
            )
        )

    def _write(self, plan: SendPlan) -> tuple[DraftPage, bool]:
        drafts = self._tracker.drafts()
        before = frozenset(row.summary.key for row in drafts)
        self._tracker.leave_drafts()
        with ComposeSession(
            self._deps.gateway,
            self._writer.opener(plan),
            self._deps.waiter,
            untitled=self._tracker.untitled(drafts) if plan.kind is None else None,
        ) as session:
            session.require_empty_body()
            self._writer.fill(session, plan)
            attached = self._writer.attach_planned(session, plan)
            label = self._labels.apply_asked(session, plan.sensitivity)
            self._writer.check(session, plan, Written(label, attached))
            session.save()
            return self._desk.keep(session, before), session.signature_missing

    def _edit(self, request: DraftRequest) -> SavedDraft:
        require_key(request.ref)
        change = self._change(request)
        scoped = run_scoped(self._deps.scope, SEND_SCOPE, lambda _ui: self._rewrite(change))
        page, text = scoped.value
        return SavedDraft(
            page=page,
            replaces=request.ref,
            text=text,
            focus=scoped.focus,
            notes=(
                *self._notes(page, shows_stock_signature(page.body)),
                *scoped.notes,
                *self._deps.notices.take(),
            ),
        )

    def _change(self, request: DraftRequest) -> DraftRequest:
        given = (request.to, request.cc, request.bcc, request.subject, request.body)
        if all(value is None for value in given) and not (
            request.attachments or request.sensitivity
        ):
            raise ComposeError(NOTHING_TO_EDIT)
        changed_fields(request)
        if request.subject is not None:
            validate_subject(request.subject)
        if request.body is not None:
            validate_body(request.body, required=True)
        self._deps.uploads.resolve(request.attachments)
        return request

    def _rewrite(self, request: DraftRequest) -> tuple[DraftPage, str]:
        found = self._desk.find(request.ref)
        self._desk.require_alone(found.row)
        signature = ""
        if request.body is not None:
            signature = self._labels.look_in_scope().text
            found = self._desk.again(found)
        before = self._tracker.draft_keys()
        with self._desk.opened(found, before) as session:
            old = self._desk.page(session)
            wanted = wanted_recipients(old, request)
            text = self._new_text(old, wanted, request, signature)
            with self._desk.changing():
                self._apply(session, old, wanted, request, text)
            page = self._desk.keep(session, before, found.row.summary.key)
            return page, text.review.draft.body if text is not None else ""

    def _apply(
        self,
        session: ComposeSession,
        old: DraftPage,
        wanted: ExpectedRecipients,
        request: DraftRequest,
        text: NewText | None,
    ) -> None:
        for field, addresses in changed_fields(request):
            session.replace_recipients(field, addresses)
        if request.subject is not None:
            session.set_subject(request.subject.strip())
        if text is not None:
            session.adopt_baseline(text.shown.tail)
            session.replace_text(text.shown.own, text.review.draft.body)
            self._deps.guard.verify_written(
                text.review.draft, session.written_body(), session.subject()
            )
        attached = self._writer.attach(session, self._deps.uploads.resolve(request.attachments))
        label = self._labels.apply_asked(session, request.sensitivity)
        session.require_sensitivity(label.path)
        self._writer.check_recipients(session, wanted)
        self._check(session, old, request, attached)
        session.save()

    def _new_text(
        self,
        old: DraftPage,
        wanted: ExpectedRecipients,
        request: DraftRequest,
        signature: str,
    ) -> NewText | None:
        if request.body is None:
            return None
        review = self._review(request.body, request.subject or old.subject, wanted)
        return NewText(own_text(old.body, signature), review)

    def _review(self, body: str, subject: str, wanted: ExpectedRecipients) -> Review:
        return self._planner.review(
            Draft(
                channel=Channel.EMAIL,
                body=body,
                subject=subject,
                sender_account=self._deps.owner_email() or "",
                recipients=wanted.everyone(),
            )
        )

    def _check(
        self,
        session: ComposeSession,
        old: DraftPage,
        request: DraftRequest,
        attached: tuple[str, ...],
    ) -> None:
        now = self._desk.page(session)
        subject = old.subject if request.subject is None else request.subject.strip()
        if now.subject != subject:
            raise ComposeError("the subject of the draft is not the wanted one")
        if request.body is None and now.body != old.body:
            raise ComposeError("the text of the draft changed while other fields were written")
        if not same_names(now.attachments, attached):
            raise ComposeError("the attachments of the draft are not the wanted ones")

    def _notes(self, page: DraftPage, missing: bool) -> tuple[str, ...]:
        notes = [SIGNATURE_MISSING_NOTE] if missing else []
        if page.everyone():
            try:
                self._deps.recipients.require_emails(page.everyone())
            except RecipientNotAllowedError as error:
                notes.append(NOT_ALLOWED_NOTE.format(reason=error))
        return tuple(notes)


def changed_fields(request: DraftRequest) -> list[tuple[RecipientField, tuple[str, ...]]]:
    given = (
        (RecipientField.TO, request.to),
        (RecipientField.CC, request.cc),
        (RecipientField.BCC, request.bcc),
    )
    return [
        (field, validate_addresses(field, addresses, 0))
        for field, addresses in given
        if addresses is not None
    ]


def wanted_recipients(old: DraftPage, request: DraftRequest) -> ExpectedRecipients:
    changed = dict(changed_fields(request))
    wanted = ExpectedRecipients(
        to=changed.get(RecipientField.TO, old.to),
        cc=changed.get(RecipientField.CC, old.cc),
        bcc=changed.get(RecipientField.BCC, old.bcc),
    )
    require_distinct(wanted.everyone())
    return wanted
