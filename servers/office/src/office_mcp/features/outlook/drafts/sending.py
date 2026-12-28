from __future__ import annotations

from dataclasses import replace

from office_mcp.features.outlook.compose.attachments import composed, same_names
from office_mcp.features.outlook.compose.delivery import Delivery
from office_mcp.features.outlook.compose.deps import ComposeDeps
from office_mcp.features.outlook.compose.gateway import RecipientField
from office_mcp.features.outlook.compose.guard import send_fingerprint
from office_mcp.features.outlook.compose.options import MailOptions
from office_mcp.features.outlook.compose.planning import (
    Planner,
    SendPlan,
    require_key,
    validate_subject,
)
from office_mcp.features.outlook.compose.recipients import (
    ExpectedRecipients,
    require_distinct,
    validate_addresses,
)
from office_mcp.features.outlook.compose.schedule import parse_send_at
from office_mcp.features.outlook.compose.service import Dispatcher
from office_mcp.features.outlook.compose.session import run_scoped
from office_mcp.features.outlook.compose.signature import (
    DraftText,
    is_stock_signature,
    own_text,
    text_below,
)
from office_mcp.features.outlook.compose.waiting_mail import Outgoing
from office_mcp.features.outlook.compose.writer import SEND_SCOPE, Written
from office_mcp.features.outlook.drafts.desk import DraftDesk
from office_mcp.features.outlook.drafts.models import DraftPage, DraftSend
from office_mcp.shared.drafts import Channel, Draft, canonical_text
from office_mcp.shared.errors import ComposeError
from office_mcp.shared.recipients import normalize_email
from office_mcp.shared.results import SendResult, SendStatus
from office_mcp.shared.runner import Deadline
from office_mcp.shared.scope import UiScope

DRY_RUN_NOTE = (
    "dry run: nothing was sent; the draft was opened and closed again, which can change its key"
)
NEEDS_REWRITE = (
    "the text of the draft breaks the writing rules only the server can fix ({fixes}), so nothing "
    "was sent; write it again with outlook_draft_save kind=edit"
)
TEXT_BELOW = (
    "the draft holds text below the signature that the writing rules never saw, so nothing was "
    "sent: {start!r}. Move it above the signature or delete it in Outlook"
)
NO_TEXT = "the draft holds no text of your own, so nothing was sent"


class DraftSender:
    def __init__(
        self, deps: ComposeDeps, planner: Planner, dispatcher: Dispatcher, desk: DraftDesk
    ) -> None:
        self._deps = deps
        self._planner = planner
        self._dispatcher = dispatcher
        self._desk = desk

    def send(self, request: DraftSend, deadline: Deadline) -> SendResult:
        self._deps.notices.take()
        wanted = self._validated(request)
        parse_send_at(request.send_at, self._deps.now())
        scoped = run_scoped(
            self._deps.scope,
            SEND_SCOPE,
            lambda ui: self._send_in_scope(ui, request, wanted, deadline),
        )
        plan, delivery = scoped.value
        return self._dispatcher.result(plan, delivery, scoped.focus, scoped.notes)

    def _validated(self, request: DraftSend) -> ExpectedRecipients:
        require_key(request.ref)
        validate_subject(request.subject)
        wanted = ExpectedRecipients(
            to=validate_addresses(RecipientField.TO, request.to, 1),
            cc=validate_addresses(RecipientField.CC, request.cc, 0),
            bcc=validate_addresses(RecipientField.BCC, request.bcc, 0),
        )
        require_distinct(wanted.everyone())
        self._deps.recipients.require_emails(wanted.everyone())
        return wanted

    def _send_in_scope(
        self, ui: UiScope, request: DraftSend, wanted: ExpectedRecipients, deadline: Deadline
    ) -> tuple[SendPlan, Delivery]:
        tracker = self._dispatcher.tracker
        first = self._desk.find(request.ref)
        self._desk.require_alone(first.row)
        signature = self._dispatcher.labels.look_in_scope().text
        own = self._desk.again(first).row
        known = tracker.known_rows(
            Outgoing(request.subject, own.summary.preview, wanted.to),
            request.allow_duplicate,
            own.summary.key,
        )
        found = self._desk.again(replace(first, row=own))
        before = tracker.draft_keys()
        known = replace(known, drafts=known.drafts - {found.row.summary.key})
        with self._desk.opened(found, before) as session:
            page = self._desk.page(session)
            require_same(page, request, wanted)
            text = own_text(page.body, signature)
            require_nothing_below(text, signature)
            plan = self._plan(request, wanted, page, text)
            self._deps.recipients.require_emails(page.everyone())
            if not plan.allow_duplicate:
                self._deps.sends.check(plan.fingerprint)
            missing = is_stock_signature(text.tail)
            if request.dry_run:
                kept = self._desk.keep(session, before, found.row.summary.key)
                return plan, Delivery(
                    SendStatus.DRY_RUN,
                    page.subject,
                    False,
                    kept.key,
                    (DRY_RUN_NOTE,),
                    signature_missing=missing,
                )
            label = self._dispatcher.labels.apply(session, plan, keep_carried=True)
            session.adopt_baseline(text.tail)
            writer = self._dispatcher.writer
            subject = writer.check(session, plan, Written(label, page.attachments))
            observation = self._dispatcher.press(ui, session, plan, subject, deadline)
        delivery = tracker.confirm(plan, subject, observation, known, deadline)
        return plan, replace(delivery, label=label, signature_missing=missing)

    def _plan(
        self, request: DraftSend, wanted: ExpectedRecipients, page: DraftPage, text: DraftText
    ) -> SendPlan:
        if not canonical_text(text.own):
            raise ComposeError(NO_TEXT)
        review = self._planner.review(
            Draft(
                channel=Channel.EMAIL,
                body=text.own,
                subject=page.subject,
                sender_account=self._deps.owner_email() or "",
                recipients=wanted.everyone(),
            )
        )
        if canonical_text(review.draft.body) != canonical_text(text.own) or (
            review.draft.subject != page.subject
        ):
            fixes = ", ".join(str(fix.to_record()) for fix in review.fixes)
            raise ComposeError(NEEDS_REWRITE.format(fixes=fixes[:200]))
        plan = SendPlan(
            review=review,
            expected=wanted,
            typed=ExpectedRecipients((), (), ()),
            subject=page.subject,
            fingerprint=send_fingerprint(
                "send", wanted.everyone(), page.subject, review.draft.body
            ),
            allow_duplicate=request.allow_duplicate,
            dry_run=request.dry_run,
            options=MailOptions(send_at=request.send_at),
            extra={"attachments": list(page.attachments)} if page.attachments else {},
        )
        return self._planner.finish(plan)


def require_nothing_below(text: DraftText, signature: str) -> None:
    extra = text_below(text.tail, signature)
    if extra:
        raise ComposeError(TEXT_BELOW.format(start=extra[:120]))


def require_same(page: DraftPage, request: DraftSend, wanted: ExpectedRecipients) -> None:
    differences = [
        f"{field.value} is {list(shown)}"
        for field, shown, asked in (
            (RecipientField.TO, page.to, wanted.to),
            (RecipientField.CC, page.cc, wanted.cc),
            (RecipientField.BCC, page.bcc, wanted.bcc),
        )
        if sorted(map(normalize_email, shown)) != sorted(map(normalize_email, asked))
    ]
    if composed(page.subject.strip()) != composed(request.subject.strip()):
        differences.append(f"the subject is {page.subject[:200]!r}")
    if not same_names(page.attachments, request.attachments):
        differences.append(f"the attachments are {list(page.attachments)}")
    if differences:
        raise ComposeError(
            f"the draft is not what you named, so nothing was sent: {'; '.join(differences)}"
        )
