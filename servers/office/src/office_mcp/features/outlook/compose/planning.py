from __future__ import annotations

from dataclasses import dataclass, field, replace
from datetime import datetime
from typing import Any

from office_mcp.features.outlook.compose.attachments import UploadFile
from office_mcp.features.outlook.compose.deps import ComposeDeps
from office_mcp.features.outlook.compose.gateway import RecipientField, ReplyKind
from office_mcp.features.outlook.compose.guard import send_fingerprint
from office_mcp.features.outlook.compose.labels import LabelChoice
from office_mcp.features.outlook.compose.mails import ForwardMail, NewMail, ReplyMail
from office_mcp.features.outlook.compose.options import (
    NO_OPTIONS,
    MailOptions,
    validate_options,
)
from office_mcp.features.outlook.compose.recipients import (
    ExpectedRecipients,
    reply_recipients,
    require_distinct,
    validate_addresses,
)
from office_mcp.features.outlook.compose.schedule import parse_send_at
from office_mcp.features.outlook.compose.sensitivity import LabelPath, validate_sensitivity
from office_mcp.features.outlook.compose.verify import attached_subject, display_subject
from office_mcp.features.outlook.conversation import LatestMessage
from office_mcp.features.outlook.rows import KEYS_ONLY, is_key
from office_mcp.shared.drafts import Channel, Draft, Review
from office_mcp.shared.errors import ComposeError, TargetError

MAX_SUBJECT = 255
MAX_BODY = 20000


@dataclass(frozen=True)
class SendPlan:
    review: Review
    expected: ExpectedRecipients
    typed: ExpectedRecipients
    subject: str
    fingerprint: str
    allow_duplicate: bool
    dry_run: bool
    kind: ReplyKind | None = None
    key: str = ""
    original: LatestMessage | None = None
    folder: str | None = None
    sensitivity: LabelPath = ()
    label: LabelChoice = field(default_factory=LabelChoice)
    options: MailOptions = NO_OPTIONS
    files: tuple[UploadFile, ...] = ()
    send_at: datetime | None = None
    as_attachment: bool = False
    extra: dict[str, Any] = field(default_factory=dict)

    @property
    def match_subject(self) -> str:
        if self.kind is None or self.original is None:
            return self.subject
        if self.as_attachment:
            return attached_subject(self.original.subject)
        return display_subject(self.kind, self.original.subject)


class Planner:
    def __init__(self, deps: ComposeDeps) -> None:
        self._deps = deps

    def finish(self, plan: SendPlan) -> SendPlan:
        options = validate_options(plan.options)
        files = self._deps.uploads.resolve(options.attachments)
        contents = "".join(f"\n{file.name}:{file.size}" for file in files)
        shown = {"attachments": [file.to_record() for file in files]} if files else {}
        return replace(
            plan,
            sensitivity=validate_sensitivity(plan.sensitivity),
            files=files,
            send_at=parse_send_at(options.send_at, self._deps.now()),
            fingerprint=f"{plan.fingerprint}{contents}",
            extra={**plan.extra, **shown, **options.to_record()},
        )

    def new(self, mail: NewMail, partial: bool = False) -> SendPlan:
        to = validate_addresses(RecipientField.TO, mail.to, 0 if partial else 1)
        cc = validate_addresses(RecipientField.CC, mail.cc, 0)
        bcc = validate_addresses(RecipientField.BCC, mail.bcc, 0)
        require_distinct((*to, *cc, *bcc))
        subject = "" if partial and not mail.subject.strip() else validate_subject(mail.subject)
        body = validate_body(mail.body, required=not partial)
        expected = ExpectedRecipients(to=to, cc=cc, bcc=bcc)
        review = self.review(
            Draft(
                channel=Channel.EMAIL,
                body=body,
                subject=subject,
                sender_account=self._deps.owner_email() or "",
                recipients=expected.everyone(),
                allow_language_mismatch=mail.allow_language_mismatch,
            )
        )
        return SendPlan(
            review=review,
            expected=expected,
            typed=expected,
            subject=review.draft.subject,
            fingerprint=send_fingerprint(
                "send", expected.everyone(), review.draft.subject, review.draft.body
            ),
            allow_duplicate=mail.allow_duplicate,
            sensitivity=mail.sensitivity,
            dry_run=mail.dry_run,
            options=mail.options,
        )

    def reply(self, mail: ReplyMail) -> SendPlan:
        require_key(mail.key)
        cc = validate_addresses(RecipientField.CC, mail.cc, 0)
        bcc = validate_addresses(RecipientField.BCC, mail.bcc, 0)
        body = validate_body(mail.body, required=True)
        latest = self._deps.reader.latest_message(mail.key, mail.folder)
        owner = self._deps.owner_email()
        prefilled = reply_recipients(latest, owner, mail.reply_all)
        expected = ExpectedRecipients(prefilled, cc, bcc, merge_to_cc=mail.reply_all)
        require_distinct(expected.everyone())
        review = self._deps.guard.require_clean(
            Draft(
                channel=Channel.EMAIL,
                body=body,
                context=latest.body_top,
                context_author=latest.sender.name if latest.sender is not None else "",
                sender_account=owner or "",
                recipients=expected.everyone(),
                allow_language_mismatch=mail.allow_language_mismatch,
            )
        )
        kind = ReplyKind.REPLY_ALL if mail.reply_all else ReplyKind.REPLY
        return SendPlan(
            review=review,
            expected=expected,
            typed=ExpectedRecipients((), cc, bcc),
            subject="",
            fingerprint=send_fingerprint(
                f"{kind.value}:{mail.key}", expected.everyone(), "", review.draft.body
            ),
            allow_duplicate=mail.allow_duplicate,
            sensitivity=mail.sensitivity,
            dry_run=mail.dry_run,
            options=mail.options,
            kind=kind,
            key=mail.key,
            original=latest,
            folder=mail.folder or latest.folder or None,
            extra={
                "in_reply_to": {"key": mail.key, "subject": latest.subject},
                "recipients": {
                    "to": list(expected.to),
                    "cc": list(expected.cc),
                    "bcc": list(expected.bcc),
                },
            },
        )

    def forward(self, mail: ForwardMail) -> SendPlan:
        require_key(mail.key)
        to = validate_addresses(RecipientField.TO, mail.to, 1)
        cc = validate_addresses(RecipientField.CC, mail.cc, 0)
        bcc = validate_addresses(RecipientField.BCC, mail.bcc, 0)
        require_distinct((*to, *cc, *bcc))
        body = validate_body(mail.body, required=False)
        latest = self._deps.reader.latest_message(mail.key, mail.folder)
        expected = ExpectedRecipients(to=to, cc=cc, bcc=bcc)
        review = self.review(
            Draft(
                channel=Channel.EMAIL,
                body=body,
                sender_account=self._deps.owner_email() or "",
                recipients=expected.everyone(),
            )
        )
        return SendPlan(
            review=review,
            expected=expected,
            typed=expected,
            subject="",
            fingerprint=send_fingerprint(
                f"forward:{mail.key}", expected.everyone(), "", review.draft.body
            ),
            allow_duplicate=mail.allow_duplicate,
            sensitivity=mail.sensitivity,
            dry_run=mail.dry_run,
            options=mail.options,
            kind=ReplyKind.FORWARD,
            as_attachment=mail.as_attachment,
            key=mail.key,
            original=latest,
            folder=mail.folder or latest.folder or None,
            extra={"forwarded": {"key": mail.key, "subject": latest.subject}},
        )

    def review(self, draft: Draft) -> Review:
        if draft.body.strip():
            return self._deps.guard.require_clean(draft)
        version = self._deps.guard.review(draft).persona_version
        return Review(draft=draft, violations=(), fixes=(), persona_version=version)


def require_key(key: str) -> None:
    if not is_key(key):
        raise TargetError(KEYS_ONLY)


def validate_subject(subject: str) -> str:
    text = subject.strip()
    if not text or len(text) > MAX_SUBJECT:
        raise ComposeError(f"subject takes 1 to {MAX_SUBJECT} characters")
    if "\n" in text or "\r" in text:
        raise ComposeError("subject must be a single line")
    return text


def validate_body(body: str, required: bool) -> str:
    if len(body) > MAX_BODY:
        raise ComposeError(f"body takes at most {MAX_BODY} characters")
    if required and not body.strip():
        raise ComposeError("body must not be empty")
    return body
