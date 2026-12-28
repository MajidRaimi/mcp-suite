from __future__ import annotations

from collections.abc import Callable, Sequence
from dataclasses import dataclass, field
from datetime import datetime

from office_mcp.features.outlook.compose.deps import ComposeDeps
from office_mcp.features.outlook.compose.gateway import (
    ComposeSurface,
    RecipientField,
    ShownMail,
)
from office_mcp.features.outlook.compose.labels import LabelChoice
from office_mcp.features.outlook.compose.matching import mail_fit
from office_mcp.features.outlook.compose.options import Importance
from office_mcp.features.outlook.compose.people_fit import Fit
from office_mcp.features.outlook.compose.places import (
    DRAFT_FOLDERS,
    SENT_FOLDERS,
    all_drafts,
    leave_drafts,
    required_drafts,
)
from office_mcp.features.outlook.compose.planning import SendPlan
from office_mcp.features.outlook.compose.schedule import is_scheduled_for
from office_mcp.features.outlook.compose.session import Observation
from office_mcp.features.outlook.compose.untitled import UntitledDrafts
from office_mcp.features.outlook.compose.verify import (
    TOP_ROWS,
    drafted,
    new_matches,
    recent_duplicates,
)
from office_mcp.features.outlook.compose.waiting_mail import Outgoing, WaitingMail
from office_mcp.features.outlook.listing import shared_key
from office_mcp.features.outlook.models import Row, Summary
from office_mcp.features.outlook.rows import FolderLocator
from office_mcp.shared.errors import (
    ActionNotVerifiedError,
    ComposeError,
    DuplicateSendError,
    ElementNotFoundError,
    OfficeError,
    TargetNotFoundError,
    error_text,
)
from office_mcp.shared.results import SendStatus
from office_mcp.shared.runner import Deadline

NO_SENT_FOLDER = (
    "Outlook shows no Sent folder, so it could not be checked whether this mail already went out "
    "in the last 10 minutes and nothing was sent. Show the folder list in Outlook, or pass "
    "allow_duplicate=true to send without that check"
)
NO_DRAFTS_FOLDER = (
    "Outlook shows no Drafts folder, so it could not be checked whether this mail already waits "
    "there for its send time and nothing was sent. Show the folder list in Outlook, or pass "
    "allow_duplicate=true to send without that check"
)
OUTBOX_FOLDERS = ("Outbox",)
VERIFY_SECONDS = 10.0
OPEN_VERIFY_SECONDS = 3.0
DRAFT_WATCH_SECONDS = 8.0
CLOSE_SECONDS = 10.0
MIN_SECONDS_TO_SEND = 3.0
DRY_RUN_NOTE = (
    "dry run: nothing was sent; one empty mail was opened to look at the signature and discarded"
)
STILL_OPEN_NOTE = "the compose window was still open after Send"
IN_DRAFTS_NOTE = (
    "not sent, still in Drafts: Send was pressed and the mail closed, but it is not in Sent or the "
    "Outbox and a new copy stayed in Drafts; to send it again, delete that draft first and pass "
    "allow_duplicate=true"
)
UNSURE_DRAFT_NOTE = (
    "it is not in Sent or the Outbox and a copy is in Drafts, which does not prove that it was not "
    "sent: Outlook also saves a copy there while a mail is still going out"
)
NOT_FOUND_NOTE = "it was not found in Sent, the Outbox or Drafts"
CAN_UNDO_NOTE = (
    "Outlook holds the mail back for its undo delay, so you can still undo this with "
    "outlook_undo_send"
)
UNSURE_SCHEDULE_NOTE = (
    "The mail may be scheduled or already sent. Look in Drafts and Sent before trying again"
)
NO_ATTACHMENT_MARK_NOTE = (
    "the row in Sent does not show the attachment; open the sent mail to check"
)
NO_IMPORTANCE_MARK_NOTE = (
    "the row in Sent does not show the importance; open the sent mail to check"
)
RECEIPT_NOTE = (
    "a receipt was requested before Send; Outlook shows no proof of it on the sent mail, and the "
    "recipient may decline it"
)
SCHEDULE_SECONDS = 20.0
DRAFT_LIST_SECONDS = 8.0
STEADY_LISTINGS = 4
LEFT_OPEN = "the draft is saved but still open in Outlook; close it on the Mac. Nothing was sent"
NOTICE_SECONDS = 6.0
IMPORTANCE_FLAGS = {Importance.HIGH: "high priority", Importance.LOW: "low priority"}
KEPT_LABEL_NOTE = "kept the sensitivity label this mail already carried"


@dataclass(frozen=True)
class KnownRows:
    sent: frozenset[str]
    outbox: frozenset[str]
    drafts: frozenset[str]
    untitled: UntitledDrafts = field(default_factory=UntitledDrafts)


@dataclass(frozen=True)
class Delivery:
    status: SendStatus
    subject: str
    verified: bool
    message_ref: str
    notes: tuple[str, ...]
    label: LabelChoice = field(default_factory=LabelChoice)
    signature_missing: bool = False
    scheduled_for: str = ""


class Tracker:
    def __init__(self, deps: ComposeDeps) -> None:
        self._deps = deps
        self._waiting = WaitingMail(deps, self._leave_ordinary)

    def known_rows(self, mail: Outgoing, allow_duplicate: bool, own: str = "") -> KnownRows:
        if not allow_duplicate:
            self._waiting.refuse(self._required_drafts(), mail, own)
        drafts = self.drafts()
        outbox = self.top_rows(OUTBOX_FOLDERS)
        sent = self._sent_rows(allow_duplicate)
        if not allow_duplicate:
            self._refuse_duplicates(mail.subject, sent, outbox)
        return KnownRows(
            sent=frozenset(shared_key(row.summary) for row in sent),
            outbox=frozenset(shared_key(row.summary) for row in outbox),
            drafts=frozenset(shared_key(row.summary) for row in drafts),
            untitled=self.untitled(drafts),
        )

    def untitled(self, drafts: Sequence[Row]) -> UntitledDrafts:
        return UntitledDrafts.among(drafts, self._deps.cards)

    def drafts(self) -> list[Row]:
        return all_drafts(self._deps.rows)

    def _required_drafts(self) -> list[Row]:
        try:
            return required_drafts(self._deps.rows)
        except TargetNotFoundError as error:
            raise ComposeError(NO_DRAFTS_FOLDER) from error

    def _leave_ordinary(self, surface: ComposeSurface, row: Row, before: frozenset[str]) -> None:
        self.leave_and_find(surface, before, row.summary.key)

    def leave_and_find(
        self, surface: ComposeSurface, before: frozenset[str], old_key: str = ""
    ) -> Row | None:
        gateway = self._deps.gateway
        mail = ShownMail(
            gateway.subject(surface),
            gateway.body(surface),
            gateway.recipients(surface, RecipientField.TO).tokens,
        )
        self.leave(surface)
        return self.changed_draft(before, mail, old_key)

    def leave_drafts(self) -> None:
        leave_drafts(self._deps.rows)

    def draft_keys(self) -> frozenset[str]:
        return frozenset(row.summary.key for row in self.drafts())

    def changed_draft(
        self, before: frozenset[str], mail: ShownMail, old_key: str = ""
    ) -> Row | None:
        seen: list[Row] = []

        def settled() -> Row | None:
            found = pick_changed(self.drafts(), before, mail, old_key)
            if found is None or (seen and seen[-1].summary.key != found.summary.key):
                seen.clear()
            if found is not None:
                seen.append(found)
            return found if len(seen) >= STEADY_LISTINGS else None

        steady = self._deps.waiter.until(settled, DRAFT_LIST_SECONDS)
        return steady or (seen[-1] if seen else None)

    def leave(self, surface: ComposeSurface) -> None:
        gateway = self._deps.gateway
        if gateway.leave(surface):
            return
        for names in (SENT_FOLDERS, DRAFT_FOLDERS):
            self.top_rows(names)
            if not gateway.is_open(surface):
                return
        raise ActionNotVerifiedError(LEFT_OPEN)

    def _sent_rows(self, allow_missing: bool) -> list[Row]:
        try:
            return self.listed_rows(SENT_FOLDERS)
        except TargetNotFoundError as error:
            if allow_missing:
                return []
            raise ComposeError(NO_SENT_FOLDER) from error

    def _refuse_duplicates(self, subject: str, sent: list[Row], outbox: list[Row]) -> None:
        now = self._deps.now()
        if recent_duplicates(sent, subject, now) or recent_duplicates(outbox, subject, now):
            raise DuplicateSendError(
                f"a mail with the subject {subject[:120]!r} was sent in the last 10 minutes "
                "(Sent Items or Outbox); pass allow_duplicate=true only if it must go out again"
            )

    def outgoing_rows(self) -> list[Row]:
        outbox = self.top_rows(OUTBOX_FOLDERS)[:TOP_ROWS]
        return [*outbox, *self.top_rows(SENT_FOLDERS)[:TOP_ROWS]]

    def top_rows(self, names: tuple[str, ...]) -> list[Row]:
        try:
            return self.listed_rows(names)
        except TargetNotFoundError:
            return []

    def listed_rows(self, names: tuple[str, ...]) -> list[Row]:
        for name in names[:-1]:
            try:
                return self._deps.rows.rows(FolderLocator(name), enough_top_rows)
            except TargetNotFoundError:
                continue
        return self._deps.rows.rows(FolderLocator(names[-1]), enough_top_rows)

    def confirm(
        self,
        plan: SendPlan,
        subject: str,
        observation: Observation,
        known: KnownRows,
        deadline: Deadline,
    ) -> Delivery:
        if plan.send_at is not None:
            return self._confirm_scheduled(
                plan, subject, observation, known, plan.send_at, deadline
            )
        if observation.closed and self._can_undo():
            notes = (*observation.notes, CAN_UNDO_NOTE)
            return Delivery(SendStatus.SUBMITTED, subject, False, "", notes)
        closed = observation.closed
        notes = observation.notes if closed else (*observation.notes, STILL_OPEN_NOTE)
        try:
            found = self._gone_out(
                plan,
                subject,
                known,
                notes,
                VERIFY_SECONDS if closed else OPEN_VERIFY_SECONDS,
                deadline,
            )
            if found is not None:
                return found
            if self.new_draft(plan, subject, known) is None:
                notes = (*notes, NOT_FOUND_NOTE)
            elif not closed or deadline.remaining() < DRAFT_WATCH_SECONDS:
                notes = (*notes, UNSURE_DRAFT_NOTE)
            else:
                return self._watch_draft(plan, subject, known, notes, deadline)
        except OfficeError as error:
            notes = (*notes, f"could not check where the mail is now: {error_text(error)}")
        return Delivery(SendStatus.UNCONFIRMED, subject, False, "", notes)

    def _can_undo(self) -> bool:
        try:
            return self._deps.gateway.undo_send_enabled()
        except OfficeError:
            return False

    def _confirm_scheduled(
        self,
        plan: SendPlan,
        subject: str,
        observation: Observation,
        known: KnownRows,
        when: datetime,
        deadline: Deadline,
    ) -> Delivery:
        notes = observation.notes

        def scheduled_row() -> Row | None:
            row = self.new_draft(plan, subject, known)
            return row if row is not None and self._shows_schedule(row, when) else None

        try:
            row = self._until_shown(scheduled_row, min(SCHEDULE_SECONDS, deadline.remaining()))
            if row is not None:
                scheduled = when.astimezone(self._deps.now().tzinfo).isoformat(timespec="minutes")
                return Delivery(
                    SendStatus.SCHEDULED,
                    subject,
                    True,
                    row.summary.key,
                    notes,
                    scheduled_for=scheduled,
                )
        except OfficeError as error:
            notes = (*notes, f"could not check the scheduled mail: {error_text(error)}")
        return Delivery(SendStatus.UNCONFIRMED, subject, False, "", (*notes, UNSURE_SCHEDULE_NOTE))

    def _until_shown(self, look: Callable[[], Row | None], seconds: float) -> Row | None:
        failures: list[ElementNotFoundError] = []

        def attempt() -> Row | None:
            try:
                return look()
            except ElementNotFoundError as error:
                failures.append(error)
                return None

        shown = self._deps.waiter.until(attempt, seconds)
        if shown is None and failures:
            raise failures[-1]
        return shown

    def _shows_schedule(self, row: Row, when: datetime) -> bool:
        self._deps.gateway.show_row(row.node)
        shown = self._deps.waiter.until(
            lambda: is_scheduled_for(self._deps.schedule.scheduled_notice(), when.astimezone()),
            NOTICE_SECONDS,
        )
        return shown is not None

    def _gone_out(
        self,
        plan: SendPlan,
        subject: str,
        known: KnownRows,
        notes: tuple[str, ...],
        seconds: float,
        deadline: Deadline,
    ) -> Delivery | None:
        sent = self._deps.waiter.until(
            lambda: first_new(self.top_rows(SENT_FOLDERS), subject, known.sent),
            min(seconds, deadline.remaining()),
        )
        if sent is not None:
            notes = (*notes, *sent_marks(plan, sent.summary))
            return Delivery(SendStatus.SENT, subject, True, sent.summary.key, notes)
        queued = first_new(self.top_rows(OUTBOX_FOLDERS), subject, known.outbox)
        if queued is not None:
            return Delivery(SendStatus.SUBMITTED, subject, False, queued.summary.key, notes)
        return None

    def _watch_draft(
        self,
        plan: SendPlan,
        subject: str,
        known: KnownRows,
        notes: tuple[str, ...],
        deadline: Deadline,
    ) -> Delivery:
        late = self._gone_out(plan, subject, known, notes, DRAFT_WATCH_SECONDS, deadline)
        if late is not None:
            return late
        draft = self.new_draft(plan, subject, known)
        late = self._gone_out(plan, subject, known, notes, 0.0, deadline)
        if late is not None:
            return late
        if draft is None:
            return Delivery(SendStatus.UNCONFIRMED, subject, False, "", (*notes, UNSURE_DRAFT_NOTE))
        return Delivery(
            SendStatus.NOT_SENT, subject, True, draft.summary.key, (*notes, IN_DRAFTS_NOTE)
        )

    def new_draft(self, plan: SendPlan, subject: str, known: KnownRows) -> Row | None:
        rows = [
            row
            for row in self.top_rows(DRAFT_FOLDERS)[:TOP_ROWS]
            if shared_key(row.summary) not in known.drafts
        ]
        return drafted(rows, subject, plan.review.draft.body, self._deps.now())


def pick_changed(
    rows: Sequence[Row], before: frozenset[str], mail: ShownMail, old_key: str
) -> Row | None:
    fresh = [
        row
        for row in rows
        if row.summary.key not in before and mail_fit(row.summary, mail) is not Fit.OTHER
    ]
    found = fresh or [row for row in rows if old_key and row.summary.key == old_key]
    return found[0] if len(found) == 1 else None


def enough_top_rows(rows: Sequence[Row]) -> bool:
    return len(rows) > TOP_ROWS


def first_new(rows: list[Row], subject: str, known: frozenset[str]) -> Row | None:
    found = new_matches(rows, subject, known)
    return found[0] if found else None


def sent_marks(plan: SendPlan, summary: Summary) -> tuple[str, ...]:
    notes: list[str] = []
    wanted = plan.options.importance
    if plan.files and not summary.has_attachments:
        notes.append(NO_ATTACHMENT_MARK_NOTE)
    if wanted is not None and IMPORTANCE_FLAGS[wanted] not in summary.flags:
        notes.append(NO_IMPORTANCE_MARK_NOTE)
    if plan.options.receipts:
        notes.append(RECEIPT_NOTE)
    return tuple(notes)
