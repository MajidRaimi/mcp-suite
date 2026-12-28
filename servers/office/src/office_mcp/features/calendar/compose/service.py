from __future__ import annotations

from collections.abc import Callable
from dataclasses import replace
from datetime import datetime

from office_mcp.features.calendar.compose.cancel import CancelStage
from office_mcp.features.calendar.compose.clock import ClockReading
from office_mcp.features.calendar.compose.delete import DeleteStage
from office_mcp.features.calendar.compose.desk import ComposeDeps, EventDesk
from office_mcp.features.calendar.compose.editor import SAVE_LABELS, SEND_LABELS, EventForm
from office_mcp.features.calendar.compose.models import (
    Cancellation,
    EventChanges,
    EventPlan,
    EventScope,
    FormReading,
    RepeatRule,
    WriteResult,
    WriteStatus,
)
from office_mcp.features.calendar.compose.options import NOT_PRESSED
from office_mcp.features.calendar.compose.page import (
    Section,
    has_join_block,
    is_occurrence,
)
from office_mcp.features.calendar.compose.repeat import next_date
from office_mcp.features.calendar.compose.verify import (
    created_mismatches,
    expected_after,
    plan_mismatches,
    reading_mismatches,
    require_same,
    updated_mismatches,
    with_options_of,
    without_owner,
)
from office_mcp.features.calendar.identity import span_of
from office_mcp.features.calendar.models import CalendarEvent
from office_mcp.shared.drafts import Channel, Draft, Review
from office_mcp.shared.errors import (
    ActionNotVerifiedError,
    CleanupError,
    DuplicateSendError,
    OfficeError,
    SendRefusedError,
    TargetError,
    error_text,
)
from office_mcp.shared.runner import Deadline
from office_mcp.shared.scope import ScopeOptions

COMPOSE_OPTIONS = ScopeOptions(foreground=True)
DRY_RUN = "dry run: the form was filled in, read back and discarded; nothing was sent or saved"
DRY_CANCEL = (
    "dry run: the event was opened and read and nothing was pressed; the cancellation step "
    "itself was not opened"
)
OPTIONS_NOT_TRIED = (
    "Teams saves show_as, reminder_minutes and private the moment they are chosen, so those were "
    "not tried"
)
CHECK_CALENDAR = "check the event in Teams before doing anything else, and do not retry"
NO_TEAMS_LINK = (
    "this is a normal event without a Teams link, because teams_meeting was false; tell the owner"
)
NO_JOIN_LINK = "the event is a Teams meeting, but its text did not show the join link yet"
LINK_LOOKS = 4
LINK_GAP = 3.0
STILL_THERE = "the calendar still shows the event, or did not show the week completely"
NOT_SEEN_AGAIN = (
    "the event was saved, but its second date is not in the calendar; check that it repeats"
)
UNREAD_CREATED = (
    "the event is in the calendar at that time, but it could not be opened again to compare it "
    "({reason})"
)
SCOPE_NEEDED = (
    "this event repeats; pass scope=occurrence for this one only or scope=series for all of "
    "them. Nothing was sent."
)
NOT_RECURRING = "this event does not repeat, so scope=series cannot be used; nothing was sent"
NOBODY_TO_TELL = (
    "this event has no attendees, so nobody would get the message; leave `message` out to delete "
    "the event. Nothing was deleted."
)
DRY_DELETE = (
    "dry run: the event has no attendees and shows a Delete button; it was opened and read and "
    "nothing was pressed"
)
DELETED = "the event had no attendees and was deleted; it is gone from the calendar"
REPEATING_DELETE = (
    "deleting a repeating event without attendees is not supported here, because it could remove "
    "the whole series; delete it in Teams. Nothing was deleted."
)


def unconfirmed(detail: str, form: FormReading | None = None) -> WriteResult:
    return WriteResult(WriteStatus.UNCONFIRMED, f"{detail}; {CHECK_CALENDAR}", form)


def lasting_id(desk: EventDesk, event: CalendarEvent, shown: FormReading) -> str:
    guests = without_owner(shown.attendees, desk.owner)
    return desk.settled_id(event) if guests else event.id


def with_join_link(result: WriteResult, saved: FormReading) -> WriteResult:
    if not saved.teams_meeting or saved.join_url:
        return replace(result, join_url=saved.join_url)
    return replace(result, warnings=(*result.warnings, NO_JOIN_LINK))


def final_labels(shown: FormReading) -> frozenset[str]:
    return SEND_LABELS if shown.attendees else SAVE_LABELS


def require_scope(repeats: bool, scope: EventScope | None) -> None:
    if repeats and scope is None:
        raise TargetError(SCOPE_NEEDED)
    if not repeats and scope is EventScope.SERIES:
        raise TargetError(NOT_RECURRING)


class EventWriter:
    def __init__(self, deps: ComposeDeps) -> None:
        self._deps = deps

    def create(self, plan: EventPlan, deadline: Deadline) -> WriteResult:
        self._deps.recipients.require_emails(plan.attendees)
        review = self._review(plan.subject, plan.body)
        checked = replace(plan, subject=review.draft.subject, body=review.draft.body)
        result = self._run(lambda desk: self._create(desk, checked, review), deadline)
        plain = bool(plan.attendees) and not plan.teams_meeting
        warnings = (*result.warnings, *((NO_TEAMS_LINK,) if plain else ()))
        return replace(result, review=review, warnings=warnings)

    def update(self, changes: EventChanges, deadline: Deadline) -> WriteResult:
        self._deps.recipients.require_emails((*changes.add_required, *changes.add_optional))
        review = self._review(changes.subject or "", changes.body or "")
        checked = replace(
            changes,
            subject=None if changes.subject is None else review.draft.subject,
            body=None if changes.body is None else review.draft.body,
        )
        result = self._run(lambda desk: self._update(desk, checked), deadline)
        return replace(result, review=review)

    def cancel(self, request: Cancellation, deadline: Deadline) -> WriteResult:
        review = self._review("", request.message)
        checked = replace(request, message=review.draft.body)
        result = self._run(lambda desk: self._cancel(desk, checked), deadline)
        return replace(result, review=review)

    def _review(self, subject: str, body: str) -> Review:
        draft = Draft(channel=Channel.RSVP, body=body, subject=subject)
        return self._deps.guard.require_clean(draft)

    def _run(self, work: Callable[[EventDesk], WriteResult], deadline: Deadline) -> WriteResult:
        scope = self._deps.scope(COMPOSE_OPTIONS)
        results: list[WriteResult] = []
        try:
            with scope as entered:
                results.append(work(EventDesk(self._deps, entered, deadline)))
        except CleanupError as failure:
            if not results:
                raise
            warnings = (*results[0].warnings, error_text(failure))
            results[0] = replace(results[0], warnings=warnings)
        return replace(results[0], focus=entered.focus)

    def _create(self, desk: EventDesk, plan: EventPlan, review: Review) -> WriteResult:
        desk.show_complete(plan.span.first_day)
        before = desk.seen
        existing = desk.matching(plan.subject, plan.span)
        if existing:
            raise DuplicateSendError(
                f"the calendar already has {plan.subject!r} at that time (event "
                f"{existing[0].id}), so nothing was sent"
            )
        form = desk.form()
        form.open_new()
        form.fill(plan)
        shown = form.read()
        require_same(plan_mismatches(plan, shown))
        if plan.rule is not None:
            shown = self._repeat(form, plan, plan.rule, shown)
        self._deps.guard.verify_written(review.draft, shown.body, shown.title)
        if plan.dry_run:
            form.discard()
            return WriteResult(WriteStatus.DRY_RUN, DRY_RUN, shown, rule=plan.rule)

        def confirm() -> WriteResult:
            event = desk.await_event(plan.subject, plan.span, before)
            if event is None:
                return unconfirmed(
                    "the form closed but the calendar does not show the event", shown
                )
            repeats = plan.rule is None or self._repeats(desk, plan, plan.rule)
            created = self._confirm_created(desk, event, shown)
            return created if plan.rule is None else repeating(created, plan.rule, repeats)

        return self._commit(desk, form, shown, confirm)

    def _repeat(
        self, form: EventForm, plan: EventPlan, rule: RepeatRule, shown: FormReading
    ) -> FormReading:
        shape = form.clock.sure_shape()
        if shape is None:
            raise ActionNotVerifiedError(
                "could not tell how the event form writes dates, so the event was not made "
                "repeating; nothing was sent"
            )
        form.repeating.write(rule, plan.span, shape)
        again = form.read_with(ClockReading(shown.span, shown.zone_offset))
        require_same(plan_mismatches(plan, again))
        form.repeating.require_shown(rule, plan.span, shape)
        return again

    @staticmethod
    def _repeats(desk: EventDesk, plan: EventPlan, rule: RepeatRule) -> bool:
        first = plan.span
        second = first.shifted_to(
            datetime.combine(next_date(rule, first.first_day), first.start.timetz())
        )
        desk.show(second.first_day)
        found = desk.await_event(plan.subject, second, ()) is not None
        desk.show(first.first_day)
        return found

    def _update(self, desk: EventDesk, changes: EventChanges) -> WriteResult:
        event, form = self._open(desk, changes.event_id, changes.scope)
        before = form.read()
        self._deps.recipients.require_emails(before.addresses)
        wanted = expected_after(before, changes)
        if not reading_mismatches(before, wanted):
            form.discard()
            return WriteResult(
                WriteStatus.UNCHANGED, "the event already looks like that", before, event.id
            )
        edited = with_options_of(wanted, before)
        rewritten = bool(reading_mismatches(before, edited))
        self._apply(form, before, edited, changes)
        filled = form.read()
        require_same(reading_mismatches(edited, filled))
        shown = with_options_of(filled, wanted)
        if changes.dry_run:
            form.discard()
            detail = DRY_RUN if wanted == edited else f"{DRY_RUN}; {OPTIONS_NOT_TRIED}"
            return WriteResult(WriteStatus.DRY_RUN, detail, filled, event.id)
        others = tuple(item for item in desk.seen if item.id != event.id)

        def leave() -> None:
            self._choose_options(form, filled, wanted)
            if rewritten or form.asks_to_save():
                self._require_unchanged(form, shown)
                form.press_final(final_labels(shown))
            else:
                form.discard()

        return self._commit(
            desk,
            form,
            shown,
            lambda: self._confirm_update(desk, changes, event, shown, others),
            leave,
        )

    def _open(
        self, desk: EventDesk, event_id: str, scope: EventScope | None
    ) -> tuple[CalendarEvent, EventForm]:
        event, button = desk.locate(event_id)
        if event.recurring:
            require_scope(True, scope)
        card = desk.open_card(button, event)
        form = desk.form()
        opened = form.open_existing(card, event)
        if event.recurring and not is_occurrence(opened):
            raise SendRefusedError(
                "Teams did not show whether this is one occurrence or the whole series; "
                "nothing was sent"
            )
        require_scope(is_occurrence(opened), scope)
        if scope is EventScope.SERIES:
            form.show_series()
        return event, form

    def _apply(
        self, form: EventForm, before: FormReading, wanted: FormReading, changes: EventChanges
    ) -> None:
        if changes.subject is not None and wanted.title != before.title:
            form.write_title(wanted.title)
        form.people.remove(changes.remove)
        form.people.add(Section.REQUIRED, changes.add_required)
        form.people.add(Section.OPTIONAL, changes.add_optional)
        form.set_teams(wanted.teams_meeting)
        if wanted.location != before.location:
            form.place.write(wanted.location)
        if wanted.body != before.body:
            if has_join_block(form.current()):
                raise SendRefusedError(
                    "the event text holds the Teams join details, and replacing it would remove "
                    "them; change the text in Teams. Nothing was sent."
                )
            form.write_body(wanted.body)
        if wanted.span != before.span:
            form.clock.write(wanted.span)

    def _choose_options(self, form: EventForm, shown: FormReading, wanted: FormReading) -> None:
        if with_options_of(shown, wanted) == shown:
            return
        form.uncertain = True
        try:
            if wanted.show_as is not None:
                form.options.choose_show_as(wanted.show_as)
            if wanted.reminder_minutes is not None:
                form.options.choose_reminder(wanted.reminder_minutes)
            if wanted.private is not None:
                form.options.choose_privacy(wanted.private)
        except OfficeError as failure:
            if not form.options.chosen:
                form.uncertain = False
                raise
            raise ActionNotVerifiedError(
                f"{form.options.progress()}; the rest was not saved: {error_text(failure)}"
            ) from failure

    def _require_unchanged(self, form: EventForm, shown: FormReading) -> None:
        if not form.options.chosen:
            return
        problems = reading_mismatches(shown, form.read())
        if problems:
            raise ActionNotVerifiedError(
                f"{form.options.progress()}; after that the form no longer showed the other "
                f"changes, so they were discarded and {NOT_PRESSED}: {'; '.join(problems)}"
            )

    def _confirm_created(
        self, desk: EventDesk, event: CalendarEvent, shown: FormReading
    ) -> WriteResult:
        notified = shown.addresses
        event_id = lasting_id(desk, event, shown)
        try:
            saved = self._read_saved(desk, event, None, shown.teams_meeting)
        except OfficeError as failure:
            detail = UNREAD_CREATED.format(reason=error_text(failure))
            if notified:
                detail += "; the form listed these attendees when Send was pressed"
            return WriteResult(WriteStatus.CREATED, detail, shown, event_id, notified=notified)
        problems = created_mismatches(shown, saved, desk.owner)
        if problems:
            differs = f"the saved event differs: {'; '.join(problems)}"
            return replace(unconfirmed(differs, shown), event_id=event_id)
        detail = "the event is in the calendar and was read back" + (
            "; invitations were sent" if notified else "; it has no attendees"
        )
        result = WriteResult(WriteStatus.CREATED, detail, shown, event_id, notified=notified)
        return with_join_link(result, saved)

    def _read_saved(
        self, desk: EventDesk, event: CalendarEvent, scope: EventScope | None, online: bool
    ) -> FormReading:
        saved = self._read_again(desk, event, scope)
        looks = 1
        while online and not saved.join_url and looks < LINK_LOOKS and desk.can_look_again():
            try:
                desk.waiter.sleep(LINK_GAP)
                saved = self._read_again(desk, event, scope)
            except OfficeError:
                return saved
            looks += 1
        return saved

    def _read_again(
        self, desk: EventDesk, event: CalendarEvent, scope: EventScope | None
    ) -> FormReading:
        button = desk.button_of(event)
        if button is None:
            raise ActionNotVerifiedError("the event could not be opened again")
        card = desk.open_card(button, event)
        again = desk.form()
        again.open_existing(card, event)
        if scope is EventScope.SERIES:
            again.show_series()
        reading = again.read()
        again.discard()
        return reading

    def _confirm_update(
        self,
        desk: EventDesk,
        changes: EventChanges,
        event: CalendarEvent,
        shown: FormReading,
        others: tuple[CalendarEvent, ...],
    ) -> WriteResult:
        span = span_of(event) if changes.scope is EventScope.SERIES else shown.span
        desk.show(span.first_day)
        found = desk.await_event(shown.title, span, others)
        if found is None:
            return unconfirmed("the form closed but the calendar does not show the change", shown)
        event_id = lasting_id(desk, found, shown)
        try:
            saved = self._read_saved(desk, found, changes.scope, shown.teams_meeting)
        except OfficeError as failure:
            detail = UNREAD_CREATED.format(reason=error_text(failure))
            return replace(unconfirmed(detail, shown), event_id=event_id)
        problems = updated_mismatches(shown, saved)
        if problems:
            differs = f"the saved event differs: {'; '.join(problems)}"
            return replace(unconfirmed(differs, shown), event_id=event_id)
        notified = shown.addresses
        detail = "the change was saved and read back" + (
            "; Teams sent the update to the attendees it chose" if notified else ""
        )
        plain = changes.teams_meeting is False and bool(notified)
        warnings = (NO_TEAMS_LINK,) if plain else ()
        result = WriteResult(
            WriteStatus.UPDATED, detail, shown, event_id, notified=notified, warnings=warnings
        )
        return with_join_link(result, saved)

    def _cancel(self, desk: EventDesk, request: Cancellation) -> WriteResult:
        event, form = self._open(desk, request.event_id, request.scope)
        shown = form.read()
        if not shown.attendees:
            return self._delete(desk, form, event, shown, request)
        self._deps.recipients.require_emails(shown.addresses)
        offered = form.offers_final()
        if offered:
            raise SendRefusedError(
                f"the event form already offers {offered!r} before anything was changed, so "
                "a cancellation could be mistaken for an update; nothing was sent"
            )
        stage = CancelStage(self._deps.form, self._deps.waiter, form)
        stage.require_button()
        if request.dry_run:
            form.discard()
            return WriteResult(WriteStatus.DRY_RUN, DRY_CANCEL, shown, event.id)
        desk.require_time()
        before = desk.seen
        try:
            stage.open()
            stage.write(request.message)
            stage.send()
            with desk.checking():
                if not form.closed():
                    return unconfirmed(f"Teams still shows: {form.shown_labels()}", shown)
                if not desk.await_gone(event, before):
                    return unconfirmed(STILL_THERE, shown)
        except OfficeError as failure:
            if not form.may_have_sent:
                raise
            return unconfirmed(error_text(failure), shown)
        return WriteResult(
            WriteStatus.CANCELED,
            "the event is gone from the calendar and the cancellation was sent",
            shown,
            event.id,
            notified=shown.addresses,
        )

    def _delete(
        self,
        desk: EventDesk,
        form: EventForm,
        event: CalendarEvent,
        shown: FormReading,
        request: Cancellation,
    ) -> WriteResult:
        if request.message:
            raise TargetError(NOBODY_TO_TELL)
        series = request.scope is EventScope.SERIES
        if event.recurring or series or is_occurrence(form.current()):
            raise SendRefusedError(REPEATING_DELETE)
        stage = DeleteStage(self._deps.form, self._deps.waiter, form)
        stage.require_button()
        if request.dry_run:
            form.discard()
            return WriteResult(WriteStatus.DRY_RUN, DRY_DELETE, shown, event.id)
        desk.require_time()
        before = desk.seen
        try:
            stage.delete()
            with desk.checking():
                if not form.closed():
                    return unconfirmed(f"Teams still shows: {form.shown_labels()}", shown)
                if not desk.await_gone(event, before):
                    return unconfirmed(STILL_THERE, shown)
        except OfficeError as failure:
            if not form.may_have_sent:
                raise
            return unconfirmed(error_text(failure), shown)
        asked = f"; Teams asked {stage.asked!r}, which was confirmed" if stage.asked else ""
        return WriteResult(WriteStatus.DELETED, f"{DELETED}{asked}", shown, event.id)

    def _commit(
        self,
        desk: EventDesk,
        form: EventForm,
        shown: FormReading,
        confirm: Callable[[], WriteResult],
        leave: Callable[[], None] | None = None,
    ) -> WriteResult:
        desk.require_time()
        try:
            if leave is None:
                form.press_final(final_labels(shown))
            else:
                leave()
            with desk.checking():
                if not form.closed():
                    return unconfirmed(
                        f"the form is still open and shows: {form.shown_labels()}", shown
                    )
                return confirm()
        except OfficeError as failure:
            if not form.may_have_sent:
                raise
            return unconfirmed(error_text(failure), shown)


def repeating(created: WriteResult, rule: RepeatRule, repeats: bool) -> WriteResult:
    if not created.ok:
        return replace(created, rule=rule)
    if repeats:
        return replace(created, detail=f"{created.detail}; it repeats", rule=rule)
    return replace(
        unconfirmed(NOT_SEEN_AGAIN, created.form),
        event_id=created.event_id,
        notified=created.notified,
        rule=rule,
    )
