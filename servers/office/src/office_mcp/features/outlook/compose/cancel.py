from __future__ import annotations

from collections.abc import Sequence

from office_mcp.features.outlook.compose.delivery import Tracker
from office_mcp.features.outlook.compose.deps import ComposeDeps
from office_mcp.features.outlook.compose.gateway import ComposeSurface
from office_mcp.features.outlook.compose.matching import clock_of, look_alikes
from office_mcp.features.outlook.compose.places import DRAFT_FOLDERS
from office_mcp.features.outlook.compose.planning import require_key
from office_mcp.features.outlook.compose.session import run_scoped
from office_mcp.features.outlook.compose.undo import CancelResult
from office_mcp.features.outlook.compose.waiting_mail import DraftLook
from office_mcp.features.outlook.compose.writer import SEND_SCOPE
from office_mcp.features.outlook.models import Row
from office_mcp.features.outlook.rows import FolderLocator
from office_mcp.shared.errors import (
    ActionNotVerifiedError,
    AmbiguousTargetError,
    ElementNotFoundError,
    OfficeError,
    TargetError,
)

NOTICE_SECONDS = 6.0
EDITOR_SECONDS = 5.0
STILL_MAYBE = "The mail may still be scheduled. Look in Drafts before its time comes"
RELIST_SECONDS = 8.0
UNPROVEN_CANCEL = (
    "Cancel Send was pressed, but Outlook did not show the mail as an ordinary draft afterwards. "
    f"{STILL_MAYBE}"
)
KEY_LOST = (
    "the mail no longer shows as scheduled, but its new row in Drafts was not found; list Drafts "
    "for its key"
)
MOVED_ON = "Outlook showed another mail just before Cancel Send, so nothing was pressed"
LOOKS_THE_SAME = (
    "Drafts holds another mail with the same subject and text, and it is not certain which one is "
    "on screen, so nothing was cancelled; cancel it in Outlook on the Mac"
)
NOT_SCHEDULED = (
    "this mail is not scheduled, so there is nothing to cancel; an ordinary draft is changed with "
    "outlook_draft_save and deleted with outlook_delete"
)


class CancelScheduled:
    def __init__(self, deps: ComposeDeps, tracker: Tracker) -> None:
        self._deps = deps
        self._tracker = tracker
        self._look = DraftLook(deps)

    def cancel(self, key: str) -> CancelResult:
        require_key(key)
        self._deps.notices.take()
        scoped = run_scoped(self._deps.scope, SEND_SCOPE, lambda _ui: self._cancel_in_scope(key))
        row = scoped.value
        return CancelResult(
            key=row.summary.key,
            replaces=key,
            title=row.summary.title,
            focus=scoped.focus,
            notes=(*scoped.notes, *self._deps.notices.take()),
        )

    def _cancel_in_scope(self, key: str) -> Row:
        row = self._deps.rows.refresh(key, FolderLocator(DRAFT_FOLDERS[0]))
        drafts = self._tracker.drafts()
        before = frozenset(other.summary.key for other in drafts)
        self._deps.gateway.show_row(row.node)
        self._require_scheduled()
        self._require_alone(row, look_alikes(row, drafts))
        if not self._deps.gateway.shows_row(row.node):
            raise ElementNotFoundError(MOVED_ON)
        self._press_cancel_send()
        editor = self._proven_editor(row)
        self._deps.sends.release_scheduled(self._deps.gateway.subject(editor))
        found = self._tracker.leave_and_find(editor, before, row.summary.key)
        if found is None:
            raise ActionNotVerifiedError(KEY_LOST)
        return found

    def _require_alone(self, row: Row, rivals: Sequence[Row]) -> None:
        if not rivals:
            return
        shown = self._deps.gateway.shown_clock()
        clocks = [clock_of(rival.summary.time_label) for rival in rivals]
        if shown and shown == clock_of(row.summary.time_label) and shown not in clocks:
            return
        raise AmbiguousTargetError(
            LOOKS_THE_SAME, [row.summary.key, *(rival.summary.key for rival in rivals)]
        )

    def _press_cancel_send(self) -> None:
        try:
            self._deps.schedule.cancel_send()
        except OfficeError as error:
            error.add_note(STILL_MAYBE)
            raise

    def _require_scheduled(self) -> None:
        schedule = self._deps.schedule
        shown = self._deps.waiter.until(lambda: bool(schedule.scheduled_notice()), NOTICE_SECONDS)
        if shown is None:
            raise TargetError(NOT_SCHEDULED)

    def _proven_editor(self, row: Row) -> ComposeSurface:
        try:
            editor = self._own_editor(row) or self._reopened(row)
        except OfficeError as error:
            error.add_note(STILL_MAYBE)
            raise
        if editor is None:
            raise ActionNotVerifiedError(UNPROVEN_CANCEL)
        return editor

    def _own_editor(self, row: Row) -> ComposeSurface | None:
        gateway = self._deps.gateway
        editor = self._deps.waiter.until(
            lambda: next(
                (
                    surface
                    for surface in gateway.surfaces()
                    if surface.inline
                    and gateway.is_loaded(surface)
                    and not self._deps.schedule.scheduled_notice()
                ),
                None,
            ),
            EDITOR_SECONDS,
        )
        if editor is None or gateway.shows_row(row.node):
            return editor
        self._tracker.leave(editor)
        return None

    def _reopened(self, row: Row) -> ComposeSurface | None:
        listed = self._deps.waiter.until(lambda: self._listed_again(row), RELIST_SECONDS)
        return self._look.open(listed).surface if listed is not None else None

    def _listed_again(self, row: Row) -> Row | None:
        wanted = (row.summary.title, row.summary.preview)
        same = [
            other
            for other in self._tracker.drafts()
            if (other.summary.title, other.summary.preview) == wanted
        ]
        return same[0] if len(same) == 1 else None
