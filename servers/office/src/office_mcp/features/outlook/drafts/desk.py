from __future__ import annotations

from collections.abc import Callable, Iterator
from contextlib import contextmanager, suppress
from dataclasses import replace

from office_mcp.features.outlook.compose.delivery import Tracker
from office_mcp.features.outlook.compose.deps import ComposeDeps
from office_mcp.features.outlook.compose.gateway import ComposeSurface
from office_mcp.features.outlook.compose.matching import look_alikes
from office_mcp.features.outlook.compose.places import DRAFT_FOLDERS
from office_mcp.features.outlook.compose.session import ComposeSession
from office_mcp.features.outlook.drafts.memory import DraftMemory, FoundDraft, same_content
from office_mcp.features.outlook.drafts.models import DraftPage
from office_mcp.features.outlook.drafts.reader import DraftReader, at_key
from office_mcp.features.outlook.models import Row
from office_mcp.features.outlook.rows import FolderLocator
from office_mcp.shared.errors import (
    ActionNotVerifiedError,
    AmbiguousTargetError,
    ComposeError,
    OfficeError,
    TargetError,
    TargetNotFoundError,
)

SCHEDULED = (
    "this mail is scheduled, so it was left alone; take it back first with outlook_undo_send and "
    "its key"
)
UNSURE_SAVED = "The draft may be in Drafts or still open in Outlook. Nothing was sent"
CHANGED_SINCE = (
    "the draft was changed since this server saved it, so it was left alone; list Drafts and read "
    "it again"
)
LOOKS_THE_SAME = (
    "Drafts holds another mail with the same subject and the same start of its text, and Outlook "
    "does not show which one is open, so nothing was changed or sent; delete the one that is not "
    "needed, or finish it in Outlook"
)
PARTLY_CHANGED = (
    "the draft may already hold part of the change; read it again before you change or send it"
)


class DraftDesk:
    def __init__(self, deps: ComposeDeps, tracker: Tracker, reader: DraftReader) -> None:
        self._deps = deps
        self._tracker = tracker
        self._reader = reader
        self._memory = DraftMemory()

    def find(self, key: str) -> FoundDraft:
        try:
            return FoundDraft(self._deps.rows.refresh(key, FolderLocator(DRAFT_FOLDERS[0])))
        except TargetNotFoundError:
            moved = self._memory.find_moved(key, self._tracker.drafts())
            if moved is None:
                raise
            return moved

    def again(self, found: FoundDraft) -> FoundDraft:
        locator = FolderLocator(DRAFT_FOLDERS[0])
        try:
            return replace(found, row=self._deps.rows.refresh(found.row.summary.key, locator))
        except TargetNotFoundError:
            before = found.row.summary
            same = [
                row
                for row in self._tracker.drafts()
                if (row.summary.title, row.summary.preview) == (before.title, before.preview)
            ]
            if len(same) != 1:
                raise
            return replace(found, row=same[0])

    def require_alone(self, row: Row) -> None:
        rivals = look_alikes(row, self._tracker.drafts())
        if rivals:
            raise AmbiguousTargetError(
                LOOKS_THE_SAME, [row.summary.key, *(rival.summary.key for rival in rivals)]
            )

    @contextmanager
    def opened(self, found: FoundDraft, before: frozenset[str]) -> Iterator[ComposeSession]:
        row = found.row
        session = ComposeSession(
            self._deps.gateway, self._opener(row), self._deps.waiter, owned=False
        )
        try:
            with session:
                self._require_unchanged(session, found.saved)
                yield session
        except BaseException as error:
            if not session.committed and (key := self._leave_refused(session, before, row)):
                error.add_note(f"the key of the draft is now {key}")
            raise

    @contextmanager
    def changing(self) -> Iterator[None]:
        try:
            yield
        except OfficeError as error:
            error.add_note(PARTLY_CHANGED)
            raise

    def page(self, session: ComposeSession) -> DraftPage:
        return self._reader.page(session.surface, "")

    def keep(self, session: ComposeSession, before: frozenset[str], old_key: str = "") -> DraftPage:
        page = self.page(session)
        try:
            found = self._tracker.leave_and_find(session.surface, before, old_key)
        except OfficeError as error:
            raise ActionNotVerifiedError(UNSURE_SAVED) from error
        if found is None:
            raise ActionNotVerifiedError(UNSURE_SAVED)
        self._memory.remember(found.summary, page)
        return at_key(page, found.summary.key)

    def _require_unchanged(self, session: ComposeSession, saved: DraftPage | None) -> None:
        if saved is not None and not same_content(saved, self.page(session)):
            raise TargetError(CHANGED_SINCE)

    def _opener(self, row: Row) -> Callable[[], ComposeSurface]:
        def open_row() -> ComposeSurface:
            try:
                return self._deps.gateway.open_draft(row.node)
            except ComposeError as error:
                if self._deps.schedule.scheduled_notice():
                    raise TargetError(SCHEDULED) from error
                raise

        return open_row

    def _leave_refused(self, session: ComposeSession, before: frozenset[str], row: Row) -> str:
        with suppress(OfficeError):
            found = self._tracker.leave_and_find(session.surface, before, row.summary.key)
            return found.summary.key if found is not None else ""
        return ""
