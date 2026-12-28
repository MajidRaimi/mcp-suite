from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass, replace
from typing import Protocol

from office_mcp.features.outlook.message_facts import (
    FactSource,
    details_from,
    sender_is_outside,
    shown_reactions,
)
from office_mcp.features.outlook.models import Email, MessageFacts, Row, Summary
from office_mcp.features.outlook.service import DRAFTS, OpenedEmail, OutlookService, PanePage
from office_mcp.shared.errors import ToolDisabledError
from office_mcp.shared.scope import UiScope

NO_DRAFT_READER = "this mail is a draft and this server cannot open drafts here; open it in Outlook"


class DraftContent(Protocol):
    @property
    def to(self) -> tuple[str, ...]: ...

    @property
    def cc(self) -> tuple[str, ...]: ...

    @property
    def bcc(self) -> tuple[str, ...]: ...

    @property
    def subject(self) -> str: ...

    @property
    def body(self) -> str: ...

    @property
    def attachments(self) -> tuple[str, ...]: ...

    @property
    def scheduled_for(self) -> str: ...

    @property
    def key(self) -> str: ...


class DraftSource(Protocol):
    def read(self, row: Row) -> DraftContent: ...


@dataclass(frozen=True)
class DraftMail:
    summary: Summary
    content: DraftContent


class MailReader:
    def __init__(
        self,
        core: OutlookService,
        source: FactSource,
        drafts: Callable[[], DraftSource] | None = None,
    ) -> None:
        self._core = core
        self._source = source
        self._drafts = drafts

    def bind_drafts(self, drafts: Callable[[], DraftSource]) -> None:
        self._drafts = drafts

    def is_draft(self, ref: str, folder: str | None) -> bool:
        return self._core.is_filed_in(ref, folder, DRAFTS)

    def read_draft(self, ref: str, folder: str | None) -> DraftMail:
        if self._drafts is None:
            raise ToolDisabledError(NO_DRAFT_READER)
        drafts = self._drafts()
        with self._core.scope(foreground=True):
            row = self._core.locate(ref, folder)
            content = drafts.read(row)
        return DraftMail(row.summary, content)

    def read(
        self, ref: str, folder: str | None, keep_unread: bool, page: PanePage, details: bool
    ) -> Email:
        observe = self._observe_fully if details else self._observe
        email = self._core.read(
            ref,
            folder,
            keep_unread,
            page.max_body,
            page.max_messages,
            page.body_offset,
            page.message,
            observe,
        )
        missing = email.facts.details.unread_fields() if email.facts.details is not None else ()
        if not missing:
            return email
        return replace(email, notes=(*email.notes, not_shown(missing)))

    def _observe(self, _ui: UiScope, opened: OpenedEmail) -> MessageFacts:
        return MessageFacts(
            notices=self._source.notices(),
            external_sender=sender_is_outside(opened.pane),
            reactions=shown_reactions(opened.pane),
        )

    def _observe_fully(self, ui: UiScope, opened: OpenedEmail) -> MessageFacts:
        ui.ensure_front()
        entries = self._source.message_menu()
        details = details_from(entries, opened.pane, opened.row.summary.pinned)
        return replace(self._observe(ui, opened), details=details)


def not_shown(fields: tuple[str, ...]) -> str:
    return f"Outlook does not show these details for this mail: {', '.join(fields)}"
