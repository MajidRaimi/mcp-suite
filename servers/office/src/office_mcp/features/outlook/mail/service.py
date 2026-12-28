from __future__ import annotations

from collections.abc import Callable, Iterator
from datetime import date
from typing import Any

from office_mcp.features.outlook.actions.reactions import ReactionService
from office_mcp.features.outlook.conversation import LatestMessage
from office_mcp.features.outlook.mail.attachments import (
    AttachmentService,
    SavedAttachment,
    SavedFiles,
)
from office_mcp.features.outlook.mail.filters import SearchFilters
from office_mcp.features.outlook.mail.followups import FollowUp, follow_ups
from office_mcp.features.outlook.mail.message_files import (
    MessageFormat,
    MessageSaver,
    SavedMessage,
)
from office_mcp.features.outlook.mail.reader import DraftMail, DraftSource, MailReader
from office_mcp.features.outlook.mail.refresh import Refresher
from office_mcp.features.outlook.mail.search import SearchArea, SearchResult, SearchService
from office_mcp.features.outlook.mail.triage import NeedsReply, mail_needs_reply
from office_mcp.features.outlook.models import Email, Folder, Person, Summary
from office_mcp.features.outlook.people.contacts import ContactService, SavedContact
from office_mcp.features.outlook.people.parse import Contact
from office_mcp.features.outlook.people.service import PeopleService
from office_mcp.features.outlook.reading import DEFAULT_MAX_BODY, DEFAULT_MAX_MESSAGES
from office_mcp.features.outlook.service import (
    Listing,
    ListRequest,
    MailView,
    OutlookService,
    PanePage,
)
from office_mcp.shared.errors import ToolDisabledError
from office_mcp.shared.runner import Deadline
from office_mcp.shared.text import normalize

INBOX = "Inbox"
SENT_FOLDERS = ("Sent Items", "Sent")
NO_REFRESH = "refresh is not available here"
NO_REACTIONS = "reactions to mail are not available here"
NO_CONTACTS = "saved contacts are not available here"
NO_DOWNLOAD_DIR = "saving attachments is off; set OFFICE_MCP_DOWNLOAD_DIR to turn it on"


def participants(email: Email) -> Iterator[Person]:
    if email.sender is not None:
        yield email.sender
    for people in email.recipients.values():
        yield from people


def sent_folder_name(folders: list[Folder]) -> str:
    present = {normalize(folder.name): folder.name for folder in folders}
    return next(
        (present[normalize(name)] for name in SENT_FOLDERS if normalize(name) in present),
        SENT_FOLDERS[0],
    )


class MailService:
    def __init__(
        self,
        core: OutlookService,
        search: SearchService,
        people: PeopleService,
        reader: MailReader,
        attachments: AttachmentService | None,
        owner_email: Callable[[], str | None],
        today: Callable[[], date],
        refresher: Refresher | None = None,
        messages: MessageSaver | None = None,
        contacts: ContactService | None = None,
        reactions: ReactionService | None = None,
    ) -> None:
        self._refresher = refresher
        self._core = core
        self._search = search
        self._people = people
        self._reader = reader
        self._messages = messages
        self._contacts = contacts
        self._reactions = reactions
        self._attachments = attachments
        self._owner_email = owner_email
        self._today = today

    def health_record(self) -> dict[str, Any]:
        return self._core.health_record()

    def warnings(self) -> tuple[str, ...]:
        return self._core.warnings()

    def folders(self) -> list[Folder]:
        return self._core.folders()

    def listing(self, request: ListRequest, deadline: Deadline | None = None) -> Listing:
        return self._core.listing(request, deadline)

    def refresh(self, folder: str | None) -> None:
        if self._refresher is None:
            raise ToolDisabledError(NO_REFRESH)
        self._refresher.refresh(folder)

    def conversations(
        self,
        folder: str | None,
        unread_only: bool,
        days: int | None,
        limit: int,
        load_more: int = 0,
        view: MailView = MailView.CURRENT,
        deadline: Deadline | None = None,
    ) -> list[Summary]:
        return self._core.conversations(folder, unread_only, days, limit, load_more, view, deadline)

    def read(
        self,
        ref: str,
        folder: str | None,
        keep_unread: bool = True,
        max_body: int = DEFAULT_MAX_BODY,
        max_messages: int = DEFAULT_MAX_MESSAGES,
        body_offset: int = 0,
        message: int | None = None,
        details: bool = False,
    ) -> Email:
        page = PanePage(max_body, max_messages, body_offset, message)
        email = self._reader.read(ref, folder, keep_unread, page, details)
        self._people.remember(participants(email))
        return email

    def is_draft(self, ref: str, folder: str | None) -> bool:
        return self._reader.is_draft(ref, folder)

    def read_draft(self, ref: str, folder: str | None) -> DraftMail:
        return self._reader.read_draft(ref, folder)

    def bind_drafts(self, drafts: Callable[[], DraftSource]) -> None:
        self._reader.bind_drafts(drafts)

    def latest_message(self, key: str, folder: str | None) -> LatestMessage:
        return self._core.latest_message(key, folder)

    def search(
        self,
        query: str,
        area: SearchArea,
        folder: str | None,
        limit: int,
        load_more: int = 0,
        deadline: Deadline | None = None,
        offset: int = 0,
        filters: SearchFilters | None = None,
    ) -> SearchResult:
        return self._search.search(query, area, folder, limit, load_more, deadline, offset, filters)

    def people(self, query: str, limit: int) -> list[Contact]:
        return self._people.lookup(query, limit)

    def needs_reply(
        self,
        days: int,
        folder: str,
        view: MailView,
        limit: int,
        deadline: Deadline | None = None,
    ) -> list[NeedsReply]:
        summaries = self._core.conversations(folder, False, days, 0, 0, view, deadline)
        found = mail_needs_reply(summaries, self._owner_email(), self._today(), days)
        return found[: max(limit, 0)]

    def follow_ups(
        self, min_days: int, max_days: int, limit: int, deadline: Deadline | None = None
    ) -> list[FollowUp]:
        sent_folder = sent_folder_name(self._core.folders())
        sent = self._core.conversations(
            sent_folder, False, max_days, 0, 0, MailView.CURRENT, deadline
        )
        inbox = self._core.conversations(INBOX, False, max_days, 0, 0, MailView.BOTH, deadline)
        found = follow_ups(sent, inbox, self._owner_email(), self._today(), min_days, max_days)
        return found[: max(limit, 0)]

    def saved_contacts(self, query: str, limit: int, deadline: Deadline) -> list[SavedContact]:
        return self.contacts().lookup(query, limit, deadline)

    def contacts(self) -> ContactService:
        if self._contacts is None:
            raise ToolDisabledError(NO_CONTACTS)
        return self._contacts

    def reactions(self) -> ReactionService:
        if self._reactions is None:
            raise ToolDisabledError(NO_REACTIONS)
        return self._reactions

    def save_attachment(
        self, ref: str, name: str, folder: str | None, keep_unread: bool
    ) -> SavedAttachment:
        if self._attachments is None:
            raise ToolDisabledError(NO_DOWNLOAD_DIR)
        return self._attachments.save(ref, name, folder, keep_unread)

    def save_all_attachments(
        self, ref: str, folder: str | None, keep_unread: bool, deadline: Deadline
    ) -> SavedFiles:
        if self._attachments is None:
            raise ToolDisabledError(NO_DOWNLOAD_DIR)
        return self._attachments.save_all(ref, folder, keep_unread, deadline)

    def save_message(
        self, ref: str, kind: MessageFormat, folder: str | None, keep_unread: bool
    ) -> SavedMessage:
        if self._messages is None:
            raise ToolDisabledError(NO_DOWNLOAD_DIR)
        return self._messages.save(ref, kind, folder, keep_unread)
