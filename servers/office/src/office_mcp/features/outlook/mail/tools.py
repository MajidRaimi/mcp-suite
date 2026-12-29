from __future__ import annotations

import time
from collections.abc import Callable, Sequence
from typing import Annotated, Literal

from mcp.server.mcpserver.exceptions import ToolError
from pydantic import Field

from office_mcp.features.outlook.actions.reaction_tools import ReactionTools
from office_mcp.features.outlook.local.service import SearchRequest
from office_mcp.features.outlook.mail import descriptions as text
from office_mcp.features.outlook.mail.filters import SearchFilters, filter_day
from office_mcp.features.outlook.mail.listing_filters import FilterName, with_filter
from office_mcp.features.outlook.mail.message_files import MessageFormat
from office_mcp.features.outlook.mail.records import (
    Page,
    Record,
    draft_record,
    email_record,
    page_record,
)
from office_mcp.features.outlook.mail.search import SearchArea
from office_mcp.features.outlook.mail.service import Local, MailService
from office_mcp.features.outlook.models import Source
from office_mcp.features.outlook.people.contact_tools import ContactTools
from office_mcp.features.outlook.service import Listing, ListRequest, MailView, PanePage
from office_mcp.shared.owner import Owner
from office_mcp.shared.registry import (
    Effect,
    ToolGroup,
    ToolSpec,
)
from office_mcp.shared.runner import Deadline, Lazy, Runner
from office_mcp.shared.settings import Settings

SAVE_BUDGET = 90.0
Day = Annotated[str | None, Field(pattern=r"^\d{4}-\d{2}-\d{2}$")]
PeopleSource = Literal["suggestions", "contacts"]
NAME_OR_MESSAGE = "pass name for one attachment or message for the whole mail, not both"
QUEUE_SECONDS = 5.0
SEARCHED_HERE = (
    "subject, people, text and attachment names of the mail that Outlook keeps on this Mac; "
    "full=true asks Outlook's own search, which also looks inside attached files"
)
WITHOUT_TEXT = (
    "; {count} mails whose text is not on this Mac were searched by subject, people, files and "
    "preview only"
)
SEARCHED_BY_OUTLOOK = "Outlook's own search"
ViewName = Literal["current", "focused", "other", "both"]
ScopeName = Literal["folder", "subfolders", "mailbox", "all"]
Ref = Annotated[str, Field(min_length=1, max_length=512)]
FolderName = Annotated[str, Field(min_length=1, max_length=256)]
SearchText = Annotated[str, Field(min_length=1, max_length=256)]
Offset = Annotated[int, Field(ge=0, le=10000)]


class MailTools:
    def __init__(
        self,
        runner: Runner,
        mail: Lazy[MailService],
        owner: Owner,
        settings: Settings,
        clock: Callable[[], float] = time.monotonic,
    ) -> None:
        self._runner = runner
        self._mail = mail
        self._owner = owner
        self._settings = settings
        self._clock = clock

    def specs(self) -> list[ToolSpec]:
        specs = [
            self._read_spec(self.outlook_folders, text.OUTLOOK_FOLDERS),
            self._read_spec(self.outlook_conversations, text.OUTLOOK_CONVERSATIONS),
            self._read_spec(self.outlook_read, text.OUTLOOK_READ, Effect.MARKS_READ),
            self._read_spec(self.outlook_search, text.OUTLOOK_SEARCH),
            self._read_spec(self.outlook_people, text.OUTLOOK_PEOPLE),
            self._read_spec(self.outlook_needs_reply, text.outlook_needs_reply(self._owner)),
            self._read_spec(self.outlook_follow_ups, text.OUTLOOK_FOLLOW_UPS),
        ]
        if self._settings.download_dir is not None:
            specs.append(
                ToolSpec(
                    name="outlook_save_attachment",
                    function=self.outlook_save_attachment,
                    description=text.OUTLOOK_SAVE_ATTACHMENT,
                    group=ToolGroup.ORGANIZE,
                    effect=Effect.WRITES_LOCAL,
                )
            )
        contacts = Lazy(lambda: self._mail.get().contacts())
        reactions = Lazy(lambda: self._mail.get().reactions())
        return [
            *specs,
            *ContactTools(self._runner, contacts, self._owner).specs(),
            *ReactionTools(self._runner, reactions, self._owner).specs(),
        ]

    def outlook_folders(self, offset: Offset = 0) -> Record:
        return self._page(
            lambda mail, _: Page(
                tuple(item.to_record() for item in mail.folders()[offset:]), offset
            )
        )

    def outlook_conversations(
        self,
        folder: FolderName = "Inbox",
        unread_only: bool = False,
        days: Annotated[int | None, Field(ge=1, le=365)] = None,
        limit: Annotated[int, Field(ge=0, le=500)] = 50,
        load_more: Annotated[int, Field(ge=0, le=20)] = 0,
        view: ViewName = "current",
        offset: Offset = 0,
        filter: FilterName | None = None,
        category: Annotated[str | None, Field(min_length=1, max_length=256)] = None,
        refresh: bool = False,
    ) -> Record:
        asked = ListRequest(folder, unread_only, days, limit, offset, load_more, MailView(view))
        request = with_filter(asked, filter, category)
        head = {"filter": filter, "category": category}
        if not refresh:
            kept = self._local(lambda mail: mail.local_listing(request))
            if kept is not None:
                return {**head, **local_page(listed(kept[0]), kept[1])}

        def work(mail: MailService, deadline: Deadline) -> Page:
            if refresh:
                mail.refresh(folder)
            return listed(mail.listing(request, deadline))

        return {**head, **self._page(work)}

    def outlook_read(
        self,
        ref: Ref,
        folder: FolderName | None = None,
        keep_unread: bool = True,
        max_body: Annotated[int, Field(ge=1, le=100000)] = 20000,
        max_messages: Annotated[int, Field(ge=1, le=100)] = 20,
        message: Annotated[int | None, Field(ge=1, le=100)] = None,
        body_offset: Annotated[int, Field(ge=0)] = 0,
        details: bool = False,
    ) -> Record:
        page = PanePage(max_body, max_messages, body_offset, message)
        if keep_unread and not details:
            kept = self._local(lambda mail: mail.local_read(ref, folder, page))
            if kept is not None:
                return email_record(*kept)

        def work(mail: MailService, _deadline: Deadline) -> Record:
            if mail.is_draft(ref, folder):
                return draft_record(mail.read_draft(ref, folder), mail.warnings())
            email = mail.read(
                ref, folder, keep_unread, max_body, max_messages, body_offset, message, details
            )
            if not keep_unread:
                self._runner.note_change()
            return email_record(email, mail.warnings())

        return self._read(work)

    def outlook_search(
        self,
        query: Annotated[str, Field(max_length=256)] = "",
        scope: ScopeName = "mailbox",
        folder: FolderName | None = None,
        limit: Annotated[int, Field(ge=1, le=200)] = 25,
        load_more: Annotated[int, Field(ge=0, le=10)] = 0,
        offset: Offset = 0,
        sender: SearchText | None = None,
        recipient: SearchText | None = None,
        subject: SearchText | None = None,
        since: Day = None,
        until: Day = None,
        has_attachments: bool | None = None,
        unread: bool | None = None,
        flagged: bool | None = None,
        full: bool = False,
    ) -> Record:
        applied: dict[str, str] = {}

        def asked() -> SearchFilters:
            return SearchFilters(
                sender,
                recipient,
                subject,
                filter_day("since", since),
                filter_day("until", until),
                has_attachments,
                unread,
                flagged,
            )

        if not full and not load_more:
            kept = self._local(
                lambda mail: mail.local_search(
                    SearchRequest(query, SearchArea(scope), folder, limit, offset, asked())
                )
            )
            if kept is not None:
                found, warnings = kept
                page = Page(tuple(row.to_record() for row in found.results), offset, found.more)
                head = {"query": query, "scope": scope, "applied": dict(found.applied)}
                return {
                    **head,
                    **local_page(page, warnings),
                    "searched": searched_here(found.without_text),
                }

        def work(mail: MailService, deadline: Deadline) -> Page:
            filters = asked()
            applied.update((name, how.value) for name, how in filters.applied().items())
            found = mail.search(
                query, SearchArea(scope), folder, limit, load_more, deadline, offset, filters
            )
            return listed(Listing(found.results, found.offset, found.more))

        shown = self._page(work)
        head = {"query": query, "scope": scope, "applied": applied}
        return {**head, **shown, "searched": SEARCHED_BY_OUTLOOK}

    def outlook_people(
        self,
        query: Annotated[str, Field(min_length=2, max_length=100)],
        limit: Annotated[int, Field(ge=1, le=20)] = 8,
        source: PeopleSource = "suggestions",
    ) -> Record:
        def work(mail: MailService, deadline: Deadline) -> Page:
            if source == "contacts":
                found = mail.saved_contacts(query, limit, deadline)
                return whole([item.to_record() for item in found])
            return whole([item.to_record() for item in mail.people(query, limit)])

        return self._page(work)

    def outlook_needs_reply(
        self,
        days: Annotated[int, Field(ge=1, le=60)] = 7,
        folder: FolderName = "Inbox",
        view: ViewName = "both",
        limit: Annotated[int, Field(ge=1, le=100)] = 30,
        offset: Offset = 0,
    ) -> Record:
        end = offset + limit
        kept = self._local(
            lambda mail: mail.local_needs_reply(days, folder, MailView(view), end + 1)
        )
        if kept is not None:
            records = [item.to_record() for item in kept[0]]
            return local_page(cut(records, offset, end), kept[1])
        return self._page(
            lambda mail, deadline: cut(
                [
                    item.to_record()
                    for item in mail.needs_reply(days, folder, MailView(view), end + 1, deadline)
                ],
                offset,
                end,
            )
        )

    def outlook_follow_ups(
        self,
        min_days: Annotated[int, Field(ge=0, le=30)] = 2,
        max_days: Annotated[int, Field(ge=1, le=60)] = 14,
        limit: Annotated[int, Field(ge=1, le=100)] = 30,
        offset: Offset = 0,
    ) -> Record:
        end = offset + limit
        kept = self._local(lambda mail: mail.local_follow_ups(min_days, max_days, end + 1))
        if kept is not None:
            records = [item.to_record() for item in kept[0]]
            return local_page(cut(records, offset, end), kept[1])
        return self._page(
            lambda mail, deadline: cut(
                [
                    item.to_record()
                    for item in mail.follow_ups(min_days, max_days, end + 1, deadline)
                ],
                offset,
                end,
            )
        )

    def outlook_save_attachment(
        self,
        ref: Ref,
        name: Annotated[str | None, Field(min_length=1, max_length=512)] = None,
        folder: FolderName | None = None,
        keep_unread: bool = True,
        message: MessageFormat | None = None,
    ) -> Record:
        if name is not None and message is not None:
            raise ToolError(NAME_OR_MESSAGE)

        def work(deadline: Deadline) -> Record:
            mail = self._mail.get()
            if message is not None:
                return mail.save_message(ref, message, folder, keep_unread).to_record()
            if name is not None:
                return mail.save_attachment(ref, name, folder, keep_unread).to_record()
            return mail.save_all_attachments(ref, folder, keep_unread, deadline).to_record()

        return self._runner.write(work, SAVE_BUDGET)

    def _read_spec(
        self,
        function: Callable[..., object],
        description: str,
        effect: Effect = Effect.READS,
    ) -> ToolSpec:
        return ToolSpec(
            name=getattr(function, "__name__", ""),
            function=function,
            description=description,
            group=ToolGroup.READ,
            effect=effect,
        )

    def _local[T](self, ask: Callable[[MailService], Local[T]]) -> Local[T]:
        return self._runner.unlocked(lambda: ask(self._mail.get()))

    def _read(self, work: Callable[[MailService, Deadline], Record]) -> Record:
        asked = self._clock()

        def run(deadline: Deadline) -> Record:
            waited = self._clock() - asked
            mail = self._mail.get()
            mail.warnings()
            record = work(mail, deadline)
            if waited < QUEUE_SECONDS:
                return record
            return {**record, "warnings": [*record["warnings"], queued_note(waited)]}

        return self._runner.read(run)

    def _page(self, work: Callable[[MailService, Deadline], Page]) -> Record:
        def run(mail: MailService, deadline: Deadline) -> Record:
            page = work(mail, deadline)
            return {**page_record(page, mail.warnings()), "source": Source.WINDOW.value}

        return self._read(run)


def searched_here(without_text: int) -> str:
    return SEARCHED_HERE + (WITHOUT_TEXT.format(count=without_text) if without_text else "")


def local_page(page: Page, warnings: Sequence[str]) -> Record:
    return {**page_record(page, warnings), "source": Source.STORE.value}


def queued_note(waited: float) -> str:
    return f"this call waited {waited:.0f} s in line behind another office action"


def whole(records: list[Record]) -> Page:
    return Page(tuple(records))


def cut(records: list[Record], start: int, end: int) -> Page:
    return Page(tuple(records[start:end]), start, len(records) > end)


def listed(listing: Listing) -> Page:
    records = tuple(summary.to_record() for summary in listing.summaries)
    return Page(records, listing.offset, listing.more)
