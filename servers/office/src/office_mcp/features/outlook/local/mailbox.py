from __future__ import annotations

from collections import Counter, defaultdict
from collections.abc import Callable, Iterable
from dataclasses import dataclass, replace
from datetime import date, datetime, tzinfo
from functools import cached_property

from office_mcp.features.outlook.listing import (
    SNOOZED,
    clean,
    digest,
    fingerprint,
    label_date,
    row_flags,
    split_flags,
    split_status,
    summaries_apart,
)
from office_mcp.features.outlook.local.folders import FolderTree, folder_tree
from office_mcp.features.outlook.local.labels import group_label, time_label
from office_mcp.features.outlook.local.layout import (
    FLAG_COMPLETED,
    FLAG_SET,
    IMPORTANCE_HIGH,
    IMPORTANCE_LOW,
    IMPORTANCE_NORMAL,
    Detail,
    FolderType,
    Header,
    MailTables,
    StoredFolder,
)
from office_mcp.features.outlook.models import OtherMail, Summary
from office_mcp.features.outlook.window import FocusedTab
from office_mcp.shared.hxstore.objects import FIRST_DAY

NO_PREVIEW = "No message preview"
NO_SUBJECT = "No subject"
MEETING_REQUEST = "IPM.Schedule.Meeting.Request"
INVITATION = "Invitation"
NOT_COUNTED_AS_NEWER = frozenset({FolderType.DELETED, FolderType.DRAFTS})
NAMES_SEPARATOR = ", "
ZERO_WIDTH_SPACE = "\u200b"

Describe = Callable[[str, datetime | None], str]


@dataclass(frozen=True)
class MailList:
    folder: StoredFolder
    tab: FocusedTab | None

    @property
    def view(self) -> str | None:
        return self.tab.value if self.tab is not None else None


@dataclass(frozen=True)
class MailRow:
    header: Header
    summary: Summary
    place: MailList


@dataclass(frozen=True, slots=True)
class BuiltMessage:
    detail: Detail
    header: Header | None
    place: MailList
    row: MailRow


BuiltMessages = dict[int, BuiltMessage]


class Mailbox:
    def __init__(
        self,
        tables: MailTables,
        tree: FolderTree,
        today: date,
        zone: tzinfo,
        invitation: Describe | None = None,
        built: BuiltMessages | None = None,
    ) -> None:
        self._built: BuiltMessages = built if built is not None else {}
        self._tables = tables
        self._today = today
        self._zone = zone
        self._invitation = invitation
        self._rows: dict[MailList, tuple[MailRow, ...]] = {}
        self.tree = tree

    @cached_property
    def _lists(self) -> dict[MailList, list[Header]]:
        grouped: dict[MailList, dict[int, list[Header]]] = defaultdict(lambda: defaultdict(list))
        for header in self._tables.headers.records():
            place = self._place_of(header) if header.is_row else None
            message = self._message_here(header) if place is not None else None
            if place is not None and message is not None:
                grouped[place][header.list_key].append(replace(header, message=message))
        return {place: max(lists.values(), key=len) for place, lists in grouped.items()}

    @cached_property
    def _split_inbox(self) -> bool:
        return any(
            header.is_row and header.list_owner != header.folder and self._in_inbox(header)
            for header in self._tables.headers.records()
        )

    @cached_property
    def _conversations(self) -> dict[int, list[Detail]]:
        messages: dict[int, list[Detail]] = defaultdict(list)
        for detail in self._tables.details.records():
            messages[detail.conversation].append(detail)
        return messages

    @cached_property
    def _row_of(self) -> dict[tuple[int, int], MailRow]:
        found: dict[tuple[int, int], MailRow] = {}
        for place in self._lists:
            for row in self.rows(place):
                detail = self._tables.details.get(row.header.message)
                if detail is not None:
                    found.setdefault((detail.conversation, detail.folder), row)
        return found

    @cached_property
    def _headers_of(self) -> dict[int, Header]:
        found: dict[int, Header] = {}
        for header in self._tables.headers.records():
            if self._is_current(header):
                found.setdefault(header.message, header)
        return found

    @cached_property
    def _messages(self) -> dict[str, list[MailRow]]:
        found: dict[str, list[MailRow]] = defaultdict(list)
        for detail in self._tables.details.records():
            row = self._row_of.get((detail.conversation, detail.folder))
            message = self.message_row(detail, row.place) if row is not None else None
            if message is not None:
                found[message.summary.key].append(message)
        return found

    @cached_property
    def _shared_keys(self) -> frozenset[str]:
        owners: dict[str, set[int]] = defaultdict(set)
        for place in self._lists:
            for row in self.rows(place):
                owners[row.summary.key].add(row.header.message)
        for key, messages in self._messages.items():
            owners[key].update(message.header.message for message in messages)
        return frozenset(key for key, found in owners.items() if len(found) > 1)

    @cached_property
    def _by_own_key(self) -> dict[str, MailRow]:
        return {
            message_key(message): message
            for key in self._shared_keys
            for message in self._messages.get(key, ())
        }

    def prepare(self) -> int:
        return len(self._by_own_key)

    def own_key(self, message: MailRow) -> str:
        key = message.summary.key
        return message_key(message) if key in self._shared_keys else key

    def row_of(self, detail: Detail) -> MailRow | None:
        return self._row_of.get((detail.conversation, detail.folder))

    def message_row(self, detail: Detail, place: MailList) -> MailRow | None:
        found = self._headers_of.get(detail.message)
        built = self._built.get(detail.message)
        if (
            built is not None
            and built.detail is detail
            and built.header is found
            and built.place == place
        ):
            return built.row
        row = self._message_row(detail, found or header_from(detail, place), place)
        if row is not None and detail.message_class != MEETING_REQUEST:
            self._built[detail.message] = BuiltMessage(detail, found, place, row)
        return row

    def _message_row(self, detail: Detail, header: Header, place: MailList) -> MailRow | None:
        if header.received is None:
            return None
        shown_at = header.received.astimezone(self._zone)
        alone = replace(header, names=(header.sender_name,), unread=min(header.unread, 1))
        group = group_label(alone, shown_at, self._today)
        summary = self._summary(alone, shown_at, group, 0, place)
        return MailRow(alone, replace(summary, message_count=1), place)

    def places(self, folder: StoredFolder) -> list[MailList]:
        return [place for place in self._lists if place.folder.key == folder.key]

    def place(self, folder: StoredFolder, tab: FocusedTab) -> MailList | None:
        found = self.places(folder)
        if len(found) == 1 and found[0].tab is None:
            hidden = tab is FocusedTab.OTHER and folder.type == FolderType.INBOX
            return None if hidden else found[0]
        return next((place for place in found if place.tab is tab), None)

    def rows(self, place: MailList) -> tuple[MailRow, ...]:
        if place not in self._rows:
            self._rows[place] = tuple(self._build(place))
        return self._rows[place]

    def find(self, key: str, places: Iterable[MailList]) -> list[MailRow]:
        return [row for place in places for row in self.rows(place) if row.summary.key == key]

    def find_message(self, key: str) -> list[MailRow]:
        named = self._by_own_key.get(key)
        return [named] if named is not None else self._messages.get(key, [])

    @property
    def all_places(self) -> list[MailList]:
        return list(self._lists)

    def newer_messages(self, header: Header) -> int:
        return sum(is_newer(detail, header) for detail in self._others(header))

    def other_mails(self, header: Header, newer_only: bool) -> list[OtherMail]:
        found: list[OtherMail] = []
        for detail in self._others(header):
            newer = is_newer(detail, header)
            row = self.row_of(detail)
            message = self.message_row(detail, row.place) if row is not None else None
            if message is None or detail.sent is None or (newer_only and not newer):
                continue
            found.append(
                OtherMail(
                    key=self.own_key(message),
                    sender=detail.sender_name or detail.sender_address,
                    sent=detail.sent.astimezone(self._zone).isoformat(timespec="minutes"),
                    preview=message.summary.preview,
                    folder=message.summary.folder,
                    newer=newer,
                )
            )
        return found

    def _others(self, header: Header) -> list[Detail]:
        shown = self._tables.details.get(header.message)
        if shown is None:
            return []
        others = [
            detail
            for detail in self._conversations[shown.conversation]
            if detail.message != header.message and self._counts(detail)
        ]
        return sorted(others, key=lambda detail: detail.sent or FIRST_DAY, reverse=True)

    def _counts(self, detail: Detail) -> bool:
        folder = self.tree.folders.get(detail.folder)
        return (
            folder is not None
            and folder.type not in NOT_COUNTED_AS_NEWER
            and detail.sent is not None
        )

    def _is_current(self, header: Header) -> bool:
        detail = self._tables.details.get(header.message)
        return detail is not None and detail.folder == header.folder

    def _message_here(self, header: Header) -> int | None:
        named = self._tables.details.get(header.message)
        if named is None:
            return None
        if named.folder == header.folder:
            return header.message
        return next(
            (
                detail.message
                for detail in self._conversations[named.conversation]
                if detail.folder == header.folder and detail.received == header.received
            ),
            None,
        )

    def _folder_type(self, header: Header) -> int | None:
        folder = self.tree.folders.get(header.folder)
        return folder.type if folder is not None else None

    def _in_inbox(self, header: Header) -> bool:
        return self._folder_type(header) == FolderType.INBOX

    def _place_of(self, header: Header) -> MailList | None:
        folder = self.tree.folders.get(header.folder)
        if folder is None or not self.tree.belongs(folder):
            return None
        own = header.list_owner == header.folder
        if folder.type != FolderType.INBOX:
            return MailList(folder, None) if own else None
        if not self._split_inbox:
            return MailList(folder, None)
        return MailList(folder, FocusedTab.FOCUSED if own else FocusedTab.OTHER)

    def _build(self, place: MailList) -> list[MailRow]:
        dated = [
            (header, header.sorted_at)
            for header in self._lists[place]
            if header.sorted_at is not None
        ]
        dated.sort(key=lambda pair: pair[1], reverse=True)
        summaries: list[Summary] = []
        index = 0
        group = ""
        for header, sorted_at in dated:
            shown_at = self._shown_at(header, sorted_at)
            label = group_label(header, shown_at, self._today)
            index += 2 if label != group and index else 1
            group = label
            summaries.append(self._summary(header, shown_at, group, index, place))
        apart = summaries_apart(summaries)
        return [
            MailRow(header, summary, place)
            for (header, _), summary in zip(dated, apart, strict=True)
        ]

    def _shown_at(self, header: Header, sorted_at: datetime) -> datetime:
        moment = header.received if header.pinned and header.received else sorted_at
        return moment.astimezone(self._zone)

    def _summary(
        self, header: Header, shown_at: datetime, group: str, index: int, place: MailList
    ) -> Summary:
        title = shown_title((*header.names, header.subject.strip() or NO_SUBJECT))
        label = time_label(shown_at, self._today)
        preview = shown_preview(header.preview) or NO_PREVIEW
        messages = self._message_count(header)
        flags = header_flags(header, alone=messages == 1 and header.unread <= 1)
        booleans = row_flags(flags)
        return Summary(
            key=fingerprint(title, label, preview),
            index=index,
            group=group,
            flags=flags,
            unread=header.unread > 0,
            unread_count=header.unread,
            message_count=messages,
            title=title,
            meeting=self._meeting(header),
            time_label=label,
            date=label_date(label, group, self._today),
            preview=preview,
            folder=place.folder.shown_name,
            view=place.view,
            flagged=booleans["flagged"],
            replied=booleans["replied"],
            forwarded=booleans["forwarded"],
            has_attachments=booleans["has_attachments"],
            pinned=header.pinned,
        )

    def _message_count(self, header: Header) -> int:
        detail = self._tables.details.get(header.message)
        if detail is None:
            return 1
        count = self._tables.conversations.get(detail.conversation) or 1
        if self._folder_type(header) != FolderType.DELETED:
            return count
        here = sum(
            other.folder == header.folder for other in self._conversations[detail.conversation]
        )
        return max(count, here)

    def _meeting(self, header: Header) -> str:
        detail = self._tables.details.get(header.message)
        if detail is None or detail.message_class != MEETING_REQUEST:
            return ""
        if self._invitation is None or not header.invite:
            return INVITATION
        return self._invitation(header.invite, header.received) or INVITATION


def message_key(message: MailRow) -> str:
    return digest(f"{message.summary.key}\nmessage {message.header.message}")


def shown_title(parts: Iterable[str]) -> str:
    joined = NAMES_SEPARATOR.join(part for part in parts if part)
    return split_flags(joined.replace(ZERO_WIDTH_SPACE, ""))[-1]


def shown_preview(text: str) -> str:
    _, rest = split_status(text.replace(ZERO_WIDTH_SPACE, "").strip())
    return clean(rest).rstrip(", ").strip()


def is_newer(detail: Detail, header: Header) -> bool:
    return detail.sent is not None and header.received is not None and detail.sent > header.received


def header_from(detail: Detail, place: MailList) -> Header:
    return Header(
        message=detail.message,
        list_key=0,
        folder=detail.folder,
        list_owner=place.folder.key,
        is_row=False,
        received=detail.received,
        sorted_at=detail.sorted_at,
        snoozed_until=None,
        unread=int(detail.unread),
        importance=IMPORTANCE_NORMAL,
        flag=0,
        names=(detail.sender_name,),
        sender_name=detail.sender_name,
        sender_address=detail.sender_address,
        subject=detail.subject,
        preview=detail.preview,
        has_attachments=False,
        has_reactions=False,
        replied=detail.replied,
        forwarded=False,
        external=detail.external,
    )


def header_flags(header: Header, alone: bool) -> tuple[str, ...]:
    marks = (
        ("high priority", header.importance == IMPORTANCE_HIGH),
        ("low priority", header.importance == IMPORTANCE_LOW),
        ("unread", alone and header.unread > 0),
        ("replied", header.replied),
        ("forwarded", header.forwarded),
        (SNOOZED, header.snoozed_until is not None),
        ("has attachments", header.has_attachments),
        ("has reactions", header.has_reactions),
        ("flagged", header.flag == FLAG_SET),
        ("completed", header.flag == FLAG_COMPLETED),
        ("pinned", header.pinned),
    )
    return tuple(name for name, present in marks if present)


def open_mailbox(
    tables: MailTables,
    today: date,
    zone: tzinfo,
    invitation: Describe | None = None,
    built: BuiltMessages | None = None,
) -> Mailbox | None:
    used = Counter(header.folder for header in tables.headers.records())
    tree = folder_tree(tables.folders.records(), used)
    return Mailbox(tables, tree, today, zone, invitation, built) if tree is not None else None
