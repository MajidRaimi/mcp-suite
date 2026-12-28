from __future__ import annotations

import re
from collections.abc import Callable, Iterable
from dataclasses import dataclass
from enum import StrEnum

from office_mcp.shared.recipients import is_email
from office_mcp.shared.text import normalize
from office_mcp.shared.windows import WindowProbe

STANDARD_WINDOW = "AXStandardWindow"
MODULE_LANDMARKS = frozenset({"Mail", "Calendar"})
SEND_LANDMARKS = frozenset({"Send", "Send the message"})
MESSAGE_LIST = "Message List"
CANCEL_SEARCH = "Cancel Search"
CALENDAR_VIEW = "Calendar View"
SEARCHING_PREFIX = "Searching"
CALENDAR_TITLE = "Calendar"
TITLE_SEPARATOR = " • "
SEARCHING_TITLE = re.compile(r'^Searching\s+"(?P<account>[^"]+)"')
TAB_PREFIX = re.compile(r"^(?P<tab>Focused|Other)\s+(?P<folder>\S.*)$", re.IGNORECASE)
TABBED_FOLDER = "inbox"


class OutlookWindow(StrEnum):
    MAIN = "main"
    COMPOSE = "compose"
    OTHER = "other"


class OutlookMode(StrEnum):
    MAIL = "mail"
    SEARCH = "search"
    CALENDAR = "calendar"
    OTHER = "other"


class OutlookModule(StrEnum):
    MAIL = "Mail"
    CALENDAR = "Calendar"
    PEOPLE = "People"
    FAVORITES = "Favorites"
    TO_DO = "To Do"
    ORG_EXPLORER = "Org Explorer"
    ONEDRIVE = "OneDrive"


class FocusedTab(StrEnum):
    FOCUSED = "focused"
    OTHER = "other"


def has_module_switcher(probe: WindowProbe) -> bool:
    return probe.landmarks >= MODULE_LANDMARKS


def classify_window(probe: WindowProbe) -> OutlookWindow:
    if has_module_switcher(probe):
        return OutlookWindow.MAIN
    if probe.subrole == STANDARD_WINDOW and probe.landmarks & SEND_LANDMARKS:
        return OutlookWindow.COMPOSE
    return OutlookWindow.OTHER


def detect_mode(probe: WindowProbe) -> OutlookMode:
    if probe.title.startswith(SEARCHING_PREFIX) or CANCEL_SEARCH in probe.landmarks:
        return OutlookMode.SEARCH
    if probe.title == CALENDAR_TITLE or any(
        label.startswith(CALENDAR_VIEW) for label in probe.landmarks
    ):
        return OutlookMode.CALENDAR
    return OutlookMode.MAIL if MESSAGE_LIST in probe.landmarks else OutlookMode.OTHER


def account_from_title(title: str) -> str | None:
    searching = SEARCHING_TITLE.match(title.strip())
    if searching:
        candidate = searching["account"].strip()
    else:
        _, separator, candidate = title.rpartition(TITLE_SEPARATOR)
        candidate = candidate.strip() if separator else ""
    return candidate if is_email(candidate) else None


@dataclass(frozen=True)
class MailTitle:
    folder: str
    tab: FocusedTab | None = None
    account: str | None = None


def parse_title(title: str, folders: Callable[[], Iterable[str]] = tuple) -> MailTitle:
    account = account_from_title(title)
    shown = shown_name(title, account)
    match = TAB_PREFIX.match(shown)
    if match is None:
        return MailTitle(folder=shown, account=account)
    known = {normalize(name) for name in folders()}
    folder = match["folder"].strip()
    if normalize(shown) in known or normalize(folder) not in known | {TABBED_FOLDER}:
        return MailTitle(folder=shown, account=account)
    return MailTitle(folder=folder, tab=FocusedTab(match["tab"].casefold()), account=account)


def shown_name(title: str, account: str | None) -> str:
    if SEARCHING_TITLE.match(title.strip()):
        return ""
    split = title.rpartition if account is not None else title.partition
    first, separator, _ = split(TITLE_SEPARATOR)
    return first.strip() if separator else ""
