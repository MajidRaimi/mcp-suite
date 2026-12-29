from __future__ import annotations

from collections.abc import Callable, Mapping
from dataclasses import replace
from enum import StrEnum

from office_mcp.features.outlook.actions.gateway import ActionsGateway
from office_mcp.features.outlook.actions.items import detailed
from office_mcp.features.outlook.actions.labels import submenu_titles
from office_mcp.features.outlook.actions.watch import Target
from office_mcp.features.outlook.listing import same_place
from office_mcp.features.outlook.matching import subject_tail
from office_mcp.features.outlook.models import Row
from office_mcp.features.outlook.rows import FolderLocator, RowFinder
from office_mcp.shared.errors import OfficeError, TargetError
from office_mcp.shared.results import ItemResult
from office_mcp.shared.text import normalize
from office_mcp.shared.waiting import Waiter

SNOOZE = "Snooze"
SNOOZED_FOLDER = "Snoozed"
INBOX = "Inbox"
TIME_SEPARATOR = "\t"
MOVE_TO_INBOX = ("Message", "Move", INBOX)
NOT_SNOOZED_FROM = ("Drafts", "Sent", "Deleted Items")
FOUND_WAIT = 4.0
LOOK_IN_SNOOZED = "The mail left the list. Look in Snoozed."
ONLY_FROM_SNOOZED = "clear works on a key from the Snoozed folder; list that folder first"
MARK_STAYS = (
    "it can take a minute to show in the Inbox; outlook_conversations with refresh brings it "
    "sooner. Outlook may keep the snooze day on it"
)

Relocate = Callable[[Target, str, Callable[[], str]], ItemResult]


class SnoozeUntil(StrEnum):
    LATER_TODAY = "later_today"
    THIS_EVENING = "this_evening"
    TOMORROW = "tomorrow"
    THIS_WEEKEND = "this_weekend"
    NEXT_WEEK = "next_week"
    CLEAR = "clear"


ENTRIES: Mapping[SnoozeUntil, str] = {
    SnoozeUntil.LATER_TODAY: "Later Today",
    SnoozeUntil.THIS_EVENING: "This Evening",
    SnoozeUntil.TOMORROW: "Tomorrow",
    SnoozeUntil.THIS_WEEKEND: "This Weekend",
    SnoozeUntil.NEXT_WEEK: "Next Week",
}


class Snoozer:
    def __init__(
        self, gateway: ActionsGateway, rows: RowFinder, waiter: Waiter, relocate: Relocate
    ) -> None:
        self._gateway = gateway
        self._rows = rows
        self._waiter = waiter
        self._relocate = relocate

    def apply(self, target: Target, until: SnoozeUntil) -> ItemResult:
        if until is SnoozeUntil.CLEAR:
            return self._clear(target)
        if any(same_place(target.folder, name) for name in NOT_SNOOZED_FROM):
            raise TargetError(f"a mail in {target.folder} cannot be snoozed")
        times: list[str] = []
        result = self._relocate(target, SNOOZED_FOLDER, lambda: self._snooze(until, times))
        returns_at = times[0] if times else ""
        found = self._in_snoozed(target) if result.ok else None
        if found is None:
            unsure = LOOK_IN_SNOOZED if result.ok else result.detail
            return detailed(
                replace(result, verified=False, detail=unsure),
                returns_at=returns_at,
                snoozed_ref=None,
            )
        self._rows.register(found, FolderLocator(SNOOZED_FOLDER))
        return detailed(
            replace(result, detail=f"snoozed until {returns_at}, found in {SNOOZED_FOLDER}"),
            returns_at=returns_at,
            snoozed_ref=found.summary.key,
        )

    def _snooze(self, until: SnoozeUntil, times: list[str]) -> str:
        wanted = ENTRIES[until]
        menu = self._gateway.open_row_menu()
        try:
            titles = submenu_titles(menu, SNOOZE)
            chosen = next((title for title in titles if entry_name(title) == wanted), None)
            if chosen is None:
                offered = ", ".join(
                    entry_name(title) for title in titles if TIME_SEPARATOR in title
                )
                raise TargetError(
                    f"Outlook does not offer {wanted!r} now, so nothing was snoozed. It offers: "
                    f"{offered or 'nothing'}"
                )
            times.append(chosen.partition(TIME_SEPARATOR)[2].strip())
            self._gateway.choose(menu, (SNOOZE, chosen))
        finally:
            self._gateway.close_menu(menu)
        return f"snoozed with {wanted}"

    def _in_snoozed(self, target: Target) -> Row | None:
        def look() -> Row | None:
            rows = self._rows.glance(FolderLocator(SNOOZED_FOLDER))
            found = [row for row in rows if same_mail(row, target.row)]
            return found[0] if len(found) == 1 else None

        try:
            return self._waiter.until(look, FOUND_WAIT)
        except OfficeError:
            return None

    def _clear(self, target: Target) -> ItemResult:
        if not same_place(target.folder, SNOOZED_FOLDER):
            raise TargetError(ONLY_FROM_SNOOZED)
        result = self._relocate(target, INBOX, self._back_to_inbox)
        note = f"{result.detail}; {MARK_STAYS}" if result.ok else result.detail
        return detailed(replace(result, detail=note), returns_at=None)

    def _back_to_inbox(self) -> str:
        self._gateway.press_menu(MOVE_TO_INBOX)
        return "moved back to the Inbox"


def entry_name(title: str) -> str:
    return title.partition(TIME_SEPARATOR)[0].strip()


def same_mail(shown: Row, wanted: Row) -> bool:
    first, second = shown.summary, wanted.summary
    if normalize(subject_tail(first.title)) != normalize(subject_tail(second.title)):
        return False
    return first.preview[:60] == second.preview[:60]
