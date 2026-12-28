from __future__ import annotations

from collections.abc import Sequence
from dataclasses import dataclass, replace

from office_mcp.features.outlook.actions.gateway import ActionsGateway
from office_mcp.features.outlook.actions.items import detailed, in_place
from office_mcp.features.outlook.actions.neighbors import UnreadKeeper
from office_mcp.features.outlook.actions.watch import RowWatch, Target
from office_mcp.features.outlook.gateway import OutlookGateway
from office_mcp.features.outlook.message_facts import CATEGORIZE, PIN, UNPIN, pin_state
from office_mcp.shared.errors import (
    ActionNotVerifiedError,
    OfficeError,
    TargetError,
    TargetNotFoundError,
)
from office_mcp.shared.node import Node
from office_mcp.shared.results import ItemResult
from office_mcp.shared.text import normalize

MENU_ITEM = "AXMenuItem"
NOT_CATEGORIES = frozenset({"clear all", "manage categories"})
NOTHING_ASKED = "pass read, pinned, add_categories or remove_categories"
ADD_AND_REMOVE = "add_categories and remove_categories name the same category"
NO_PIN = "Outlook offers no pin for a conversation with several messages"
CHECK_MAIL = "Check the mail in Outlook"
MAY_HAVE_CHANGED = f"pin or categories may have changed. {CHECK_MAIL}"
TURNED_READ = "Outlook marked it read and it could not be marked unread again"


@dataclass(frozen=True)
class MarkChange:
    read: bool | None = None
    pinned: bool | None = None
    add: tuple[str, ...] = ()
    remove: tuple[str, ...] = ()

    @property
    def labels(self) -> bool:
        return self.pinned is not None or bool(self.add or self.remove)

    def require_valid(self) -> None:
        if self.read is None and not self.labels:
            raise TargetError(NOTHING_ASKED)
        if {normalize(name) for name in self.add} & {normalize(name) for name in self.remove}:
            raise TargetError(ADD_AND_REMOVE)


@dataclass(frozen=True)
class Labels:
    pinned: bool | None
    categories: tuple[str, ...]
    known: tuple[str, ...]


def submenu_titles(menu: Node, title: str) -> tuple[str, ...]:
    item = menu.find(lambda node: node.role == MENU_ITEM and node.label() == title)
    if item is None:
        return ()
    return tuple(
        node.title
        for node in item.walk()
        if node is not item and node.role == MENU_ITEM and node.title
    )


def named_categories(wanted: Sequence[str], known: Sequence[str]) -> tuple[str, ...]:
    by_name = {normalize(name): name for name in known}
    missing = [name for name in wanted if normalize(name) not in by_name]
    if missing:
        listed = ", ".join(known) or "none"
        raise TargetNotFoundError(
            f"no category named {missing[0]!r}, so nothing was changed. Categories: {listed}"
        )
    return tuple(dict.fromkeys(by_name[normalize(name)] for name in wanted))


class Labeler:
    def __init__(
        self,
        outlook: OutlookGateway,
        gateway: ActionsGateway,
        watch: RowWatch,
        keeper: UnreadKeeper,
    ) -> None:
        self._outlook = outlook
        self._gateway = gateway
        self._watch = watch
        self._keeper = keeper

    def apply(self, target: Target, change: MarkChange) -> ItemResult:
        keep_unread = target.row.summary.unread and change.read is None
        try:
            item = self._apply(target, change)
        except OfficeError:
            self._leave(target, keep_unread)
            raise
        if self._leave(target, keep_unread):
            return item
        return replace(item, detail=f"{item.detail}; {TURNED_READ}")

    def _apply(self, target: Target, change: MarkChange) -> ItemResult:
        self._keeper.select(target.row)
        before = self._labels()
        add = named_categories(change.add, before.known)
        remove = named_categories(change.remove, before.known)
        if change.pinned is not None and before.pinned is None:
            raise TargetError(NO_PIN)
        pin = change.pinned if before.pinned is not change.pinned else None
        presses = [
            (CATEGORIZE, name)
            for name in [*add, *remove]
            if (name in before.categories) is (name in remove)
        ]
        after = self._changed(target, presses, pin) if presses or pin is not None else before
        verified = fits(after, change.pinned, add, remove)
        notes = [described(before, after), *(() if verified else (CHECK_MAIL,))]
        item = in_place(target, True, verified, notes)
        return detailed(
            item,
            pinned={"before": before.pinned, "after": after.pinned},
            categories={"before": list(before.categories), "after": list(after.categories)},
        )

    def _changed(
        self, target: Target, presses: Sequence[tuple[str, ...]], pin: bool | None
    ) -> Labels:
        try:
            for path in presses:
                self._press(path)
            if pin is not None:
                self._press((PIN if pin else UNPIN,))
                self._watch.wait_for(target.key, lambda row: row.pinned is pin)
                self._keeper.select(self._watch.find(target.key) or target.row)
            return self._labels()
        except OfficeError as error:
            raise ActionNotVerifiedError(MAY_HAVE_CHANGED) from error

    def _leave(self, target: Target, keep_unread: bool) -> bool:
        kept = not keep_unread or self._keeper.mark_unread(target.row)
        shown = self._watch.find(target.key)
        self._outlook.deselect((shown or target.row).node)
        return kept

    def _labels(self) -> Labels:
        menu = self._gateway.open_row_menu()
        try:
            names = tuple(
                name
                for name in submenu_titles(menu, CATEGORIZE)
                if normalize(name) not in NOT_CATEGORIES
            )
            checked = tuple(
                name for name in names if self._gateway.checked(menu, (CATEGORIZE, name))
            )
            titles = [node.label() for node in menu.walk() if node.role == MENU_ITEM]
            return Labels(pin_state(titles), checked, names)
        finally:
            self._gateway.close_menu(menu)

    def _press(self, path: tuple[str, ...]) -> None:
        menu = self._gateway.open_row_menu()
        try:
            self._gateway.choose(menu, path)
        finally:
            self._gateway.close_menu(menu)


def fits(after: Labels, pinned: bool | None, add: Sequence[str], remove: Sequence[str]) -> bool:
    if pinned is not None and after.pinned is not pinned:
        return False
    return set(add) <= set(after.categories) and not set(remove) & set(after.categories)


def described(before: Labels, after: Labels) -> str:
    if before == after:
        return "pin and categories are as asked already"
    return "pin and categories changed"
