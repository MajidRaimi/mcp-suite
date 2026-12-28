from __future__ import annotations

from collections.abc import Callable
from enum import StrEnum

from office_mcp.features.outlook.settings import lists
from office_mcp.features.outlook.settings.changes import Change, Facts, PageChanger
from office_mcp.features.outlook.settings.errors import SettingRefusedError
from office_mcp.features.outlook.settings.pages import Page
from office_mcp.features.outlook.settings.service import SettingsDesk, SettingsReader
from office_mcp.shared.errors import ActionNotVerifiedError
from office_mcp.shared.node import Node
from office_mcp.shared.recipients import is_email, normalize_email
from office_mcp.shared.results import ChangeResult

FIELD_SECONDS = 4.0
SEARCH_FIELD = "AXSearchField"
TEXT_FIELD = "AXTextField"
CHECK_JUNK = "The address may be on the list. Check outlook_settings with section junk."
NO_FIELD = "Outlook did not show exactly one new box for the address, so nothing was typed"


class SenderList(StrEnum):
    BLOCKED = "blocked"
    SAFE = "safe"

    @property
    def heading(self) -> str:
        return lists.BLOCKED if self is SenderList.BLOCKED else lists.SAFE

    @property
    def entry(self) -> str:
        return self.heading.removesuffix("s")


def sender_address(text: str, which: SenderList, own: str | None) -> str:
    address = normalize_email(text)
    if not is_email(address):
        raise SettingRefusedError("give one full email address; whole domains are refused")
    mine = normalize_email(own or "")
    if which is SenderList.BLOCKED:
        if not mine:
            raise SettingRefusedError(
                "the owner's own address could not be read, so nobody was blocked"
            )
        if address.rpartition("@")[2] == mine.rpartition("@")[2]:
            raise SettingRefusedError("an address of the owner's own organization is never blocked")
    if address == mine:
        raise SettingRefusedError("the owner's own address is never put on a list")
    return address


class SenderLists:
    def __init__(
        self, desk: SettingsDesk, reader: SettingsReader, own_address: Callable[[], str | None]
    ) -> None:
        self._desk = desk
        self._reader = reader
        self._own_address = own_address
        self._changer = PageChanger(desk)

    def set(self, address: str, which: SenderList, remove: bool) -> ChangeResult:
        sender = sender_address(address, which, self._own_address())
        change = Change(
            f"{'remove from' if remove else 'add to'} {which.value} senders",
            sender,
            Page.JUNK,
            {"listed": not remove},
            CHECK_JUNK,
        )
        act = self._remove if remove else self._add
        return self._changer.apply(
            change, lambda: self._listed(sender, which), lambda mark: act(sender, which, mark)
        )

    def _listed(self, address: str, which: SenderList) -> Facts:
        found = self._reader.senders(which.heading)
        return {"listed": address in {normalize_email(item) for item in found}}

    def _add(self, address: str, which: SenderList, mark: Callable[[], None]) -> None:
        gateway = self._desk.gateway
        gateway.press(self._button(f"Add {which.entry}"))
        field = gateway.require(
            self._new_field, lambda: ActionNotVerifiedError(NO_FIELD), FIELD_SECONDS
        )
        gateway.type_text(field, address)
        mark()
        gateway.confirm(field)
        self._desk.load(Page.JUNK, lambda content: self._holds(content, address, which) or None)

    @staticmethod
    def _holds(content: Node, address: str, which: SenderList) -> bool:
        shown = lists.senders(content, which.heading) or ()
        return address in {normalize_email(item) for item in shown}

    def _remove(self, address: str, which: SenderList, mark: Callable[[], None]) -> None:
        gateway = self._desk.gateway
        gateway.select(self._row(address))
        chosen = self._desk.load(Page.JUNK, lambda content: only_selected(content, address))
        button = self._button(f"Remove {which.entry}")
        if normalize_email(chosen.text()) != address or button.enabled is False:
            raise ActionNotVerifiedError("the address could not be selected; nothing was removed")
        mark()
        gateway.press(button)

    def _button(self, label: str) -> Node:
        return self._desk.load(
            Page.JUNK,
            lambda content: content.find(
                lambda node: node.role == "AXButton" and node.description == label
            ),
        )

    def _new_field(self) -> Node | None:
        content = self._desk.gateway.content(Page.JUNK)
        shown = [] if content is None else list(content.walk())
        fields = [
            node for node in shown if node.role == TEXT_FIELD and node.subrole != SEARCH_FIELD
        ]
        return fields[0] if len(fields) == 1 and not fields[0].value else None

    def _row(self, address: str) -> Node:
        def find(content: Node) -> Node | None:
            shown = lists.outline(content)
            found = [
                row
                for row in (lists.rows(shown) if shown is not None else ())
                if normalize_email(row.text()) == address
            ]
            return found[0] if len(found) == 1 else None

        return self._desk.load(Page.JUNK, find)


def only_selected(content: Node, address: str) -> Node | None:
    shown = lists.outline(content)
    chosen = [row for row in (lists.rows(shown) if shown is not None else ()) if row.selected]
    return chosen[0] if len(chosen) == 1 and normalize_email(chosen[0].text()) == address else None
