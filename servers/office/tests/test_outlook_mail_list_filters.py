from __future__ import annotations

import pytest
from fakes.clock import FakeClock, fake_waiter
from fakes.drivers import FAKE_NOW, FAKE_TODAY
from fakes.p1_mail import MailGateway, mail_rig, mail_row
from fakes.trees import folder_row, outlook_rows

from office_mcp.features.outlook.mail.listing_filters import FilterName, with_filter
from office_mcp.features.outlook.mail.refresh import (
    NEW_ON_SCREEN,
    NO_OUTBOX_SHOWN,
    NOTHING_NEW,
    OUTBOX_UNKNOWN,
    OUTBOX_WAITING,
    SYNC,
    Refresher,
)
from office_mcp.features.outlook.service import ListRequest, MailView, OutlookService
from office_mcp.features.outlook.sorting import (
    FILTER_STUCK,
    FOREIGN_ORDER,
    ListFilters,
)
from office_mcp.features.outlook.window import FocusedTab
from office_mcp.shared.errors import OfficeError, TargetError, TargetNotFoundError
from office_mcp.shared.node import Node

PLAIN = "Sorted by Date descending."
BLUE = ("Categories", "Blue category")
TO_ME = ("To Me",)
ALL_ROWS = (
    mail_row("Alice Example", "Plan", "9:15 AM", "Has files,    See file"),
    mail_row("Bob Sample", "Notes", "Yesterday", "Flagged one", flags="Flagged,"),
    mail_row("Dan Demo", "Chat", "Yesterday", "Nothing"),
)


class FakeFilterControl:
    def __init__(self, gateway: MailGateway) -> None:
        self.gateway = gateway
        self.on: tuple[str, ...] = ()
        self.order = PLAIN
        self.presses: list[tuple[str, ...]] = []
        self.stuck = False
        self.full = list(gateway.rows)

    def label(self) -> str:
        return f"Filtered by {self.on[0]}. {self.order}" if self.on else self.order

    def categories(self) -> tuple[str, ...]:
        return ("Blue category", "Red category")

    def press(self, path: tuple[str, ...]) -> None:
        self.presses.append(path)
        if path == self.on and (self.stuck or path[0] == "Categories"):
            return
        self.on = () if path == self.on else path
        self.gateway.rows = self.full[:1] if self.on else list(self.full)


class Rig:
    def __init__(self, tab: FocusedTab | None = FocusedTab.FOCUSED) -> None:
        self.gateway = MailGateway(
            rows=outlook_rows(*ALL_ROWS), folders=[folder_row("Inbox", handle="inbox")], tab=tab
        )
        base = mail_rig(self.gateway)
        self.control = FakeFilterControl(self.gateway)
        driver = base.rig.driver
        self.notices = driver.notices
        self.core = OutlookService(
            self.gateway,
            driver.rows,
            driver.scope,
            driver.waiter,
            lambda: FAKE_TODAY,
            lambda: FAKE_NOW,
            base.marker,
            driver.notices,
            ListFilters(self.control, driver.waiter),
        )

    def titles(
        self,
        name: FilterName | None = None,
        category: str | None = None,
        view: MailView = MailView.CURRENT,
    ) -> list[str]:
        request = with_filter(ListRequest("Inbox", view=view), name, category)
        found = self.core.listing(request)
        return [summary.title.rsplit(", ", 1)[-1] for summary in found.summaries]


@pytest.mark.parametrize(
    ("name", "expected"),
    [("has_files", ["Plan"]), ("flagged", ["Notes"]), ("pinned", []), ("meeting", [])],
)
def test_filters_that_the_rows_show_change_nothing_in_outlook(
    name: FilterName, expected: list[str]
) -> None:
    rig = Rig()

    assert rig.titles(name) == expected
    assert rig.control.presses == []


def test_to_me_is_turned_on_and_off_again() -> None:
    rig = Rig()

    assert rig.titles("to_me") == ["Plan"]
    assert rig.control.presses == [TO_ME, TO_ME]
    assert rig.control.label() == PLAIN
    assert rig.notices.take() == ()


def test_a_category_that_outlook_keeps_on_is_replaced_and_then_removed() -> None:
    rig = Rig()

    assert rig.titles(category="blue category") == ["Plan"]
    assert rig.control.presses == [BLUE, BLUE, ("Unread",), ("Unread",)]
    assert rig.control.label() == PLAIN


def test_a_filter_that_stays_on_is_reported() -> None:
    rig = Rig()
    rig.control.stuck = True

    rig.titles("mentions_me")

    assert rig.notices.take() == (FILTER_STUCK,)


def test_an_unknown_category_is_refused_with_the_names() -> None:
    rig = Rig()

    with pytest.raises(TargetNotFoundError, match="Blue category, Red category"):
        rig.titles(category="Green")
    assert rig.control.presses == []


def test_the_owners_own_filter_is_left_alone_and_named() -> None:
    rig = Rig()
    rig.control.on = ("Unread",)

    rig.titles()

    assert rig.notices.take() == (FOREIGN_ORDER,)
    with pytest.raises(TargetError, match="already on"):
        rig.titles("to_me")
    assert rig.control.presses == []


def test_another_sort_order_is_named_too() -> None:
    rig = Rig()
    rig.control.order = "Sorted by Size descending."

    rig.titles()

    assert rig.notices.take() == (FOREIGN_ORDER,)


def test_one_outlook_filter_on_one_tab_at_a_time() -> None:
    with pytest.raises(TargetError, match="one filter at a time"):
        with_filter(ListRequest(), "to_me", "Blue category")
    with pytest.raises(TargetError, match="one tab at a time"):
        Rig().titles("to_me", view=MailView.BOTH)


class SyncPress:
    def __init__(self, gateway: MailGateway, arrives: bool) -> None:
        self.gateway = gateway
        self.arrives = arrives
        self.presses: list[tuple[str, ...]] = []

    def press(self, path: tuple[str, ...]) -> None:
        self.presses.append(path)
        if self.arrives:
            self.gateway.rows = outlook_rows(mail_row("Zed", "New", "9:20 AM", "Hi"), *ALL_ROWS)


def refreshed(arrives: bool, *folders: Node) -> tuple[SyncPress, tuple[str, ...] | str]:
    rig = Rig()
    rig.gateway.folders[:] = folders or [
        folder_row("Favorites", level=0),
        folder_row("Inbox", level=1),
        folder_row("jane@example.com", level=0),
        folder_row("Inbox", level=1, handle="inbox"),
        folder_row("Sent", level=1),
    ]
    menu = SyncPress(rig.gateway, arrives)
    refresher = Refresher(rig.core, rig.gateway, lambda _name: None, menu, fake_waiter(FakeClock()))
    try:
        refresher.refresh("Inbox")
    except OfficeError as error:
        return menu, str(error)
    return menu, rig.notices.take()


def test_refresh_says_whether_the_list_changed() -> None:
    assert refreshed(arrives=True)[1] == (NEW_ON_SCREEN, NO_OUTBOX_SHOWN)
    menu, notes = refreshed(arrives=False)
    assert (menu.presses, notes) == ([SYNC], (NOTHING_NEW, NO_OUTBOX_SHOWN))


@pytest.mark.parametrize("outbox", ["Outbox; 1 message", "Outbox"])
def test_refresh_never_sends_mail_that_may_wait(outbox: str) -> None:
    menu, text = refreshed(True, folder_row("Sent"), folder_row(outbox))

    assert (menu.presses, text) == ([], OUTBOX_WAITING)


def test_refresh_needs_the_folders_of_the_account_on_screen() -> None:
    menu, text = refreshed(
        True,
        folder_row("Favorites", level=0),
        folder_row("Sent", level=1),
        folder_row("jane@example.com", level=0),
    )

    assert (menu.presses, text) == ([], OUTBOX_UNKNOWN)
