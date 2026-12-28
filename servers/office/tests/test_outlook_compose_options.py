from __future__ import annotations

import pytest
from fakes.ax_backend import FakeElement, element
from fakes.p3_compose import FakeCompose, compose_rig
from fakes.trees import app_rig, menu_bar, menu_item, window

from office_mcp.features.outlook.compose.gateway import AlertSheet, ComposeSurface
from office_mcp.features.outlook.compose.mails import NewMail
from office_mcp.features.outlook.compose.options import (
    Importance,
    MailOptions,
    Protection,
    Receipt,
)
from office_mcp.features.outlook.compose.options_ax import AxMailOptions
from office_mcp.features.outlook.compose.signature import SIGNATURE_MISSING_NOTE
from office_mcp.shared.errors import ActionNotVerifiedError, ComposeError, ElementNotFoundError
from office_mcp.shared.menus import MenuBar
from office_mcp.shared.node import Node

SUBJECT = "Office check"
STOCK = "\n\nGet Outlook for Mac\n"
ALL = MailOptions(
    importance=Importance.HIGH,
    receipts=(Receipt.DELIVERY, Receipt.READ),
    protection=Protection.DO_NOT_FORWARD,
)


def mail(options: MailOptions, dry_run: bool = False) -> NewMail:
    return NewMail(
        to=("jane@example.com",), subject=SUBJECT, body="Hello", options=options, dry_run=dry_run
    )


def test_options_are_set_after_the_recipients_and_reported() -> None:
    rig = compose_rig()
    rig.compose.on_send = lambda: rig.deliver_to_sent(SUBJECT)

    record = rig.service.send(mail(ALL), rig.deadline()).to_record()

    assert rig.options.calls == [
        "protect:do_not_forward",
        "importance:high",
        "receipt:delivery",
        "receipt:read",
    ]
    assert record["importance"] == "high"
    assert record["receipts"] == ["delivery", "read"]
    assert record["protection"] == "do_not_forward"
    assert any("receipt was requested" in note for note in record["notes"])


@pytest.mark.parametrize(
    ("options", "missing"),
    [
        (MailOptions(importance=Importance.LOW), "low importance"),
        (MailOptions(receipts=(Receipt.READ,)), "read receipt"),
        (MailOptions(protection=Protection.ENCRYPT_ONLY), "protection encrypt_only"),
    ],
)
def test_an_option_that_does_not_show_stops_the_send(options: MailOptions, missing: str) -> None:
    rig = compose_rig()
    rig.options.deaf = True

    with pytest.raises(ComposeError, match=missing):
        rig.service.send(mail(options), rig.deadline())

    assert rig.compose.send_presses == 0
    assert rig.compose.discards == 1


def test_a_receipt_that_is_already_on_is_not_switched_off() -> None:
    rig = compose_rig()
    rig.options.shown_receipts = {Receipt.READ}

    rig.service.send(mail(MailOptions(receipts=(Receipt.READ,))), rig.deadline())

    assert rig.options.calls == []


def test_a_chosen_signature_becomes_the_new_baseline() -> None:
    rig = compose_rig(compose=FakeCompose())
    rig.compose.on_send = lambda: rig.deliver_to_sent(SUBJECT)
    rig.options.on_signature = lambda _name: setattr(rig.compose, "_base", STOCK)

    result = rig.service.send(mail(MailOptions(signature="Get Outlook for Mac")), rig.deadline())

    assert result.verified is True
    assert SIGNATURE_MISSING_NOTE in result.notes


class OptionScreen:
    def __init__(self, sheet_text: str = "") -> None:
        self.shown = element("AXPopUpButton", AXValue="Importance")
        self.compose = window("Untitled • jane@example.com", self.shown)
        self.sheet_text = sheet_text
        high, low = menu_item("High"), menu_item("Low")
        high.actions["AXPress"] = lambda: self.show_importance("High")
        low.actions["AXPress"] = lambda: self.show_importance("Low")
        self.read = menu_item("Request a Read Receipt")
        self.read.actions["AXPress"] = lambda: self.toggle(self.read)
        self.keep = menu_item("Do Not Forward")
        self.keep.actions["AXPress"] = self.protect
        self.rig = app_rig(
            self.compose,
            menu_bar=menu_bar(
                (
                    "Draft",
                    [
                        menu_item("Importance", high, low),
                        menu_item(
                            "Request Receipts", menu_item("Request a Delivery Receipt"), self.read
                        ),
                        menu_item("Encrypt", menu_item("Encrypt-Only"), self.keep),
                        menu_item(
                            "Signatures",
                            menu_item("Signatures", enabled=False),
                            menu_item("Standard"),
                            menu_item("Manage Signatures"),
                        ),
                    ],
                )
            ),
        )
        self.gateway = SheetGateway(self)
        self.options = AxMailOptions(
            self.rig.app, MenuBar(self.rig.app), self.gateway, self.rig.app.waiter
        )
        self.surface = ComposeSurface(self.compose, self.compose, inline=False)

    def show_importance(self, value: str) -> int:
        self.shown.attributes["AXValue"] = value
        return 0

    def toggle(self, item: FakeElement) -> int:
        checked = item.attributes.get("AXMenuItemMarkChar")
        item.attributes["AXMenuItemMarkChar"] = None if checked else "✓"
        return 0

    def protect(self) -> int:
        if self.sheet_text:
            self.gateway.shown_alerts.append(
                AlertSheet(self.sheet_text, ("OK",), Node(role="AXSheet", handle="sheet"))
            )
            return 0
        return self.toggle(self.keep)


class SheetGateway(FakeCompose):
    def __init__(self, screen: OptionScreen) -> None:
        super().__init__()
        self.screen = screen
        self.shown_alerts: list[AlertSheet] = []

    def alerts(self, window: object) -> list[AlertSheet]:
        return list(self.shown_alerts)

    def press_alert(self, alert: AlertSheet, title: str) -> None:
        self.calls.append(f"alert:{title}")
        self.shown_alerts.clear()


def test_importance_is_read_back_from_the_header() -> None:
    screen = OptionScreen()

    assert screen.options.importance(screen.surface) is None
    screen.options.set_importance(screen.surface, Importance.HIGH)

    assert screen.options.importance(screen.surface) is Importance.HIGH


def test_receipts_and_protection_are_read_from_the_check_marks() -> None:
    screen = OptionScreen()

    screen.options.request_receipt(screen.surface, Receipt.READ)
    screen.options.request_receipt(screen.surface, Receipt.READ)
    screen.options.protect(screen.surface, Protection.DO_NOT_FORWARD)

    assert screen.options.receipts(screen.surface) == {Receipt.READ}
    assert screen.options.protection(screen.surface) is Protection.DO_NOT_FORWARD


def test_a_refusal_with_only_ok_is_closed_and_reported() -> None:
    screen = OptionScreen(sheet_text="Please add 1 or more recipients")

    with pytest.raises(ComposeError, match="Please add 1 or more recipients"):
        screen.options.protect(screen.surface, Protection.DO_NOT_FORWARD)

    assert screen.gateway.calls == ["alert:OK"]


def test_only_real_signatures_are_offered() -> None:
    screen = OptionScreen()

    assert screen.options.signatures(screen.surface) == ("Standard",)
    with pytest.raises(ComposeError, match="Signatures: Standard"):
        screen.options.choose_signature(screen.surface, "Manage Signatures")


def test_a_missing_menu_is_an_error_and_not_an_empty_answer() -> None:
    screen = window("Untitled")
    rig = app_rig(screen, menu_bar=menu_bar(("Edit", [menu_item("Copy")])))
    options = AxMailOptions(rig.app, MenuBar(rig.app), FakeCompose(), rig.app.waiter)

    with pytest.raises(ElementNotFoundError, match="Request Receipts"):
        options.receipts(ComposeSurface(screen, screen, inline=False))


def test_a_draft_command_first_gives_the_menus_to_its_own_mail() -> None:
    screen = OptionScreen()
    other = window("Owner draft", AXMain=True)
    screen.compose.attributes["AXMain"] = False
    owners: list[object] = []
    standard = signature_item(screen)
    standard.actions["AXPress"] = lambda: note_owner(screen, owners)

    screen.options.choose_signature(screen.surface, "Standard")

    assert owners == [True]
    assert other.attributes["AXMain"] is True


def signature_item(screen: OptionScreen) -> FakeElement:
    bar = screen.rig.root.attributes["AXMenuBar"]
    assert isinstance(bar, FakeElement)
    pending = [bar]
    while pending:
        node = pending.pop()
        if node.attributes.get("AXTitle") == "Standard":
            return node
        pending.extend(node.children)
    raise AssertionError("no signature item")


def note_owner(screen: OptionScreen, owners: list[object]) -> int:
    owners.append(screen.compose.attributes["AXMain"])
    return 0


def test_menus_that_stay_with_another_window_stop_the_command() -> None:
    screen = OptionScreen()
    screen.compose.attributes["AXMain"] = False
    screen.compose.on_set["AXMain"] = lambda _value: None

    with pytest.raises(ActionNotVerifiedError, match="another Outlook window"):
        screen.options.choose_signature(screen.surface, "Standard")


def test_a_signature_that_changes_nothing_is_not_claimed() -> None:
    rig = compose_rig()

    with pytest.raises(ComposeError, match="not proven"):
        rig.service.send(mail(MailOptions(signature="Standard")), rig.deadline())

    assert rig.compose.send_presses == 0
