from __future__ import annotations

from dataclasses import dataclass, replace

import pytest
from fakes.p1_mail import FakeFacts, MailGateway, PaneSpec, mail_rig, mail_row, reading_pane
from fakes.trees import folder_row, outlook_rows

from office_mcp.features.outlook.mail.records import draft_record, email_record
from office_mcp.features.outlook.message_facts import (
    notice_texts,
    reaction_name,
    sender_is_outside,
    shown_reactions,
)
from office_mcp.features.outlook.models import MessageDetails, Reaction, Row
from office_mcp.shared.errors import ToolDisabledError
from office_mcp.shared.menus import MenuEntry
from office_mcp.shared.node import Node

PLAN = mail_row("Alice Example", "Plan", "9:15", "Hello Jane, Numbers attached.")


def button(description: str, dom_id: str = "", enabled: bool = True) -> Node:
    return Node(role="AXButton", description=description, dom_id=dom_id, enabled=enabled)


def with_header_parts(pane: Node, *parts: Node) -> Node:
    top, *rest = pane.children
    return replace(pane, children=(replace(top, children=(*top.children, *parts)), *rest))


def entry(*path: str, checked: bool = False, enabled: bool = True) -> MenuEntry:
    return MenuEntry(("Message", *path), enabled, checked, None, None)


SHOWN_MENU = [
    entry("Categorize"),
    entry("Categorize", "Blue category", checked=True),
    entry("Categorize", "Red category"),
    entry("Retention", "Archive Policy", enabled=False),
    entry("Retention", "Personal 1 year move to archive"),
    entry("Retention", "Use Parent Folder Archive Policy", checked=True),
    entry("Retention", "Retention Labels", enabled=False),
    entry("Retention", "1 Year Delete", checked=True),
    entry("Unpin"),
]


def rig_with(facts: FakeFacts, *parts: Node) -> tuple[MailGateway, str, FakeFacts]:
    gateway = MailGateway(rows=outlook_rows(PLAN), folders=[folder_row("Inbox", handle="inbox")])
    pane = with_header_parts(reading_pane(PaneSpec(subject="Plan")), *parts)
    gateway.panes[gateway.rows[0].handle] = pane
    return gateway, "Plan", facts


def test_a_read_always_tells_notices_reactions_and_an_outside_sender() -> None:
    outside = Node(
        role="AXUnknown", description="The sender a@example.com is from outside your organization"
    )
    facts = FakeFacts(shown=("Restricted",))
    gateway, ref, _ = rig_with(facts, outside, button("2 Heart reactions"))
    mail = mail_rig(gateway, facts=facts).mail

    record = email_record(mail.read(ref, "Inbox"), ())

    assert record["notices"] == ["Restricted"]
    assert record["external_sender"] is True
    assert record["reactions"] == [{"name": "heart", "count": 2}]
    assert record["draft"] is False
    assert "categories" not in record
    assert facts.menus_read == 0


def test_details_come_from_check_marks_without_pressing_anything() -> None:
    facts = FakeFacts(entries=SHOWN_MENU)
    gateway, ref, _ = rig_with(facts, button("React", "ReactionsControl"))
    mail = mail_rig(gateway, facts=facts).mail

    email = mail.read(ref, "Inbox", details=True)

    assert email.facts.details == MessageDetails(
        categories=("Blue category",),
        archive_policy="Use Parent Folder Archive Policy",
        retention_label="1 Year Delete",
        pinned=True,
        can_react=True,
    )
    assert email.notes == ()


def test_details_that_outlook_does_not_show_are_null_and_named() -> None:
    facts = FakeFacts(entries=[entry("Categorize", enabled=False)])
    gateway, ref, _ = rig_with(facts, button("React", "ReactionsControl", enabled=False))
    mail = mail_rig(gateway, facts=facts).mail

    email = mail.read(ref, "Inbox", details=True)

    assert email.facts.details == MessageDetails(can_react=False)
    assert email.notes == (
        "Outlook does not show these details for this mail: categories, archive_policy, "
        "retention_label, pinned",
    )


def test_notice_texts_are_unique_and_labels_keep_one_backslash() -> None:
    area = Node(
        role="AXScrollArea",
        children=(
            Node(role="AXStaticText", value="Restricted\\\\Restricted- internal"),
            Node(role="AXStaticText", value="Images were not downloaded."),
            Node(role="AXStaticText", value="Images were not downloaded."),
            button("Download external images"),
        ),
    )

    assert notice_texts(area) == (
        "Restricted\\Restricted- internal",
        "Images were not downloaded.",
    )


@pytest.mark.parametrize(
    ("label", "name"), [("Like No Skin Tone", "like"), ("Heart", "heart"), ("Sad", "sad")]
)
def test_reaction_names_lose_the_skin_tone(label: str, name: str) -> None:
    assert reaction_name(label) == name


def test_text_in_the_mail_itself_is_not_taken_for_a_header_fact() -> None:
    body = Node(role="AXWebArea", description="Reading Pane", children=(button("React"),))
    pane = Node(role="AXGroup", children=(body, button("1 Laugh reactions")))

    assert shown_reactions(pane) == (Reaction("laugh", 1),)
    assert sender_is_outside(pane) is False


@dataclass(frozen=True)
class DraftStub:
    to: tuple[str, ...] = ("bob@example.com",)
    cc: tuple[str, ...] = ()
    bcc: tuple[str, ...] = ()
    subject: str = "Offer"
    body: str = "Dear Bob,"
    attachments: tuple[str, ...] = ("offer.pdf",)
    scheduled_for: str = "Tomorrow at 08:00"
    key: str = "0123456789ab"


class DraftStubReader:
    def __init__(self) -> None:
        self.rows: list[Row] = []

    def read(self, row: Row) -> DraftStub:
        self.rows.append(row)
        return DraftStub()


def test_a_draft_is_read_by_the_draft_reader() -> None:
    gateway = MailGateway(
        rows=outlook_rows(mail_row("Draft", "Offer", "9:15", "Dear Bob,")),
        folders=[folder_row("Drafts", handle="drafts")],
        tab=None,
    )
    gateway.folder = "Drafts"
    rig = mail_rig(gateway)
    key = rig.mail.conversations("Drafts", False, None, 0)[0].key
    source = DraftStubReader()

    assert rig.mail.is_draft(key, None)
    assert not rig.mail.is_draft("Plan", "Inbox")
    with pytest.raises(ToolDisabledError, match="is a draft"):
        rig.mail.read_draft(key, None)
    rig.mail.bind_drafts(lambda: source)
    record = draft_record(rig.mail.read_draft(key, None), ())

    assert [row.summary.key for row in source.rows] == [key]
    assert record["draft"] is True
    assert record["recipients"] == {"to": ["bob@example.com"]}
    assert (record["scheduled_for"], record["attachments"]) == ("Tomorrow at 08:00", ["offer.pdf"])
