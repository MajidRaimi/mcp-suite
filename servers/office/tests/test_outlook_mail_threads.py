from __future__ import annotations

from dataclasses import replace

import pytest
from fakes.p1_mail import (
    MailRig,
    PaneSpec,
    Thread,
    ThreadGateway,
    mail_rig,
    mail_row,
    reading_pane,
)
from fakes.trees import folder_row, outlook_row

from office_mcp.features.outlook.mail.search import SearchArea
from office_mcp.features.outlook.service import NEWEST_SHOWN
from office_mcp.shared.errors import AmbiguousTargetError, ComposeBusyError
from office_mcp.shared.node import Node

FOLDERS = [
    folder_row("jane@example.com", level=0),
    folder_row("Inbox", handle="inbox"),
    folder_row("Sent", handle="sent"),
]
HEADER = "  Expanded,  3 messages,  Atlas budget,     14/10/2026,     "
LISTED = (
    "  3 messages,  Bob Sample, Jane Doe, Atlas budget,     14/10/2026,      I sent the numbers"
)
OTHER = mail_row("Omar Haddad", "Atlas review", "12/10/2026", "See you then")
BOB = ("Bob Sample", "bob@example.com")
JANE = ("Jane Doe", "jane@example.com")


def member(handle: str, text: str) -> Node:
    return outlook_row(text, handle=handle)


def newest(unread: bool = False) -> Node:
    return member(
        "reply",
        mail_row(
            "Bob Sample",
            "Re: Atlas budget",
            "16/10/2026",
            "Thanks for these",
            unread=unread,
            folder="Inbox",
        ),
    )


OWN = member("own", mail_row("Jane Doe", "Atlas budget", "14/10/2026", "I sent the numbers"))
FIRST = member(
    "first",
    mail_row("Bob Sample", "Atlas budget", "14/10/2026", "Please send them", folder="Inbox"),
)


def sent_gateway(*members: Node) -> ThreadGateway:
    rows = [outlook_row(LISTED, handle="thread"), outlook_row(OTHER, handle="other")]
    gateway = ThreadGateway(rows, FOLDERS, {"thread": Thread(HEADER, members)})
    gateway.folder = "Sent"
    gateway.panes = {
        "reply": reading_pane(
            PaneSpec(
                "Re: Atlas budget",
                BOB,
                sent="Friday, 16 October 2026 at 10:05",
                body=("Thanks for these",),
            )
        ),
        "own": reading_pane(
            PaneSpec(
                "Atlas budget",
                JANE,
                sent="Wednesday, 14 October 2026 at 12:46",
                body=("I sent the numbers",),
            )
        ),
        "other": reading_pane(
            PaneSpec("Atlas review", sent="Monday, 12 October 2026 at 9:00", body=("See you then",))
        ),
    }
    return gateway


def sent_key(rig: MailRig) -> str:
    return rig.mail.conversations("Sent", False, None, 0)[0].key


def test_a_sent_conversation_whose_newest_mail_came_from_someone_else_is_read() -> None:
    rig = mail_rig(sent_gateway(newest(), OWN, FIRST))

    email = rig.mail.read(sent_key(rig), "Sent")

    assert email.sender is not None and email.sender.email == "jane@example.com"
    assert email.body == "I sent the numbers"
    assert email.notes == ("newer messages in this conversation: 1",)


def test_the_key_of_a_sent_conversation_stays_the_same_while_it_is_expanded() -> None:
    rig = mail_rig(sent_gateway(newest(), OWN, FIRST))
    key = sent_key(rig)

    rig.mail.read(key, "Sent")

    assert sent_key(rig) == key
    assert rig.mail.read(key, "Sent").body == "I sent the numbers"


def test_a_reply_goes_to_the_newest_message_of_the_conversation() -> None:
    rig = mail_rig(sent_gateway(newest(), OWN, FIRST))

    latest = rig.mail.latest_message(sent_key(rig), "Sent")

    assert latest.sender is not None and latest.sender.email == "bob@example.com"


def saved_draft() -> Node:
    return member(
        "draft",
        mail_row("Jane Doe", "Re: Atlas budget", "16/10/2026", "Not finished", folder="Drafts"),
    )


def test_a_reply_is_refused_with_the_reason_while_the_conversation_holds_a_saved_draft() -> None:
    gateway = sent_gateway(saved_draft(), newest(), OWN, FIRST)
    rig = mail_rig(gateway)
    key = sent_key(rig)

    with pytest.raises(ComposeBusyError, match="holds an unfinished draft"):
        rig.mail.latest_message(key, "Sent")

    assert gateway.selected == set()
    assert rig.mail.read(key, "Sent").body == "I sent the numbers"


def test_a_draft_older_than_the_newest_message_does_not_stop_a_reply() -> None:
    rig = mail_rig(sent_gateway(newest(), saved_draft(), OWN, FIRST))

    latest = rig.mail.latest_message(sent_key(rig), "Sent")

    assert latest.sender is not None and latest.sender.email == "bob@example.com"


@pytest.mark.parametrize("keep_unread", [True, False])
def test_an_unread_reply_that_outlook_opens_first_is_unread_again(keep_unread: bool) -> None:
    gateway = sent_gateway(newest(unread=True), OWN, FIRST)
    rig = mail_rig(gateway)

    email = rig.mail.read(sent_key(rig), "Sent", keep_unread)

    assert email.body == "I sent the numbers"
    assert ("reply" in gateway.unread_members()) is keep_unread


def test_a_conversation_is_closed_again_after_its_unread_mail_was_restored() -> None:
    gateway = sent_gateway(newest(unread=True), OWN, FIRST)
    gateway.front = True
    rig = mail_rig(gateway)

    email = rig.mail.read(sent_key(rig), "Sent")

    assert gateway.closed == {}
    assert "reply" in gateway.unread_members()
    assert not any("left expanded" in note for note in email.notes)


def test_a_reply_that_stays_read_is_reported() -> None:
    rig = mail_rig(sent_gateway(newest(unread=True), OWN, FIRST), ignored_unread=9)

    email = rig.mail.read(sent_key(rig), "Sent")

    assert any("it is now read" in note for note in email.notes)


def test_the_newest_message_is_named_when_the_listed_one_cannot_be_told_apart() -> None:
    elsewhere = replace(OWN, description=OWN.description.replace("     I", " Folder: Old,  I", 1))
    rig = mail_rig(sent_gateway(newest(), elsewhere, FIRST))

    email = rig.mail.read(sent_key(rig), "Sent")

    assert email.body == "Thanks for these"
    assert NEWEST_SHOWN in email.notes


def self_mail(folder: str = "") -> str:
    return mail_row("Jane Doe", "Atlas note", "9:15 AM", "To myself", folder=folder)


def self_mail_gateway() -> ThreadGateway:
    gateway = ThreadGateway([outlook_row(OTHER, handle="other")], FOLDERS, {})
    gateway.folder_rows_by_name = {
        "Sent": [outlook_row(self_mail(), handle="sent-copy")],
        "Inbox": [
            outlook_row(OTHER, handle="other"),
            outlook_row(self_mail(), handle="inbox-copy"),
        ],
    }
    gateway.search_rows = [
        outlook_row("Top Results, Expanded", handle="top"),
        outlook_row(self_mail("Inbox"), handle="hit-inbox"),
        outlook_row(self_mail("Sent"), handle="hit-sent"),
        outlook_row("All Results, Expanded", handle="all"),
        outlook_row(self_mail("Inbox"), handle="hit-inbox-2"),
        outlook_row(self_mail("Sent"), handle="hit-sent-2"),
    ]
    pane = reading_pane(PaneSpec("Atlas note", JANE, body=("To myself",)))
    gateway.panes = dict.fromkeys(
        ("sent-copy", "inbox-copy", "hit-inbox", "hit-sent", "hit-inbox-2", "hit-sent-2"), pane
    )
    return gateway


def test_a_mail_sent_to_oneself_is_read_from_the_folder_that_was_given() -> None:
    gateway = self_mail_gateway()
    rig = mail_rig(gateway)
    found = rig.mail.search("atlas note", SearchArea.MAILBOX, None, 10).results

    for hit in found:
        gateway.calls.clear()
        email = rig.mail.read(hit.key, hit.folder)
        assert email.body == "To myself"
        assert f"select:{hit.folder.casefold()}-copy" in gateway.calls
        assert not any(call.startswith("run_search") for call in gateway.calls)


def test_a_mail_sent_to_oneself_stays_ambiguous_without_a_folder() -> None:
    rig = mail_rig(self_mail_gateway())
    found = rig.mail.search("atlas note", SearchArea.MAILBOX, None, 10).results

    with pytest.raises(AmbiguousTargetError, match="matches several conversations"):
        rig.mail.read(found[0].key, None)


def test_a_found_mail_that_is_not_in_the_given_folder_is_read_from_the_search() -> None:
    gateway = self_mail_gateway()
    gateway.folder_rows_by_name["Inbox"] = [outlook_row(OTHER, handle="other")]
    gateway.search_rows = [outlook_row(self_mail("Inbox"), handle="hit-inbox")]
    rig = mail_rig(gateway)
    found = rig.mail.search("atlas note", SearchArea.MAILBOX, None, 10).results

    assert rig.mail.read(found[0].key, "Inbox").body == "To myself"


def test_a_message_without_text_is_not_waited_for_like_a_slow_one() -> None:
    row = mail_row("Jane Doe", "Atlas scan", "9:15 AM", "No message preview")
    gateway = ThreadGateway([outlook_row(row, handle="scan")], FOLDERS, {})
    gateway.panes = {"scan": reading_pane(PaneSpec("Atlas scan", JANE, body=()))}
    rig = mail_rig(gateway)
    started = rig.rig.driver.waiter.clock()

    email = rig.mail.read("Atlas scan", None)

    assert email.body == "" and email.notes == ()
    assert rig.rig.driver.waiter.clock() - started < 8
