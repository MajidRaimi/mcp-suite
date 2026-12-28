from __future__ import annotations

from conftest import TODAY
from fakes.clock import fake_waiter
from fakes.outlook_gateway import FakeOutlookGateway
from fakes.trees import outlook_rows

from office_mcp.features.outlook.actions.watch import RowWatch, is_flagged, is_unflagged
from office_mcp.features.outlook.listing import parse_rows

EXPANDED = (
    "  1 unread message, Expanded,  2 messages,  Atlas review, Q3,     9:15 AM,         ",
    " Unread, Omar  Haddad, Atlas review, Q3,   9:15 AM,        See you then",
    "  Bob Sample, Atlas review, Q3,   8:50 AM, Folder: Sent Items,       Earlier note",
)


def test_a_selected_expanded_conversation_keeps_its_listed_key() -> None:
    gateway = FakeOutlookGateway(rows=outlook_rows(*EXPANDED))
    gateway.selected = {"row0"}
    watch = RowWatch(gateway, fake_waiter(), lambda: TODAY)

    listed = watch.selected_rows()[0].summary.key

    assert watch.selected_keys() == [listed]
    assert watch.wait_selected(listed)


def test_a_completed_flag_is_not_counted_as_cleared() -> None:
    gateway = FakeOutlookGateway(
        rows=outlook_rows("  Omar Haddad, Atlas review,     9:15 AM,  Marked as completed   Hi")
    )
    summary = parse_rows(gateway.message_rows(), TODAY)[0].summary

    assert not is_flagged(summary)
    assert not is_unflagged(summary)


def test_a_sent_copy_keeps_its_own_key_after_its_snoozed_twin_was_used() -> None:
    returned = "  Alice Example, Atlas review,    Snoozed, 29/12/2026,     Hi, see the plan"
    sent = "  Alice Example, Atlas review,     9:15 AM,     Hi, see the plan"
    gateway = FakeOutlookGateway(rows=outlook_rows(returned))
    gateway.selected = {"row0"}
    watch = RowWatch(gateway, fake_waiter(), lambda: TODAY)
    snoozed = parse_rows(gateway.message_rows(), TODAY)[0]
    watch.follow(snoozed)
    gateway.rows = outlook_rows(sent)
    before = watch.selected_keys()
    copy = parse_rows(gateway.message_rows(), TODAY)[0]
    watch.follow(copy)

    assert before == [snoozed.summary.key]
    assert copy.summary.key != snoozed.summary.key
    assert watch.selected_keys() == [copy.summary.key]
