from __future__ import annotations

from dataclasses import replace

import pytest
from fakes.p1_mail import MailGateway, PaneSpec, mail_rig, mail_row, reading_pane
from fakes.trees import outlook_rows

from office_mcp.features.outlook.service import BODY_MISSING, MailView
from office_mcp.shared.errors import UiTimeoutError
from office_mcp.shared.node import Node

BUDGET = mail_row("Alice Example", "Project Atlas budget", "9:15 AM", "Numbers attached")
REVIEW = mail_row("Omar Haddad", "Atlas review", "8:40 AM", "See you at ten")
REPORT_TODAY = mail_row("Alice Example", "Daily report", "9:15 AM", "All green today")
REPORT_BEFORE = mail_row("Alice Example", "Daily report", "Yesterday", "Two alerts open")
BUDGET_PANE = reading_pane(PaneSpec(subject="Project Atlas budget"))
REVIEW_PANE = reading_pane(
    PaneSpec(
        subject="Re: Atlas review",
        sender=("Omar Haddad", "omar@example.com"),
        sent="Today at 8:40",
        body=("See you at ten",),
    )
)


class SlowPane(MailGateway):
    def __init__(self, rows: list[Node], stale: Node | None, polls: int) -> None:
        super().__init__(rows=rows)
        self.stale = stale
        self.polls = polls
        self.no_body_polls = 0

    def reading_pane(self, with_body: bool = True) -> Node | None:
        if self.polls > 0:
            self.polls -= 1
            return self.stale
        if with_body and self.no_body_polls > 0:
            self.no_body_polls -= 1
            return super().reading_pane(with_body=False)
        return super().reading_pane(with_body)


def test_the_previous_message_is_never_returned_while_the_new_one_loads() -> None:
    gateway = SlowPane(outlook_rows(BUDGET, REVIEW), BUDGET_PANE, polls=4)
    gateway.panes = {"row1": REVIEW_PANE}

    email = mail_rig(gateway).mail.read("review", None)

    assert email.subject == "Re: Atlas review"
    assert email.body == "See you at ten"


def test_a_pane_that_never_shows_the_asked_conversation_is_an_error() -> None:
    gateway = MailGateway(rows=outlook_rows(BUDGET, REVIEW))
    gateway.panes = {"row1": BUDGET_PANE}

    with pytest.raises(UiTimeoutError, match="did not show the conversation"):
        mail_rig(gateway).mail.read("review", None)

    assert gateway.selected == set()


def report_pane(sent: str, line: str) -> Node:
    return reading_pane(PaneSpec(subject="Daily report", sent=sent, body=(line,)))


def test_a_twin_subject_still_on_screen_is_not_taken_for_the_asked_mail() -> None:
    old = report_pane("Yesterday at 9:15", "Two alerts open")
    gateway = SlowPane(outlook_rows(REPORT_TODAY, REPORT_BEFORE), old, polls=5)
    gateway.panes = {"row0": report_pane("Today at 9:15", "All green today")}
    gateway.selected = {"row1"}
    rig = mail_rig(gateway)
    key = rig.mail.conversations("Inbox", False, None, 0)[0].key

    email = rig.mail.read(key, None)

    assert (email.sent, email.body) == ("Today at 9:15", "All green today")


PLAN = mail_row("Alice Example", "Project Atlas plan", "08/09/2026", "The plan is attached")
PLAN_PANE = reading_pane(
    PaneSpec(
        subject="Fw: Project Atlas plan",
        sent="Tuesday, 8 September 2026 at 17:42",
        body=("The plan is attached",),
    )
)
ALERT_LINE = "The cluster needs another look before the weekend starts,"
ALERT_ONE = mail_row("Monitor", "Daily alert", "08/09/2026", f"{ALERT_LINE} node one")
ALERT_TWO = mail_row("Monitor", "Daily alert", "08/09/2026", f"{ALERT_LINE} node two")


class StayingPane(MailGateway):
    def __init__(self, rows: list[Node], shown: Node, polls: int = 0) -> None:
        super().__init__(rows=rows)
        self.shown = shown
        self.polls = polls

    def reading_pane(self, with_body: bool = True) -> Node | None:
        if self.polls > 0:
            self.polls -= 1
            return self.shown
        self.shown = super().reading_pane(with_body) or self.shown
        return self.shown


def test_older_mail_that_stays_in_the_pane_can_be_read_again() -> None:
    gateway = StayingPane(outlook_rows(BUDGET, PLAN), BUDGET_PANE)
    gateway.panes = {"row1": PLAN_PANE}
    rig = mail_rig(gateway)
    key = rig.mail.conversations("Inbox", False, None, 0)[1].key

    first = rig.mail.read(key, None)
    second = rig.mail.read(key, None)

    assert gateway.selected == set()
    assert first.sent == second.sent == "Tuesday, 8 September 2026 at 17:42"
    assert first.body == second.body == "The plan is attached"


def test_an_older_twin_of_the_same_day_is_given_time_to_replace_the_shown_one() -> None:
    def alert(clock: str, tail: str) -> Node:
        return reading_pane(
            PaneSpec(
                subject="Daily alert",
                sent=f"Tuesday, 8 September 2026 at {clock}",
                body=(ALERT_LINE, tail),
            )
        )

    gateway = StayingPane(outlook_rows(ALERT_ONE, ALERT_TWO), alert("17:42", "node one"), polls=5)
    gateway.panes = {"row1": alert("09:10", "node two")}
    rig = mail_rig(gateway)
    key = rig.mail.conversations("Inbox", False, None, 0)[1].key

    email = rig.mail.read(key, None)

    assert email.body.endswith("node two")


class WrongRow(MailGateway):
    def select(self, node: Node) -> None:
        super().select(replace(node, handle="row0"))


def test_a_different_selected_row_is_an_error_and_nothing_is_returned() -> None:
    gateway = WrongRow(rows=outlook_rows(BUDGET, REVIEW))
    gateway.panes = {"row0": REVIEW_PANE}

    with pytest.raises(UiTimeoutError, match="did not select"):
        mail_rig(gateway).mail.read("review", None)


def test_a_late_body_is_waited_for() -> None:
    gateway = SlowPane(outlook_rows(REVIEW), None, polls=0)
    gateway.panes = {"row0": REVIEW_PANE}
    gateway.no_body_polls = 12

    email = mail_rig(gateway).mail.read("review", None)

    assert email.body == "See you at ten"
    assert email.notes == ()


def test_a_body_that_never_loads_is_said_and_not_shown_as_an_empty_mail() -> None:
    gateway = SlowPane(outlook_rows(REVIEW), None, polls=0)
    gateway.panes = {"row0": REVIEW_PANE}
    gateway.no_body_polls = 10_000

    email = mail_rig(gateway).mail.read("review", None)

    assert email.body == ""
    assert email.notes == (BODY_MISSING,)


def test_a_read_by_key_works_twice_and_after_the_thread_was_left_expanded() -> None:
    gateway = MailGateway(rows=outlook_rows(BUDGET, REVIEW))
    gateway.panes = {"row1": REVIEW_PANE, "child0": REVIEW_PANE}
    gateway.expand_on_select["row1"] = "  Expanded,  2 messages,  Atlas review,     8:40 AM,     "
    rig = mail_rig(gateway)
    key = rig.mail.conversations("Inbox", False, None, 0)[1].key

    first = rig.mail.read(key, None)
    gateway.rows.insert(
        2,
        Node(
            role="AXRow",
            description="  Omar Haddad, Atlas review,   8:40 AM,        See you at ten",
            handle="child0",
        ),
    )
    second = rig.mail.read(key, None)

    assert first.body == second.body == "See you at ten"


def test_the_list_that_did_not_change_with_the_tab_is_an_error_and_not_the_wrong_mail() -> None:
    gateway = MailGateway(rows=outlook_rows(BUDGET))
    gateway.stale_tab_rows = True
    rig = mail_rig(gateway)

    with pytest.raises(UiTimeoutError, match="kept showing the other tab's mail"):
        rig.mail.conversations("Inbox", False, None, 0, view=MailView.OTHER)
