from __future__ import annotations

from dataclasses import replace
from datetime import date

import pytest

from office_mcp.features.outlook.matching import (
    pane_identity,
    preview_fits,
    same_conversation,
    sent_fits,
    subject_fits,
)
from office_mcp.features.outlook.models import Email, Summary

TODAY = date(2026, 7, 22)
ROW = Summary(
    key="aaaaaaaaaaaa",
    index=1,
    group="Today",
    flags=(),
    unread=False,
    unread_count=0,
    message_count=1,
    title="Alice Example, Project Atlas budget",
    meeting="",
    time_label="9:15 AM",
    date="2026-07-22",
    preview="Hi Jane, the numbers are attached for your review before Sunday",
)
MAIL = Email(
    subject="Re: Project Atlas budget",
    tags=(),
    sender=None,
    recipients={},
    hidden_recipients={},
    sent="Today at 9:15",
    notes=(),
    body="",
    truncated=False,
    lead="Hi Jane, the numbers are attached for your review before Sunday. Thanks",
)


def test_a_selected_row_is_the_asked_one_after_only_its_key_changed() -> None:
    renamed = replace(ROW, key="ffffffffffff", title="Alice Example, Re: Project Atlas budget")

    assert same_conversation(ROW, ROW)
    assert same_conversation(renamed, ROW)


@pytest.mark.parametrize(
    "other",
    [
        replace(ROW, key="f" * 12, time_label="8:40 AM"),
        replace(ROW, key="f" * 12, title="Alice Example, Project Atlas timeline"),
        replace(ROW, key="f" * 12, preview="Two alerts are still open on the cluster this morning"),
    ],
    ids=["time", "subject", "preview"],
)
def test_a_selected_row_that_differs_in_one_thing_is_another_conversation(other: Summary) -> None:
    assert not same_conversation(other, ROW)


@pytest.mark.parametrize(
    ("sent", "time_label", "day", "fits"),
    [
        ("Today at 9:15", "9:15 AM", "2026-07-22", True),
        ("Today at 21:15", "9:15 PM", "2026-07-22", True),
        ("Today at 9:15 PM", "21:15", "2026-07-22", True),
        ("Today at 12:05 AM", "0:05", "2026-07-22", True),
        ("Today at 9:16", "9:15 AM", "2026-07-22", False),
        ("Yesterday at 9:15", "Yesterday", "2026-07-21", True),
        ("Yesterday at 9:15", "9:15 AM", "2026-07-22", False),
        ("Monday, 13 July 2026 at 10:00", "13/07/2026", "2026-07-13", True),
        ("Monday, 13 July 2026 at 1:57 PM", "13/07/2026", "2026-07-13", True),
        ("Monday, July 13, 2026 at 1:57 PM", "7/13/2026", "2026-07-13", True),
        ("Monday, 13 July 2026 at 10:00", "14/07/2026", "2026-07-14", False),
        ("Monday, 13 July 2025 at 10:00", "13/07/2026", "2026-07-13", False),
        ("Friday, 31 February 2026 at 10:00", "28/02/2026", "2026-02-28", False),
        ("some other day", "9:15 AM", "2026-07-22", False),
    ],
)
def test_the_sent_time_must_belong_to_the_row(
    sent: str, time_label: str, day: str, fits: bool
) -> None:
    assert sent_fits(sent, replace(ROW, time_label=time_label, date=day), TODAY) is fits


def test_subject_and_preview_must_belong_to_the_row() -> None:
    assert subject_fits(MAIL, ROW)
    assert not subject_fits(replace(MAIL, subject="Atlas review"), ROW)
    assert preview_fits(MAIL, ROW)
    assert preview_fits(MAIL, replace(ROW, preview=""))
    assert not preview_fits(replace(MAIL, lead="Two alerts are still open"), ROW)


def test_the_external_sender_tip_in_a_preview_is_not_part_of_the_mail() -> None:
    tip = "You don't often get email from alice@example.com. Learn why this is important "

    assert preview_fits(MAIL, replace(ROW, preview=f"{tip}{ROW.preview}"))


def test_an_empty_pane_has_no_identity() -> None:
    assert pane_identity(None) is None
    shown = pane_identity(MAIL)
    assert shown is not None and shown.sender == ""
