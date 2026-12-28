from __future__ import annotations

from dataclasses import replace

import pytest
from fakes.clock import fake_waiter
from fakes.p3_compose import FakeCompose, compose_rig

from office_mcp.features.outlook.compose.mails import NewMail
from office_mcp.features.outlook.compose.signature import (
    SIGNATURE_MISSING_NOTE,
    is_stock_signature,
    own_text,
    settled_baseline,
)
from office_mcp.shared.errors import ComposeError, TextEntryError
from office_mcp.shared.results import SendStatus

STOCK = "\n\nGet Outlook for Mac\n"
CARD = "\n\n\t\nJane\u00a0Doe\n\u200b\u200b\nEngineer\nContoso\nEmail:\u00a0\njane@example.com\n\n"
QUOTE = "\nFrom: Bob Sample <bob@example.com>\nDate: Monday\nSubject: Plan\n\nHello"
SUBJECT = "Office check"


def mail(dry_run: bool = False, body: str = "Hello") -> NewMail:
    return NewMail(to=("jane@example.com",), subject=SUBJECT, body=body, dry_run=dry_run)


@pytest.mark.parametrize(
    ("baseline", "stock"),
    [
        (STOCK, True),
        (CARD, False),
        ("", False),
        (CARD + QUOTE + STOCK, False),
        (STOCK + QUOTE, True),
        ("\n\n--\u00a0\n\n", False),
    ],
)
def test_only_the_owners_own_signature_counts_as_the_stock_one(baseline: str, stock: bool) -> None:
    assert is_stock_signature(baseline) is stock


def test_the_card_that_replaces_the_stock_signature_is_waited_for() -> None:
    seen = [STOCK, STOCK, CARD]

    settled = settled_baseline(lambda: seen.pop(0) if len(seen) > 1 else seen[0], fake_waiter())

    assert settled == CARD


def test_a_signature_that_never_comes_ends_the_wait() -> None:
    assert settled_baseline(lambda: STOCK, fake_waiter()) == STOCK
    assert settled_baseline(lambda: "", fake_waiter()) == ""


def test_a_blank_body_is_given_time_to_get_its_signature() -> None:
    seen = ["", "", "", CARD]

    settled = settled_baseline(lambda: seen.pop(0) if len(seen) > 1 else seen[0], fake_waiter())

    assert settled == CARD


def test_a_send_with_the_stock_signature_warns_that_the_card_is_missing() -> None:
    rig = compose_rig(compose=FakeCompose(baseline=STOCK))
    rig.compose.on_send = lambda: rig.deliver_to_sent(SUBJECT)

    result = rig.service.send(mail(), rig.deadline())

    assert result.status is SendStatus.SENT
    assert SIGNATURE_MISSING_NOTE in result.notes


def test_a_dry_run_opens_one_mail_and_reports_the_missing_card() -> None:
    rig = compose_rig(compose=FakeCompose(baseline=STOCK))

    result = rig.service.send(mail(dry_run=True), rig.deadline())

    assert result.status is SendStatus.DRY_RUN
    assert SIGNATURE_MISSING_NOTE in result.notes
    assert rig.compose.discards == 1
    assert rig.compose.send_presses == 0


def test_a_usual_card_brings_no_warning() -> None:
    rig = compose_rig(compose=FakeCompose(baseline=CARD))
    rig.compose.on_send = lambda: rig.deliver_to_sent(SUBJECT)

    assert SIGNATURE_MISSING_NOTE not in rig.service.send(mail(), rig.deadline()).notes
    again = replace(mail(dry_run=True), allow_duplicate=True)
    assert SIGNATURE_MISSING_NOTE not in rig.service.send(again, rig.deadline()).notes


def test_a_card_that_comes_while_writing_starts_the_mail_again() -> None:
    rig = compose_rig(compose=FakeCompose(baseline=STOCK))
    rig.compose.on_send = lambda: rig.deliver_to_sent(SUBJECT)

    def swap(text: str) -> str:
        if rig.compose.discards == 0:
            rig.compose._base = CARD
            rig.compose.baseline = CARD
        return text

    rig.compose.body_transform = swap

    result = rig.service.send(mail(), rig.deadline(90))

    assert result.status is SendStatus.SENT
    assert SIGNATURE_MISSING_NOTE not in result.notes
    assert rig.compose.discards == 1
    assert rig.compose.send_presses == 1


def test_a_card_that_comes_just_before_send_is_never_sent_unchecked(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    rig = compose_rig(compose=FakeCompose(baseline=STOCK))
    reads = rig.compose.send_button

    def late(surface: object) -> object:
        rig.compose._base = CARD
        return reads(rig.compose.open[-1])

    monkeypatch.setattr(rig.compose, "send_button", late)

    with pytest.raises(TextEntryError, match="changed after it was checked"):
        rig.service.send(mail(), rig.deadline(30))

    assert rig.compose.send_presses == 0


def test_own_text_ends_at_the_signature() -> None:
    found = own_text(f"Hello there\n{CARD}{QUOTE}", CARD)

    assert found.own == "Hello there"
    assert found.own + found.tail == f"Hello there\n{CARD}{QUOTE}"


def test_own_text_is_found_above_the_stock_signature() -> None:
    assert own_text(f"Hello{STOCK}", CARD).own == "Hello"


@pytest.mark.parametrize("body", ["Hello", f"Hello\n{QUOTE}\n{CARD}"])
def test_text_without_its_own_signature_is_refused(body: str) -> None:
    with pytest.raises(ComposeError, match="cannot tell your text"):
        own_text(body, CARD)
