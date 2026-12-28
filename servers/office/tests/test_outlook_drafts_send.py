from __future__ import annotations

from dataclasses import replace
from typing import Any

import pytest
from fakes.clock import FakeClock
from fakes.guard import RecordingGuard
from fakes.lock import MemoryUiLock
from fakes.p3_compose import OWNER, SIGNATURE, FakeDraft
from fakes.p10_drafts import SUBJECT, TEXT, DraftRig, draft_rig

from office_mcp.features.outlook.compose.gateway import ComposeSurface
from office_mcp.features.outlook.compose.signature import SIGNATURE_MISSING_NOTE
from office_mcp.features.outlook.compose.writer import SignatureLook
from office_mcp.features.outlook.drafts.models import DraftKind, DraftRequest, DraftSend
from office_mcp.features.outlook.drafts.tools import DraftTools
from office_mcp.shared.drafts import Channel, Draft, Review
from office_mcp.shared.errors import (
    ComposeError,
    OfficeError,
    RecipientNotAllowedError,
    TargetError,
    TargetNotFoundError,
    error_text,
)
from office_mcp.shared.owner import Owner
from office_mcp.shared.registry import EXPERIMENTAL_PREFIX, Effect, Stability, ToolGroup
from office_mcp.shared.results import SendStatus
from office_mcp.shared.runner import Lazy, Runner

QUOTE = "\n\nFrom: Bob Sample <bob@example.com>\nSubject: Plan\n\nEarlier words"


def request(rig: DraftRig, **changes: Any) -> DraftSend:
    return replace(DraftSend(ref=rig.key, to=(OWNER,), subject=SUBJECT), **changes)


def sending_rig(draft: FakeDraft | None = None, allowlist: str | None = None) -> DraftRig:
    rig = draft_rig(draft, allowlist=allowlist)

    def sent() -> None:
        rig.compose.outlook.folder_rows_by_name["Drafts"] = []
        rig.compose.deliver_to_sent(SUBJECT)

    rig.compose.compose.on_send = sent
    return rig


def test_a_named_draft_is_sent_and_found_in_sent() -> None:
    rig = sending_rig()

    result = rig.drafts.sender.send(request(rig), rig.compose.deadline(90))

    assert result.status is SendStatus.SENT
    assert result.to_record()["text_sent"] == TEXT
    assert rig.compose.compose.send_presses == 1
    assert rig.compose.guard.reviewed[-1].body == TEXT


@pytest.mark.parametrize(
    ("changes", "shown"),
    [
        ({"to": ("bob@example.com",)}, OWNER),
        ({"subject": "Another"}, SUBJECT),
        ({"cc": ("bob@example.com",)}, "Cc is"),
        ({"attachments": ("plan.txt",)}, "attachments are"),
    ],
)
def test_a_draft_that_differs_is_refused_with_its_real_values(
    changes: dict[str, Any], shown: str
) -> None:
    rig = sending_rig()
    rig.keep_on_leave()

    with pytest.raises(ComposeError, match="not what you named") as caught:
        rig.drafts.sender.send(request(rig, **changes), rig.compose.deadline(90))

    assert shown in str(caught.value)
    [current] = rig.compose.service.dispatcher.tracker.draft_keys()
    assert current != rig.key
    assert f"the key of the draft is now {current}" in error_text(caught.value)
    assert rig.compose.compose.send_presses == 0
    assert rig.compose.compose.discards == 1
    assert rig.compose.compose.calls[-1] == "leave"


def test_an_attachment_nobody_mentioned_is_refused() -> None:
    rig = sending_rig()
    rig.compose.attachments.names.append("secret.txt")

    with pytest.raises(ComposeError, match=r"secret\.txt"):
        rig.drafts.sender.send(request(rig), rig.compose.deadline(90))


def test_only_the_owners_words_are_judged_in_a_reply_draft() -> None:
    rig = sending_rig(FakeDraft(subject=SUBJECT, body=f"{TEXT}{SIGNATURE}{QUOTE}"))

    rig.drafts.sender.send(request(rig), rig.compose.deadline(90))

    assert rig.compose.guard.reviewed[-1].body == TEXT


def test_text_that_cannot_be_told_from_a_quote_is_refused() -> None:
    rig = sending_rig(FakeDraft(subject=SUBJECT, body=f"{TEXT}{QUOTE}"))

    with pytest.raises(ComposeError, match="cannot tell your text"):
        rig.drafts.sender.send(request(rig), rig.compose.deadline(90))

    assert rig.compose.compose.send_presses == 0


def test_a_draft_without_own_text_is_refused() -> None:
    rig = sending_rig(FakeDraft(subject=SUBJECT, body=SIGNATURE))

    with pytest.raises(ComposeError, match="no text of your own"):
        rig.drafts.sender.send(request(rig), rig.compose.deadline(90))


def test_text_the_persona_would_change_is_refused_and_not_sent_as_it_is() -> None:
    rig = sending_rig()
    fixed = Review(
        draft=Draft(channel=Channel.EMAIL, body=f"{TEXT}\n\nBest regards,", subject=SUBJECT),
        violations=(),
        fixes=(),
        persona_version="test",
    )
    guard: RecordingGuard = rig.compose.guard
    guard.scripted = [fixed]

    with pytest.raises(ComposeError, match="kind=edit"):
        rig.drafts.sender.send(request(rig), rig.compose.deadline(90))

    assert rig.compose.compose.send_presses == 0


def test_a_recipient_outside_the_allowlist_is_refused_before_anything_opens() -> None:
    rig = sending_rig(FakeDraft(to=("bob@example.com",), subject=SUBJECT), "outlook:self")

    with pytest.raises(RecipientNotAllowedError):
        rig.drafts.sender.send(request(rig, to=("bob@example.com",)), rig.compose.deadline(90))

    assert rig.compose.compose.calls == []


def test_a_dry_run_reads_the_draft_and_returns_its_new_key() -> None:
    rig = sending_rig()
    rig.keep_on_leave()

    result = rig.drafts.sender.send(request(rig, dry_run=True), rig.compose.deadline(90))

    assert result.status is SendStatus.DRY_RUN
    assert len(result.message_ref) == 12
    assert result.message_ref != rig.key
    assert rig.compose.compose.send_presses == 0


def test_a_draft_with_the_stock_signature_brings_the_warning() -> None:
    rig = sending_rig(FakeDraft(subject=SUBJECT, body=f"{TEXT}\n\nGet Outlook for Mac\n"))

    result = rig.drafts.sender.send(request(rig), rig.compose.deadline(90))

    assert SIGNATURE_MISSING_NOTE in result.notes


def test_a_draft_that_stays_after_send_is_reported_as_not_sent() -> None:
    rig = draft_rig()

    result = rig.drafts.sender.send(request(rig), rig.compose.deadline(90))

    assert result.status is SendStatus.NOT_SENT


def test_a_draft_is_read_with_its_current_key() -> None:
    rig = draft_rig()
    rig.keep_on_leave()
    row = rig.compose.service.dispatcher.tracker.drafts()[0]

    def show() -> None:
        rig.compose.compose.show_draft(FakeDraft(subject=SUBJECT))

    rig.compose.compose.on_row = show

    page = rig.drafts.reader.read(row)

    assert page.to == (OWNER,)
    assert page.subject == SUBJECT
    assert page.scheduled_for == ""
    assert page.key != rig.key


def test_a_row_that_opens_nothing_is_an_error() -> None:
    rig = draft_rig()
    row = rig.compose.service.dispatcher.tracker.drafts()[0]

    with pytest.raises(OfficeError, match="nothing was read"):
        rig.drafts.reader.read(row)


def test_the_draft_tools_are_experimental_and_grouped() -> None:
    rig = draft_rig()
    runner = Runner(MemoryUiLock(), FakeClock(), lock_timeout=20, stale_after=10)
    tools = DraftTools(runner, Lazy(lambda: rig.drafts), Owner("Jane Doe"), lambda _c: "Rules.")

    save, send = tools.specs()

    assert (save.name, save.group, save.effect) == (
        "outlook_draft_save",
        ToolGroup.ORGANIZE,
        Effect.WRITES_LOCAL,
    )
    assert (send.name, send.group, send.effect) == (
        "outlook_draft_send",
        ToolGroup.SEND,
        Effect.SENDS,
    )
    for spec in (save, send):
        assert spec.stability is Stability.EXPERIMENTAL
        assert spec.description.startswith(EXPERIMENTAL_PREFIX)
        assert "\u2013" not in spec.description
        assert "\u2014" not in spec.description


def moved_rig(body: str = f"{TEXT}{SIGNATURE}") -> tuple[DraftRig, str]:
    rig = sending_rig()
    rig.keep_on_leave()
    saved = rig.drafts.writer.save(DraftRequest(DraftKind.EDIT, ref=rig.key, body=TEXT))
    rig.compose.put_in_drafts(SUBJECT, TEXT, time_label="9:34 AM")
    rig.compose.compose.draft = FakeDraft(to=(OWNER,), subject=SUBJECT, body=body)
    return rig, saved.page.key


def test_a_saved_draft_is_found_again_after_outlook_gives_it_a_later_time() -> None:
    rig, key = moved_rig()

    result = rig.drafts.sender.send(request(rig, ref=key), rig.compose.deadline(90))

    assert result.status is SendStatus.SENT


def test_a_draft_that_was_changed_by_hand_since_it_was_saved_is_not_sent() -> None:
    rig, key = moved_rig(f"{TEXT}\nand more{SIGNATURE}")

    with pytest.raises(TargetError, match="changed since"):
        rig.drafts.sender.send(request(rig, ref=key), rig.compose.deadline(90))

    assert rig.compose.compose.send_presses == 0


def test_a_moved_draft_with_a_double_is_not_guessed() -> None:
    rig, key = moved_rig()
    first = rig.compose.put_in_drafts(SUBJECT, TEXT, time_label="9:34 AM")
    second = rig.compose.put_in_drafts(SUBJECT, TEXT, time_label="9:35 AM")
    rig.compose.outlook.folder_rows_by_name["Drafts"] = [second, first]
    rig.compose.outlook.rows = [second, first]

    with pytest.raises(TargetNotFoundError):
        rig.drafts.sender.send(request(rig, ref=key), rig.compose.deadline(90))


@pytest.mark.parametrize("dry_run", [True, False])
@pytest.mark.parametrize("quote", ["", QUOTE])
def test_text_below_the_signature_is_never_sent_unseen(dry_run: bool, quote: str) -> None:
    body = f"{TEXT}{SIGNATURE}\n\nInternal notes: do not send{quote}"
    rig = sending_rig(FakeDraft(subject=SUBJECT, body=body))

    with pytest.raises(ComposeError, match="Internal notes"):
        rig.drafts.sender.send(request(rig, dry_run=dry_run), rig.compose.deadline(90))

    assert rig.compose.compose.send_presses == 0


def test_a_draft_does_not_count_as_its_own_duplicate() -> None:
    rig = sending_rig()

    rig.drafts.sender.send(request(rig), rig.compose.deadline(90))

    assert not any(call.startswith("show_row") for call in rig.compose.compose.calls)


def opened_in(rig: DraftRig, monkeypatch: pytest.MonkeyPatch) -> list[str]:
    folders: list[str] = []
    opened = rig.compose.compose.open_new

    def open_new() -> ComposeSurface:
        folders.append(rig.compose.outlook.folder)
        return opened()

    monkeypatch.setattr(rig.compose.compose, "open_new", open_new)
    return folders


def test_the_signature_is_never_looked_up_with_drafts_on_screen(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    rig = sending_rig()
    folders = opened_in(rig, monkeypatch)
    rig.compose.outlook.folder = "Drafts"

    rig.compose.service.dispatcher.labels.look()
    rig.drafts.sender.send(request(rig, dry_run=True), rig.compose.deadline(90))

    assert folders == ["Sent Items", "Sent Items"]


def moves_on_look(rig: DraftRig, monkeypatch: pytest.MonkeyPatch, preview: str) -> None:
    labels = rig.compose.service.dispatcher.labels
    look = labels.look_in_scope

    def look_and_move() -> SignatureLook:
        found = look()
        rig.compose.put_in_drafts(SUBJECT, preview, time_label="9:29 AM")
        return found

    monkeypatch.setattr(labels, "look_in_scope", look_and_move)


def test_a_key_that_changes_during_the_send_is_followed(monkeypatch: pytest.MonkeyPatch) -> None:
    rig = sending_rig()
    moves_on_look(rig, monkeypatch, TEXT)

    result = rig.drafts.sender.send(request(rig), rig.compose.deadline(90))

    assert result.status is SendStatus.SENT


def test_a_draft_whose_text_changes_during_the_send_is_refused(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    rig = sending_rig()
    moves_on_look(rig, monkeypatch, "Other text")

    with pytest.raises(TargetNotFoundError):
        rig.drafts.sender.send(request(rig), rig.compose.deadline(90))

    assert rig.compose.compose.send_presses == 0


@pytest.mark.parametrize("quote", ["", QUOTE])
def test_text_below_a_from_line_that_starts_no_quoted_mail_is_never_sent_unseen(
    quote: str,
) -> None:
    body = f"{TEXT}{SIGNATURE}\n\nFrom: Monday we meet\nInternal notes: do not send{quote}"
    rig = sending_rig(FakeDraft(subject=SUBJECT, body=body))

    with pytest.raises(ComposeError, match="From: Monday we meet"):
        rig.drafts.sender.send(request(rig), rig.compose.deadline(90))

    assert rig.compose.compose.send_presses == 0


@pytest.mark.parametrize("field", ["Date: 19 July 2026 at 11:20", "Sent: Monday", "To: Jane"])
def test_a_quoted_mail_below_the_signature_is_not_the_owners_text(field: str) -> None:
    quote = f"\n\nFrom: Bob Sample <bob@example.com>\n{field}\nSubject: Plan\n\nEarlier words"
    rig = sending_rig(FakeDraft(subject=SUBJECT, body=f"{TEXT}{SIGNATURE}{quote}"))

    result = rig.drafts.sender.send(request(rig), rig.compose.deadline(90))

    assert result.status is SendStatus.SENT
