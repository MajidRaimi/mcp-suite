from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest
from fakes.p3_compose import HISTORY, OWNER, SIGNATURE, FakeDraft, inbox_key
from fakes.p10_drafts import SUBJECT, TEXT, DraftRig, draft_rig
from fakes.trees import outlook_row

from office_mcp.features.outlook.compose.gateway import ComposeSurface, RecipientField, ShownMail
from office_mcp.features.outlook.compose.signature import SIGNATURE_MISSING_NOTE
from office_mcp.features.outlook.drafts.models import DraftKind, DraftRequest
from office_mcp.shared.errors import (
    ActionNotVerifiedError,
    AmbiguousTargetError,
    ComposeBusyError,
    ComposeError,
    TargetError,
    TextEntryError,
    error_text,
)

STOCK = "\n\nGet Outlook for Mac\n"


def new_draft(subject: str | None = "Office check new", body: str | None = TEXT) -> DraftRequest:
    return DraftRequest(DraftKind.NEW, to=(OWNER,), subject=subject, body=body)


def test_a_new_draft_is_saved_found_and_never_sent() -> None:
    rig = draft_rig()
    rig.keep_on_leave("Office check new")

    record = rig.drafts.writer.save(new_draft()).to_record()

    assert record["status"] == "saved"
    assert record["to"] == [OWNER]
    assert record["subject"] == "Office check new"
    assert record["replaces"] is None
    assert len(record["key"]) == 12
    assert record["key"] != rig.key
    assert rig.compose.compose.saves == 1
    assert rig.compose.compose.send_presses == 0
    assert rig.compose.compose.discards == 0


def test_a_new_draft_may_have_no_text() -> None:
    rig = draft_rig()
    rig.keep_on_leave("Office check new", "")

    assert rig.drafts.writer.save(new_draft(body=None)).text == ""


def test_a_new_draft_needs_something_to_find_it_by() -> None:
    rig = draft_rig()

    with pytest.raises(ComposeError, match="recipient or a subject"):
        rig.drafts.writer.save(DraftRequest(DraftKind.NEW, body=TEXT))

    assert rig.compose.compose.calls == []


def test_a_draft_that_is_not_found_afterwards_is_not_claimed() -> None:
    rig = draft_rig()

    with pytest.raises(ActionNotVerifiedError, match="Nothing was sent"):
        rig.drafts.writer.save(new_draft())

    assert rig.compose.compose.discards == 0


def test_an_error_before_saving_discards_the_new_mail() -> None:
    rig = draft_rig()
    rig.compose.compose.body_transform = lambda text: f"{text} changed"

    with pytest.raises(TextEntryError):
        rig.drafts.writer.save(new_draft())

    assert rig.compose.compose.saves == 0
    assert rig.compose.compose.discards == 1


def test_a_draft_this_server_may_not_send_is_saved_with_a_note() -> None:
    rig = draft_rig(allowlist="outlook:self")
    rig.keep_on_leave("Office check new")
    request = DraftRequest(
        DraftKind.NEW, to=("bob@example.com",), subject="Office check new", body=TEXT
    )

    saved = rig.drafts.writer.save(request)

    assert any("may not send this draft" in note for note in saved.notes)


def test_a_missing_card_is_reported_for_a_draft() -> None:
    rig = draft_rig(baseline=STOCK)
    rig.compose.card = STOCK
    rig.keep_on_leave("Office check new")

    assert SIGNATURE_MISSING_NOTE in rig.drafts.writer.save(new_draft()).notes


def test_a_reply_draft_answers_the_mail() -> None:
    rig = draft_rig()
    rig.compose.compose.prefilled = {RecipientField.TO: ["omar@example.com"]}
    rig.compose.card = HISTORY
    rig.keep_on_leave("RE: Project Atlas budget")

    saved = rig.drafts.writer.save(DraftRequest(DraftKind.REPLY, ref=inbox_key(), body=TEXT))

    assert saved.page.to == ("omar@example.com",)
    assert any(call.endswith(":Reply") for call in rig.compose.compose.calls)


@pytest.mark.parametrize(
    "request_",
    [
        DraftRequest(DraftKind.REPLY, ref="0123456789ab", to=(OWNER,), body=TEXT),
        DraftRequest(DraftKind.REPLY, ref="0123456789ab", subject="Other", body=TEXT),
        DraftRequest(DraftKind.NEW, ref="0123456789ab", to=(OWNER,)),
        DraftRequest(DraftKind.EDIT, ref="0123456789ab"),
    ],
)
def test_fields_that_do_not_belong_to_the_kind_are_refused(request_: DraftRequest) -> None:
    rig = draft_rig()

    with pytest.raises(ComposeError):
        rig.drafts.writer.save(request_)

    assert rig.compose.compose.calls == []


def test_an_edit_changes_only_the_text_above_the_signature() -> None:
    rig = draft_rig()
    rig.keep_on_leave(preview="New words")

    saved = rig.drafts.writer.save(DraftRequest(DraftKind.EDIT, ref=rig.key, body="New words"))

    assert saved.page.body == f"New words{SIGNATURE}"
    assert saved.page.to == (OWNER,)
    assert saved.page.subject == SUBJECT
    assert saved.replaces == rig.key
    assert saved.page.key != rig.key
    assert "clear:To" not in rig.compose.compose.calls


def test_an_edit_of_the_recipients_leaves_the_text_alone() -> None:
    rig = draft_rig()
    rig.keep_on_leave()

    saved = rig.drafts.writer.save(
        DraftRequest(DraftKind.EDIT, ref=rig.key, to=("bob@example.com",), cc=(OWNER,))
    )

    assert saved.page.to == ("bob@example.com",)
    assert saved.page.cc == (OWNER,)
    assert saved.page.body == f"{TEXT}{SIGNATURE}"
    assert "replace_text" not in rig.compose.compose.calls


def test_an_edit_with_an_unknown_signature_changes_nothing() -> None:
    rig = draft_rig(FakeDraft(subject=SUBJECT, body=f"{TEXT}\nSomebody Else"))

    with pytest.raises(ComposeError, match="cannot tell your text"):
        rig.drafts.writer.save(DraftRequest(DraftKind.EDIT, ref=rig.key, body="New words"))

    assert rig.compose.compose.saves == 0
    assert "replace_text" not in rig.compose.compose.calls
    assert rig.compose.compose.discards == 1
    assert rig.compose.compose.calls[-1] == "leave"


def test_a_scheduled_mail_is_not_edited() -> None:
    rig = draft_rig()
    rig.compose.compose.draft_error = ComposeError("Outlook did not open the draft")
    rig.compose.schedule.notice = "This message is scheduled to be sent at 29/12/2026, 16:35."

    with pytest.raises(TargetError, match="scheduled"):
        rig.drafts.writer.save(DraftRequest(DraftKind.EDIT, ref=rig.key, subject="Other"))


def test_an_edit_can_add_a_file(tmp_path: Path) -> None:
    folder = tmp_path / "uploads"
    folder.mkdir()
    (folder / "plan.txt").write_text("plan")
    rig = draft_rig(uploads=folder)
    rig.compose.attachments.names.append("old.txt")
    rig.keep_on_leave()

    saved = rig.drafts.writer.save(
        DraftRequest(DraftKind.EDIT, ref=rig.key, attachments=("plan.txt",))
    )

    assert saved.page.attachments == ("old.txt", "plan.txt")


def test_an_edit_that_fails_midway_says_the_draft_may_be_partly_changed() -> None:
    rig = draft_rig()
    rig.compose.compose.body_transform = lambda text: f"{text} changed"

    with pytest.raises(TextEntryError) as caught:
        rig.drafts.writer.save(DraftRequest(DraftKind.EDIT, ref=rig.key, body="New words"))

    assert "part of the change" in error_text(caught.value)
    assert rig.compose.compose.saves == 0
    assert rig.compose.compose.calls[-1] == "leave"


def test_the_key_is_taken_only_after_the_saved_row_stops_changing(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    rig = draft_rig()
    subject = "Office check new"
    tracker = rig.compose.service.dispatcher.tracker
    before = tracker.draft_keys()
    rig.compose.put_in_drafts(subject, "Hel", time_label="9:28 AM")
    early = tracker.drafts()
    rows = rig.compose.outlook.folder_rows_by_name["Drafts"]
    rows.pop(0)
    rig.compose.put_in_drafts(subject, TEXT, time_label="9:29 AM")
    late = tracker.drafts()
    listings = [early, early, late]
    monkeypatch.setattr(tracker, "drafts", lambda: listings.pop(0) if listings else late)

    found = tracker.changed_draft(before, ShownMail(subject, f"{TEXT}{SIGNATURE}"))

    [settled] = [row.summary.key for row in late if row.summary.key not in before]
    assert found is not None
    assert found.summary.key == settled


@pytest.mark.parametrize("change", [{"body": "New words"}, {"cc": ("bob@example.com",)}])
def test_an_edited_draft_with_the_stock_signature_brings_the_warning(
    change: dict[str, Any],
) -> None:
    rig = draft_rig(FakeDraft(subject=SUBJECT, body=f"{TEXT}{STOCK}"))
    rig.compose.card = STOCK
    rig.keep_on_leave(preview=change.get("body", TEXT))

    saved = rig.drafts.writer.save(DraftRequest(DraftKind.EDIT, ref=rig.key, **change))

    assert SIGNATURE_MISSING_NOTE in saved.notes


def test_a_draft_with_a_look_alike_is_not_edited() -> None:
    rig = draft_rig()
    first = rig.compose.outlook.folder_rows_by_name["Drafts"][0]
    second = rig.compose.put_in_drafts(SUBJECT, TEXT, time_label="8:10 AM")
    rig.compose.outlook.folder_rows_by_name["Drafts"] = [first, second]
    rig.compose.outlook.rows = [first, second]

    with pytest.raises(AmbiguousTargetError, match="same start of its text"):
        rig.drafts.writer.save(DraftRequest(DraftKind.EDIT, ref=rig.key, body="New words"))

    assert "replace_text" not in rig.compose.compose.calls


def test_drafts_is_not_on_screen_when_a_new_draft_opens(monkeypatch: pytest.MonkeyPatch) -> None:
    rig = draft_rig()
    rig.keep_on_leave("Office check new")
    shown: list[str] = []
    opened = rig.compose.compose.open_new

    def open_new() -> ComposeSurface:
        shown.append(rig.compose.outlook.folder)
        return opened()

    monkeypatch.setattr(rig.compose.compose, "open_new", open_new)

    rig.drafts.writer.save(new_draft())

    assert shown == ["Sent Items"]


def test_an_owner_draft_that_changed_meanwhile_is_not_the_new_draft() -> None:
    rig = draft_rig()
    rig.compose.compose.on_leave = lambda: put(
        rig, ("The Boss", "Mine", "My private text", "9:29 AM")
    )

    with pytest.raises(ActionNotVerifiedError, match="Nothing was sent"):
        rig.drafts.writer.save(new_draft(subject=None))


def test_a_new_draft_is_found_next_to_an_owner_draft_that_changed() -> None:
    rig = draft_rig()
    rig.compose.compose.on_leave = lambda: put(
        rig,
        ("The Boss", "Mine", "My private text", "9:29 AM"),
        ("bob@example.com", "No subject", f"{TEXT} Jane Doe Example Corp", "9:29 AM"),
        ("Jane Doe", "No subject", f"{TEXT} Jane Doe Example Corp", "9:29 AM"),
    )

    saved = rig.drafts.writer.save(new_draft(subject=None))

    listed = rig.compose.service.dispatcher.tracker.drafts()
    assert saved.page.key == listed[2].summary.key


def put(rig: DraftRig, *rows: tuple[str, str, str, str]) -> None:
    listed = [
        outlook_row(f"{who}, {subject},     {time},        {preview}", handle=f"{who}-{subject}")
        for who, subject, preview, time in rows
    ]
    rig.compose.outlook.folder_rows_by_name["Drafts"] = listed
    if rig.compose.outlook.folder == "Drafts":
        rig.compose.outlook.rows = listed


def test_a_draft_with_the_same_text_for_somebody_else_stops_the_edit() -> None:
    rig = draft_rig()
    put(rig, ("Jane Doe", SUBJECT, TEXT, "9:28 AM"), ("Bob Ray", SUBJECT, TEXT, "8:10 AM"))
    key = rig.compose.service.dispatcher.tracker.drafts()[0].summary.key

    with pytest.raises(AmbiguousTargetError, match="same start of its text"):
        rig.drafts.writer.save(DraftRequest(DraftKind.EDIT, ref=key, body="New words"))

    assert "replace_text" not in rig.compose.compose.calls


def test_owner_notes_that_open_as_the_new_draft_are_left_alone() -> None:
    rig = draft_rig(baseline="\nprivate notes, do not send")
    put(rig, ("(no recipient)", "No subject", "private notes, do not send", "9:20 AM"))

    with pytest.raises(ComposeBusyError, match="untitled draft"):
        rig.drafts.writer.save(new_draft())

    assert rig.compose.compose.saves == 0
    assert rig.compose.compose.discards == 0
