from __future__ import annotations

import stat
from pathlib import Path

import pytest
from fakes.p3_compose import OFFERED, OWNER, ComposeRig, FakeCompose, compose_rig, inbox_key

from office_mcp.features.outlook.compose.gateway import RecipientField
from office_mcp.features.outlook.compose.labels import LabelBook, LabelError
from office_mcp.features.outlook.compose.mails import NewMail, ReplyMail
from office_mcp.features.outlook.compose.sensitivity import (
    LabelPath,
    require_label,
    shown_path,
    shows_label,
)
from office_mcp.shared.errors import ComposeError, TextEntryError
from office_mcp.shared.results import SendStatus

SUBJECT = "Project Atlas budget"
INSIDE = "bob@example.com"
OUTSIDE = "carol@contoso.com"
INTERNAL: LabelPath = ("Confidential", "Internal")


def mail(
    to: tuple[str, ...] = (INSIDE,), sensitivity: LabelPath = (), dry_run: bool = False
) -> NewMail:
    return NewMail(to=to, subject=SUBJECT, body="Hello", sensitivity=sensitivity, dry_run=dry_run)


def reply_rig(carried: str, default: LabelPath = ("General",)) -> ComposeRig:
    compose = FakeCompose(
        prefilled={RecipientField.TO: ["omar@example.com"]}, carried_label=carried
    )
    return compose_rig(compose=compose, default_label=default)


def reply(sensitivity: LabelPath = ()) -> ReplyMail:
    return ReplyMail(key=inbox_key(), body="Hello", sensitivity=sensitivity)


@pytest.mark.parametrize("dry_run", [False, True])
def test_the_default_label_is_used_and_named_inside_the_company(dry_run: bool) -> None:
    rig = compose_rig(default_label=INTERNAL)

    record = rig.service.send(mail(dry_run=dry_run), rig.deadline()).to_record()

    assert record["sensitivity"] == ["Confidential", "Internal"]
    assert record["sensitivity_source"] == "default"
    assert ("sensitivity:Confidential/Internal" in rig.compose.calls) is not dry_run


@pytest.mark.parametrize("dry_run", [False, True])
@pytest.mark.parametrize(
    "to", [(OUTSIDE,), (INSIDE, OUTSIDE), ("bob@mail.example.com",), ("bob@notexample.com",)]
)
def test_an_outside_recipient_needs_an_explicit_label(to: tuple[str, ...], dry_run: bool) -> None:
    rig = compose_rig(default_label=INTERNAL)

    with pytest.raises(LabelError) as caught:
        rig.service.send(mail(to=to, dry_run=dry_run), rig.deadline())

    assert to[-1] in str(caught.value)
    assert '["Confidential", "Partners"]' in str(caught.value)
    assert rig.compose.calls == []
    assert rig.scope_log == []


def test_an_explicit_label_reaches_an_outside_recipient() -> None:
    rig = compose_rig(default_label=INTERNAL)

    record = rig.service.send(
        mail(to=(OUTSIDE,), sensitivity=("Confidential", "Partners")), rig.deadline()
    ).to_record()

    assert record["sensitivity_source"] == "explicit"
    assert "sensitivity:Confidential/Partners" in rig.compose.calls


@pytest.mark.parametrize("dry_run", [False, True])
def test_without_a_default_the_error_lists_the_labels(dry_run: bool) -> None:
    rig = compose_rig(default_label=())

    with pytest.raises(LabelError) as caught:
        rig.service.send(mail(dry_run=dry_run), rig.deadline())

    message = str(caught.value)
    assert "Pass sensitivity" in message
    assert '["General"], ["Confidential", "Internal"], ["Confidential", "Partners"]' in message
    assert rig.compose.calls == []


def test_no_default_is_used_while_the_own_address_is_unknown() -> None:
    rig = compose_rig(owner=None)

    with pytest.raises(LabelError, match="own address could not be read"):
        rig.service.send(mail(to=(OWNER,)), rig.deadline())


@pytest.mark.parametrize("path", [("Secret",), ("Confidential",)])
def test_a_label_outlook_does_not_offer_fails_a_dry_run(path: LabelPath) -> None:
    rig = compose_rig()

    with pytest.raises(LabelError, match="does not offer"):
        rig.service.send(mail(sensitivity=path, dry_run=True), rig.deadline())

    assert "press_send" not in rig.compose.calls
    assert rig.compose.open == []


def test_unknown_labels_are_read_once_from_a_blank_mail() -> None:
    book = LabelBook()
    rig = compose_rig(default_label=(), book=book)

    for _ in range(2):
        with pytest.raises(LabelError, match="Pass sensitivity"):
            rig.service.send(mail(), rig.deadline())

    assert rig.compose.calls == ["open_new", "dismiss_popovers", "discard"]
    assert book.offered() == OFFERED


def test_an_outlook_without_labels_sends_without_one() -> None:
    rig = compose_rig(compose=FakeCompose(offered=()), default_label=(), book=LabelBook(offered=()))

    result = rig.service.send(mail(to=(OUTSIDE,)), rig.deadline())

    assert result.status is SendStatus.UNCONFIRMED
    assert "sensitivity" not in result.to_record()
    assert rig.compose.send_presses == 1


@pytest.mark.parametrize(
    ("asked", "source"),
    [((), "kept"), (INTERNAL, "explicit"), (("confidential", "INTERNAL"), "explicit")],
)
def test_a_label_the_reply_already_carries_is_not_picked_again(
    asked: LabelPath, source: str
) -> None:
    rig = reply_rig("Confidential\\Internal", default=INTERNAL)

    record = rig.service.reply(reply(asked), rig.deadline()).to_record()

    assert record["sensitivity_source"] == source
    assert not any(call.startswith("sensitivity") for call in rig.compose.calls)
    assert rig.compose.send_presses == 1


def test_a_default_never_replaces_the_label_a_reply_carries() -> None:
    rig = reply_rig("Confidential\\Partners")

    record = rig.service.reply(reply(), rig.deadline()).to_record()

    assert record["sensitivity"] == ["Confidential", "Partners"]
    assert record["sensitivity_source"] == "kept"
    assert any("already carried" in note for note in record["notes"])
    assert not any(call.startswith("sensitivity") for call in rig.compose.calls)


@pytest.mark.parametrize("offered", [None, ()])
def test_a_reply_keeps_its_label_while_the_menu_cannot_be_read(
    offered: tuple[LabelPath, ...] | None,
) -> None:
    rig = reply_rig("Confidential\\Partners")
    rig.compose.offered = offered

    record = rig.service.reply(reply(), rig.deadline()).to_record()

    assert record["sensitivity"] == ["Confidential", "Partners"]
    assert record["sensitivity_source"] == "kept"
    assert not any(call.startswith("sensitivity") for call in rig.compose.calls)


@pytest.mark.parametrize("carried", ["Board only", "Old\\Internal"])
def test_a_label_that_is_not_offered_is_never_replaced_by_the_default(carried: str) -> None:
    rig = reply_rig(carried)

    with pytest.raises(LabelError, match="already carries the label"):
        rig.service.reply(reply(), rig.deadline())

    assert not any(call.startswith("sensitivity") for call in rig.compose.calls)
    assert rig.compose.send_presses == 0
    assert rig.compose.discards == 1


def test_a_label_with_two_parents_is_never_replaced_by_the_default() -> None:
    twins: tuple[LabelPath, ...] = (("General",), ("A", "Internal"), ("B", "Internal"))
    rig = reply_rig("Internal")
    rig.compose.offered = twins
    rig.compose.label_has_tooltip = False

    with pytest.raises(LabelError, match="already carries the label"):
        rig.service.reply(reply(), rig.deadline())

    assert rig.compose.send_presses == 0


def test_plain_text_next_to_the_editor_is_no_label() -> None:
    rig = reply_rig("Draft saved just now")
    rig.compose.label_has_tooltip = False

    record = rig.service.reply(reply(), rig.deadline()).to_record()

    assert record["sensitivity_source"] == "default"
    assert "sensitivity:General" in rig.compose.calls


@pytest.mark.parametrize("known", [(), OFFERED])
def test_an_outside_mail_is_refused_once_the_open_mail_shows_labels(
    known: tuple[LabelPath, ...],
) -> None:
    rig = compose_rig(book=LabelBook(offered=()))
    rig.compose.offered = known

    result = None
    if known:
        with pytest.raises(LabelError, match="outside the owner's company"):
            rig.service.send(mail(to=(OUTSIDE,)), rig.deadline())
    else:
        result = rig.service.send(mail(to=(OUTSIDE,)), rig.deadline())

    assert (result is None) is bool(known)
    assert rig.compose.send_presses == (0 if known else 1)


@pytest.mark.parametrize("offered", [None, ()])
def test_a_mail_is_not_sent_while_the_labels_cannot_be_read(
    offered: tuple[LabelPath, ...] | None,
) -> None:
    rig = compose_rig(compose=FakeCompose(offered=offered))

    with pytest.raises(LabelError, match="could not be read"):
        rig.service.send(mail(), rig.deadline())

    assert rig.compose.send_presses == 0
    assert rig.compose.discards == 1


@pytest.mark.parametrize("dry_run", [False, True])
def test_never_read_labels_refuse_a_mail(dry_run: bool) -> None:
    rig = compose_rig(compose=FakeCompose(offered=None), book=LabelBook())

    with pytest.raises(LabelError, match="could not be read"):
        rig.service.send(mail(to=(OUTSIDE,), dry_run=dry_run), rig.deadline())

    assert rig.compose.send_presses == 0


def test_an_explicit_label_is_still_picked_from_the_button_while_the_menu_is_unreadable() -> None:
    rig = compose_rig(compose=FakeCompose(offered=None))

    record = rig.service.send(mail(sensitivity=INTERNAL), rig.deadline()).to_record()

    assert record["sensitivity_source"] == "explicit"
    assert "sensitivity:Confidential/Internal" in rig.compose.calls


def test_an_empty_reading_never_replaces_known_labels(tmp_path: Path) -> None:
    file = tmp_path / "labels.json"
    book = LabelBook(file)
    book.learn(OFFERED)
    book.learn(())

    assert book.offered() == OFFERED
    assert LabelBook(file).offered() == OFFERED


def test_an_empty_reading_is_never_stored(tmp_path: Path) -> None:
    file = tmp_path / "labels.json"
    book = LabelBook(file)
    book.learn(())

    assert book.offered() == ()
    assert not file.exists()


def test_a_draft_that_is_gone_is_not_called_discarded() -> None:
    rig = reply_rig("Confidential\\Partners")
    rig.compose.label_error = LabelError("it asked for a reason")
    rig.compose.gone_before_discard = True

    with pytest.raises(LabelError) as caught:
        rig.service.reply(reply(("General",)), rig.deadline())

    notes = " ".join(caught.value.__notes__)
    assert "was not discarded" in notes
    assert "a copy is in Deleted Items" not in notes


def test_a_refused_label_change_discards_the_reply() -> None:
    rig = reply_rig("Confidential\\Partners")
    rig.compose.label_error = LabelError("it asked for a reason")

    with pytest.raises(LabelError):
        rig.service.reply(reply(("General",)), rig.deadline())

    assert rig.compose.send_presses == 0
    assert rig.compose.discards == 1


@pytest.mark.parametrize(
    ("shown", "matches"),
    [
        ("Confidential\\Internal", True),
        ("confidential \\ internal", True),
        ("Internal", True),
        ("Contoso Partners\\Internal", False),
        ("Draft saved for Internal", False),
        ("Confidential", False),
    ],
)
def test_only_the_whole_label_counts_as_shown(shown: str, matches: bool) -> None:
    assert shows_label(shown, INTERNAL) is matches
    if not matches:
        with pytest.raises(TextEntryError):
            require_label([shown], INTERNAL)


def test_an_unclear_label_is_not_guessed() -> None:
    twins: tuple[LabelPath, ...] = (("A", "Internal"), ("B", "Internal"))

    assert shown_path(["Internal"], twins) == ()
    assert shown_path(["B\\Internal"], twins) == ("B", "Internal")


def test_the_label_book_survives_a_restart(tmp_path: Path) -> None:
    file = tmp_path / "cache" / "labels.json"
    LabelBook(file).learn(OFFERED)

    assert LabelBook(file).offered() == OFFERED
    assert stat.S_IMODE(file.stat().st_mode) == 0o600


@pytest.mark.parametrize("content", ["", "{}", '["General"]', "[[1]]", "[[]]", "[]"])
def test_a_broken_label_file_counts_as_unknown(tmp_path: Path, content: str) -> None:
    file = tmp_path / "labels.json"
    file.write_text(content, encoding="utf-8")

    assert LabelBook(file).offered() is None


def test_a_bad_path_is_refused_before_the_labels_are_read() -> None:
    rig = compose_rig(book=LabelBook())

    with pytest.raises(ComposeError, match="at most 3"):
        rig.service.send(mail(sensitivity=("A", "B", "C", "D")), rig.deadline())

    assert rig.compose.calls == []
