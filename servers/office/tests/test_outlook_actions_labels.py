from __future__ import annotations

from typing import Any

import pytest
from fakes.p2_outlook import ActionsRig, Mail, RowMenuActions, actions_rig, atlas, offsite

from office_mcp.features.outlook.actions.gateway import MoveTarget
from office_mcp.features.outlook.actions.labels import MarkChange
from office_mcp.features.outlook.actions.move import COPY_UNSURE
from office_mcp.features.outlook.actions.snooze import LOOK_IN_SNOOZED, SnoozeUntil
from office_mcp.shared.errors import AccessibilityError, OfficeError, TargetError, error_text
from office_mcp.shared.node import Node


def menu_rig(mails: dict[str, Mail] | None = None, folder: str = "Inbox") -> ActionsRig:
    found = mails or {"m1": atlas(), "m2": offsite()}
    return actions_rig(found, folder=folder, tab=None, make_actions=RowMenuActions)


def menu_of(rig: ActionsRig) -> RowMenuActions:
    assert isinstance(rig.actions, RowMenuActions)
    return rig.actions


def changed(rig: ActionsRig, change: MarkChange, handle: str = "m1") -> dict[str, Any]:
    result = rig.service.change([rig.key(handle)], change, None, rig.deadline())
    record: dict[str, Any] = result.to_record()["results"][0]
    return record


def choices(rig: ActionsRig) -> list[str]:
    return [call for call in rig.outlook.calls if call.startswith("choose:")]


def test_a_category_is_pressed_only_when_it_must_change() -> None:
    rig = menu_rig()
    rig.outlook.mails["m1"].categories = ("Red category",)

    record = changed(rig, MarkChange(add=("blue category", "Red category")))

    assert (record["ok"], record["verified"]) == (True, True)
    assert record["categories"] == {
        "before": ["Red category"],
        "after": ["Blue category", "Red category"],
    }
    assert choices(rig) == ["choose:Categorize > Blue category"]


def test_the_opposite_call_undoes_a_category_and_a_pin() -> None:
    rig = menu_rig()

    changed(rig, MarkChange(pinned=True, add=("Blue category",)))
    assert rig.outlook.mails["m1"].pinned
    record = changed(rig, MarkChange(pinned=False, remove=("Blue category",)))

    assert record["verified"] is True
    assert record["pinned"] == {"before": True, "after": False}
    assert (rig.outlook.mails["m1"].pinned, rig.outlook.mails["m1"].categories) == (False, ())


def test_an_unknown_category_changes_nothing_and_names_the_real_ones() -> None:
    rig = menu_rig()

    record = changed(rig, MarkChange(add=("Blue category", "Clear All")))

    assert record["ok"] is False
    assert "Categories: Blue category, Red category" in record["detail"]
    assert choices(rig) == []


def test_a_pin_that_outlook_does_not_offer_is_not_ok() -> None:
    rig = menu_rig()
    menu_of(rig).offers_pin = False

    record = changed(rig, MarkChange(pinned=True))

    assert record["ok"] is False
    assert "offers no pin" in record["detail"]


def test_a_category_that_does_not_show_is_not_verified() -> None:
    rig = menu_rig()
    menu_of(rig).category_works = False

    record = changed(rig, MarkChange(add=("Blue category",)))

    assert (record["ok"], record["verified"]) == (True, False)
    assert "Check the mail in Outlook" in record["detail"]


@pytest.mark.parametrize(("read", "unread_after"), [(None, True), (True, False)])
def test_an_unread_mail_stays_unread_unless_read_was_asked(
    read: bool | None, unread_after: bool
) -> None:
    rig = menu_rig({"m1": atlas(unread=True), "m2": offsite()})

    record = changed(rig, MarkChange(read=read, add=("Blue category",)))

    assert record["verified"] is True
    assert rig.outlook.mails["m1"].unread is unread_after
    assert rig.outlook.selected == set()


def test_a_change_must_ask_for_something_and_not_for_both() -> None:
    rig = menu_rig()

    with pytest.raises(TargetError, match="pass read"):
        changed(rig, MarkChange())
    with pytest.raises(TargetError, match="same category"):
        changed(rig, MarkChange(add=("Blue",), remove=("blue",)))


def test_read_alone_works_as_before() -> None:
    rig = menu_rig({"m1": atlas(unread=True)})

    record = changed(rig, MarkChange(read=True))

    assert record["detail"] == "marked read"
    assert "categories" not in record


def snoozed(rig: ActionsRig, until: SnoozeUntil, handle: str = "m1") -> dict[str, Any]:
    result = rig.service.snooze([rig.key(handle)], until, None, rig.deadline())
    record: dict[str, Any] = result.to_record()["results"][0]
    return record


def test_snooze_tells_when_the_mail_returns_and_its_new_key() -> None:
    rig = menu_rig()

    record = snoozed(rig, SnoozeUntil.TOMORROW)

    assert (record["ok"], record["verified"]) == (True, True)
    assert record["returns_at"] == "Tue 08:00"
    assert record["snoozed_ref"] not in (None, record["ref"])
    assert "m1" not in rig.outlook.mails


def test_a_snoozed_mail_that_is_not_seen_in_snoozed_is_not_verified() -> None:
    rig = menu_rig()
    menu_of(rig).snoozed_shows = False

    record = snoozed(rig, SnoozeUntil.LATER_TODAY)

    assert (record["verified"], record["detail"]) == (False, LOOK_IN_SNOOZED)


def test_a_missing_choice_names_the_ones_that_exist() -> None:
    rig = menu_rig()

    record = snoozed(rig, SnoozeUntil.THIS_EVENING)

    assert record["ok"] is False
    assert "Later Today, Tomorrow" in record["detail"]
    assert "m1" in rig.outlook.mails


@pytest.mark.parametrize("folder", ["Drafts", "Sent", "Sent Items", "Deleted Items"])
def test_snooze_refuses_folders_where_it_makes_no_sense(folder: str) -> None:
    rig = menu_rig({"m1": atlas(folder=folder)})

    record = snoozed(rig, SnoozeUntil.TOMORROW)

    assert record["ok"] is False
    assert "cannot be snoozed" in record["detail"]


def test_clear_moves_a_snoozed_mail_back_to_the_inbox() -> None:
    mail = atlas(folder="Snoozed")
    rig = menu_rig({"m1": mail, "m2": offsite()}, folder="Snoozed")

    record = snoozed(rig, SnoozeUntil.CLEAR)
    refused = snoozed(menu_rig(), SnoozeUntil.CLEAR)

    assert (record["ok"], record["location"]) == (True, "Inbox")
    assert (("Message", "Move", "Inbox"), None) in rig.actions.presses
    assert "from the Snoozed folder" in refused["detail"]


def copied(rig: ActionsRig, destination: str = "Archive") -> dict[str, Any]:
    rig.outlook.arrivals.setdefault("Archive", {})
    rig.actions.targets = (MoveTarget("Archive", "jane@example.com", "Archive, jane@example.com"),)
    result = rig.service.copy([rig.key("m1")], destination, "Inbox", rig.deadline())
    record: dict[str, Any] = result.to_record()["results"][0]
    return record


def test_a_copy_leaves_the_mail_and_is_seen_in_the_target() -> None:
    rig = menu_rig()

    record = copied(rig)

    assert (record["ok"], record["verified"]) == (True, True)
    assert record["copy_ref"] == record["ref"]
    assert "m1" in rig.outlook.mails
    assert "confirm_copy" in rig.outlook.calls and "confirm_move" not in rig.outlook.calls


def test_a_copy_that_is_not_seen_is_not_verified() -> None:
    rig = menu_rig()
    menu_of(rig).copy_works = False

    record = copied(rig)

    assert (record["verified"], record["copy_ref"]) == (False, None)
    assert COPY_UNSURE in record["detail"]


@pytest.mark.parametrize("destination", ["focused", "other", "Deleted Items", "Old"])
def test_a_copy_never_goes_to_a_tab_or_to_deleted_items(destination: str) -> None:
    rig = menu_rig()

    with pytest.raises(TargetError, match="a copy can go to"):
        copied(rig, destination)
    assert "open_copy_sheet" not in rig.outlook.calls


def test_a_returned_mail_keeps_its_key_when_the_open_row_shows_another_time(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    mail = atlas()
    mail.time = "Snoozed, 21/10/2026"
    rig = menu_rig({"m1": mail, "m2": offsite()})
    key = rig.key("m1")
    select = rig.outlook.select

    def expanding_select(row: Node) -> None:
        select(row)
        mail.time = "9:15"

    monkeypatch.setattr(rig.outlook, "select", expanding_select)
    result = rig.service.change([key], MarkChange(add=("Blue category",)), None, rig.deadline())

    assert result.items[0].verified, result.items[0].detail


def test_an_unread_mail_is_unread_again_after_a_refusal() -> None:
    rig = menu_rig({"m1": atlas(unread=True)})

    record = changed(rig, MarkChange(add=("No such category",)))

    assert record["ok"] is False
    assert rig.outlook.mails["m1"].unread
    assert rig.outlook.selected == set()


def test_a_failure_after_a_press_never_says_that_nothing_changed(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    rig = menu_rig()
    monkeypatch.setattr(rig.service._labeler, "_press", failing_press)

    record = changed(rig, MarkChange(add=("Blue category",)))

    assert record["ok"] is False
    assert "may have changed" in record["detail"]
    assert "nothing was changed" not in record["detail"]


def failing_press(_path: tuple[str, ...]) -> None:
    raise TargetError("it was not selected, so nothing was changed")


def test_a_failing_read_step_still_reports_the_category_change(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    rig = menu_rig()

    def fail(_row: object) -> bool:
        raise TargetError("the list moved")

    monkeypatch.setattr(rig.service._keeper, "mark_unread", fail)

    record = changed(rig, MarkChange(add=("Blue category",), read=False))

    assert (record["ok"], record["verified"]) == (False, False)
    assert record["categories"]["after"] == ["Blue category"]
    assert "the list moved" in record["detail"]


def test_an_app_failure_in_the_read_step_names_the_change_that_happened(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    rig = menu_rig()

    def fail(_row: object) -> bool:
        raise AccessibilityError("Outlook stopped answering")

    monkeypatch.setattr(rig.service._keeper, "mark_unread", fail)

    with pytest.raises(AccessibilityError) as caught:
        changed(rig, MarkChange(add=("Blue category",), read=False))

    assert "pin and categories changed" in error_text(caught.value)


def test_an_error_after_the_copy_warns_about_the_copy(monkeypatch: pytest.MonkeyPatch) -> None:
    rig = menu_rig()
    copy = rig.service._mover.copy_to_folder

    def copy_then_break(*arguments: Any) -> None:
        copy(*arguments)

        def fail(_key: str) -> None:
            raise TargetError("the list moved")

        monkeypatch.setattr(rig.service._watch, "find", fail)

    monkeypatch.setattr(rig.service._mover, "copy_to_folder", copy_then_break)

    record = copied(rig)

    assert (record["ok"], record["verified"], record["copy_ref"]) == (False, False, None)
    assert COPY_UNSURE in record["detail"]
    assert "the list moved" in record["detail"]


def test_an_app_failure_after_the_copy_warns_about_the_copy(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    rig = menu_rig()
    copy = rig.service._mover.copy_to_folder

    def copy_then_break(*arguments: Any) -> None:
        copy(*arguments)

        def fail(_key: str) -> None:
            raise AccessibilityError("Outlook stopped answering")

        monkeypatch.setattr(rig.service._watch, "find", fail)

    monkeypatch.setattr(rig.service._mover, "copy_to_folder", copy_then_break)

    with pytest.raises(AccessibilityError) as caught:
        copied(rig)

    assert COPY_UNSURE in error_text(caught.value)


@pytest.mark.parametrize("error", [TargetError("the list moved"), AccessibilityError("it hangs")])
def test_a_failing_lookup_after_a_category_change_still_reports_the_change(
    error: OfficeError, monkeypatch: pytest.MonkeyPatch
) -> None:
    rig = menu_rig()
    apply = rig.service._labeler.apply

    def apply_then_break(*arguments: Any) -> Any:
        item = apply(*arguments)

        def fail(_key: str) -> None:
            raise error

        monkeypatch.setattr(rig.service._watch, "find", fail)
        return item

    monkeypatch.setattr(rig.service._labeler, "apply", apply_then_break)
    change = MarkChange(add=("Blue category",), read=False)

    if isinstance(error, AccessibilityError):
        with pytest.raises(AccessibilityError) as caught:
            changed(rig, change)
        assert "pin and categories changed" in error_text(caught.value)
        return
    record = changed(rig, change)
    assert (record["ok"], record["verified"]) == (False, False)
    assert record["categories"]["after"] == ["Blue category"]
    assert "the list moved" in record["detail"]
