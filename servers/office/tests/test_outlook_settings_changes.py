from __future__ import annotations

from datetime import UTC, datetime, timedelta

import pytest
from fakes.guard import RecordingGuard
from fakes.p12_settings import FakeSettings, settings_desk

from office_mcp.features.outlook.settings.errors import SettingRefusedError
from office_mcp.features.outlook.settings.preferences import (
    PreferenceChanger,
    Setting,
    minutes_of,
    setting_choice,
)
from office_mcp.features.outlook.settings.replies import AutoReplies, ReplyPlan, reply_plan
from office_mcp.features.outlook.settings.senders import SenderList, SenderLists
from office_mcp.features.outlook.settings.service import SettingsReader
from office_mcp.shared.errors import ActionNotVerifiedError, SendRefusedError, TargetError
from office_mcp.shared.recipients import Allowlist, RecipientGuard
from office_mcp.shared.results import ChangeStatus

NOW = datetime(2026, 10, 20, 9, 30, tzinfo=UTC)
OWN = "alex@example.com"
SELF_ONLY = Allowlist(frozenset(), frozenset(), frozenset(), True, True)


def senders(fake: FakeSettings, own: str | None = OWN) -> SenderLists:
    desk = settings_desk(fake)
    return SenderLists(desk, SettingsReader(desk), lambda: own)


def replies(
    fake: FakeSettings, allowlist: Allowlist | None = None, guard: RecordingGuard | None = None
) -> AutoReplies:
    return AutoReplies(
        PreferenceChanger(settings_desk(fake)),
        RecipientGuard(allowlist, "48:notes"),
        guard or RecordingGuard(),
        lambda: NOW,
        UTC,
    )


def plan(end: str = "2026-10-25T18:00") -> ReplyPlan:
    return reply_plan(NOW, UTC, "I am away.", end)


def test_a_sender_is_added_and_read_back() -> None:
    fake = FakeSettings()

    result = senders(fake).set("New@example.net", SenderList.BLOCKED, remove=False)

    assert (result.status, result.before, result.after) == (
        ChangeStatus.CHANGED,
        {"listed": False},
        {"listed": True},
    )
    assert fake.lists["Blocked Senders"] == ["spam@example.net", "new@example.net"]


def test_a_sender_is_removed() -> None:
    fake = FakeSettings()

    result = senders(fake).set("alice@example.com", SenderList.SAFE, remove=True)

    assert result.status is ChangeStatus.CHANGED
    assert fake.lists["Safe Senders"] == []


def test_a_listed_sender_is_unchanged() -> None:
    result = senders(FakeSettings()).set("spam@example.net", SenderList.BLOCKED, remove=False)

    assert result.status is ChangeStatus.UNCHANGED


def test_two_new_boxes_are_not_guessed() -> None:
    fake = FakeSettings(boxes_per_add=2)

    with pytest.raises(ActionNotVerifiedError, match="exactly one"):
        senders(fake).set("new@example.net", SenderList.BLOCKED, remove=False)
    assert fake.typed_sender == ""


def test_a_sender_that_does_not_stay_is_unconfirmed() -> None:
    result = senders(FakeSettings(loses_sender=True)).set(
        "new@example.net", SenderList.BLOCKED, False
    )

    assert result.status is ChangeStatus.UNCONFIRMED


@pytest.mark.parametrize(
    ("address", "which", "own"),
    [
        ("example.net", SenderList.BLOCKED, OWN),
        ("@example.net", SenderList.SAFE, OWN),
        (OWN, SenderList.SAFE, OWN),
        ("bob@example.com", SenderList.BLOCKED, OWN),
        ("bob@example.net", SenderList.BLOCKED, None),
    ],
)
def test_unsafe_addresses_open_nothing(address: str, which: SenderList, own: str | None) -> None:
    fake = FakeSettings()

    with pytest.raises(SettingRefusedError):
        senders(fake, own).set(address, which, remove=False)
    assert fake.opened == []


def test_a_switch_setting_is_changed_and_read_on_a_fresh_page() -> None:
    fake = FakeSettings()

    result = PreferenceChanger(settings_desk(fake)).set(Setting.SOUND, True)

    assert (result.status, result.before, fake.sound) == (
        ChangeStatus.CHANGED,
        {"value": False},
        True,
    )
    assert (len(fake.opened), fake.closed) == (2, 2)


def test_the_same_value_changes_nothing() -> None:
    fake = FakeSettings()
    changer = PreferenceChanger(settings_desk(fake))

    assert changer.set(Setting.REMINDER, 15).status is ChangeStatus.UNCHANGED
    assert changer.set(Setting.ALERTS, True).status is ChangeStatus.UNCHANGED
    assert fake.presses == 0


def test_the_reminder_takes_only_what_outlook_offers() -> None:
    fake = FakeSettings()
    changer = PreferenceChanger(settings_desk(fake))

    with pytest.raises(SettingRefusedError, match="0, 5, 15, 60, 1440"):
        changer.set(Setting.REMINDER, 7)
    assert changer.set(Setting.REMINDER, 60).status is ChangeStatus.CHANGED
    assert fake.reminder == "1 Hour"


def test_only_three_settings_with_the_right_kind_of_value() -> None:
    for name, value in (
        ("undo_send_seconds", 5),
        ("desktop_alerts", 1),
        ("default_reminder_minutes", True),
    ):
        with pytest.raises(SettingRefusedError):
            setting_choice(name, value)
    assert setting_choice("new_mail_sound", False) == (Setting.SOUND, False)


def test_minutes() -> None:
    assert [minutes_of(text) for text in ("15 Minutes", "1 hour", "2 days", "soon")] == [
        15,
        60,
        2880,
        None,
    ]


def test_replies_are_turned_off_or_left_off() -> None:
    fake = FakeSettings(replies=True)

    assert replies(fake).turn_off(dry_run=False).status is ChangeStatus.CHANGED
    assert fake.replies is False
    assert replies(fake).turn_off(dry_run=False).status is ChangeStatus.UNCHANGED


def test_replies_that_stay_on_say_so() -> None:
    result = replies(FakeSettings(stuck=True)).turn_off(dry_run=False)

    assert result.status is ChangeStatus.UNCONFIRMED
    assert "may be ON" in str(result.notes)


@pytest.mark.parametrize("allowlist", [None, SELF_ONLY])
def test_replies_are_never_turned_on(allowlist: Allowlist | None) -> None:
    fake = FakeSettings(replies=False)

    with pytest.raises(SendRefusedError):
        replies(fake, allowlist).turn_on(plan(), dry_run=False)
    assert (fake.opened, fake.replies) == ([], False)


def test_a_dry_run_checks_both_texts_and_opens_nothing() -> None:
    fake, guard = FakeSettings(), RecordingGuard()
    wanted = reply_plan(NOW, UTC, "Away.", "2026-10-25", None, "contacts", "Out of office.")

    result = replies(fake, guard=guard).turn_on(wanted, dry_run=True)

    assert result.status is ChangeStatus.DRY_RUN
    assert [draft.body for draft in guard.reviewed] == ["Away.", "Out of office."]
    assert fake.opened == []


@pytest.mark.parametrize(
    ("internal", "end", "start", "audience", "external"),
    [
        (None, "2026-10-25", None, "none", None),
        ("Away.", None, None, "none", None),
        ("Away.", "2026-10-19", None, "none", None),
        ("Away.", "soon", None, "none", None),
        ("Away.", "2026-10-25", "2026-10-26", "none", None),
        ("Away.", (NOW + timedelta(days=91)).isoformat(), None, "none", None),
        ("Away.", "2026-10-25", None, "everyone", None),
        ("Away.", "2026-10-25", None, "none", "Out."),
    ],
)
def test_incomplete_reply_plans_are_refused(
    internal: str | None, end: str | None, start: str | None, audience: str, external: str | None
) -> None:
    with pytest.raises(TargetError):
        reply_plan(NOW, UTC, internal, end, start, audience, external)
