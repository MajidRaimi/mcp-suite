from __future__ import annotations

import pytest
from fakes.p12_settings import FakeSettings, settings_desk

from office_mcp.features.outlook.settings.errors import RuleRefusedError
from office_mcp.features.outlook.settings.rule_plan import Position, RulePlan, rule_plan
from office_mcp.features.outlook.settings.rule_writer import RuleWriter
from office_mcp.shared.errors import ActionNotVerifiedError, TargetNotFoundError
from office_mcp.shared.results import ChangeStatus


def plan() -> RulePlan:
    return rule_plan(
        "Office check",
        {"subject_includes": "status page", "has_attachment": True},
        {"move_to": "Archive", "mark_read": True},
    )


def simple_plan(name: str = "Office check") -> RulePlan:
    return rule_plan(name, {"subject_includes": "status page"}, {"move_to": "Archive"})


def writer(fake: FakeSettings) -> RuleWriter:
    return RuleWriter(settings_desk(fake))


def test_a_dry_run_fills_in_the_rule_and_discards_it() -> None:
    fake = FakeSettings()

    result = writer(fake).create(plan(), dry_run=True)

    assert result.status is ChangeStatus.DRY_RUN
    assert (fake.saves, len(fake.rules), fake.closed) == (0, 3, 1)


def test_a_rule_is_saved_once_and_read_back() -> None:
    fake = FakeSettings()

    result = writer(fake).create(simple_plan(), dry_run=False)

    assert result.status is ChangeStatus.CHANGED
    assert (fake.saves, fake.rules[0].name) == (1, "Office check")
    assert "Archive" in fake.rules[0].sentence
    assert result.after is not None
    assert (result.after["position"], result.after["enabled"]) == (1, True)
    assert result.after["sentence"] == fake.rules[0].sentence


def test_a_lost_save_is_unconfirmed_and_not_repeated() -> None:
    fake = FakeSettings(loses_save=True)

    result = writer(fake).create(simple_plan(), dry_run=False)

    assert result.status is ChangeStatus.UNCONFIRMED
    assert fake.saves == 1


def test_a_second_rule_with_the_same_name_is_refused() -> None:
    fake = FakeSettings()

    with pytest.raises(RuleRefusedError, match="already exists"):
        writer(fake).create(simple_plan("reports"), dry_run=False)
    assert fake.saves == 0


def test_a_missing_folder_leaves_nothing_behind() -> None:
    fake = FakeSettings(folders=("Inbox",))

    with pytest.raises(ActionNotVerifiedError, match="nothing was saved"):
        writer(fake).create(simple_plan(), dry_run=False)
    assert (fake.saves, fake.editor) == (0, None)


def test_two_folders_with_the_same_name_are_not_guessed() -> None:
    fake = FakeSettings(folders=("Archive", "Archive"))

    with pytest.raises(ActionNotVerifiedError, match="one folder"):
        writer(fake).create(simple_plan(), dry_run=True)


@pytest.mark.parametrize("dry_run", [True, False])
def test_a_forwarding_rule_is_never_switched_on(dry_run: bool) -> None:
    fake = FakeSettings()

    with pytest.raises(RuleRefusedError, match="forwards"):
        writer(fake).switch("Copies", True, dry_run)
    assert fake.rules[1].enabled is False


def test_a_forwarding_rule_can_be_switched_off() -> None:
    fake = FakeSettings()
    fake.rules[1].enabled = True

    result = writer(fake).switch("Copies", False, dry_run=False)

    assert result.status is ChangeStatus.CHANGED
    assert fake.rules[1].enabled is False


def test_switching_to_the_present_state_presses_no_switch() -> None:
    fake = FakeSettings(stuck=True)

    assert writer(fake).switch("Reports", True, False).status is ChangeStatus.UNCHANGED


def test_a_switch_that_does_not_take_is_unconfirmed() -> None:
    fake = FakeSettings(stuck=True)

    assert writer(fake).switch("Reports", False, False).status is ChangeStatus.UNCONFIRMED


def test_an_unknown_rule_is_named() -> None:
    with pytest.raises(TargetNotFoundError, match="no rule"):
        writer(FakeSettings()).switch("Nothing", False, False)


@pytest.mark.parametrize(
    ("position", "order"),
    [
        (Position.TOP, ["Quiet", "Reports", "Copies"]),
        (Position.UP, ["Reports", "Quiet", "Copies"]),
    ],
)
def test_a_rule_is_moved(position: Position, order: list[str]) -> None:
    fake = FakeSettings()

    result = writer(fake).move("Quiet", position, dry_run=False)

    assert result.status is ChangeStatus.CHANGED
    assert [rule.name for rule in fake.rules] == order


def test_a_rule_that_is_already_there_is_unchanged() -> None:
    assert (
        writer(FakeSettings()).move("Quiet", Position.BOTTOM, False).status
        is ChangeStatus.UNCHANGED
    )


def test_a_forwarding_rule_is_not_moved() -> None:
    with pytest.raises(RuleRefusedError, match="forwards"):
        writer(FakeSettings()).move("Copies", Position.TOP, False)


def test_a_saved_rule_that_does_more_is_unconfirmed() -> None:
    fake = FakeSettings(saves_extra="forward the message to 'bob@example.com', ")

    assert writer(fake).create(simple_plan(), False).status is ChangeStatus.UNCONFIRMED


@pytest.mark.parametrize(
    ("conditions", "actions", "reason"),
    [
        ({}, {"mark_read": True}, "without a condition"),
        ({"subject_includes": "status"}, {}, "needs an action"),
        ({"subject_includes": "status"}, {"forward_to": "bob@example.com"}, "never forward"),
        ({"subject_includes": "status"}, {"delete": True}, "never forward"),
        ({"subject_includes": "status"}, {"move_to": "Deleted Items"}, "refused"),
        ({"subject_includes": "status"}, {"move_to": "Junk Email"}, "refused"),
        ({"subject_includes": "status"}, {"mark_read": False}, "must be true"),
        ({"subject_includes": "a"}, {"mark_read": True}, "at least 3"),
        ({"subject_includes": "it's it"}, {"mark_read": True}, "apostrophe"),
        ({"has_attachment": False}, {"mark_read": True}, "must be true"),
        ({"everything": True}, {"mark_read": True}, "not a condition"),
    ],
)
def test_unsafe_plans_are_refused(
    conditions: dict[str, str | bool], actions: dict[str, str | bool], reason: str
) -> None:
    with pytest.raises(RuleRefusedError, match=reason):
        rule_plan("Office check", conditions, actions)


def test_an_editor_that_stays_open_after_save_does_not_claim_nothing_was_saved() -> None:
    fake = FakeSettings(stays_after_save=True)

    result = writer(fake).create(simple_plan(), dry_run=False)

    assert result.status is ChangeStatus.UNCONFIRMED
    assert "nothing was saved" not in " ".join(result.notes)
    assert fake.saves == 1
