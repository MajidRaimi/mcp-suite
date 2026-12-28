from __future__ import annotations

from datetime import UTC, date

import pytest
from fakes.clock import FakeClock
from fakes.p8_event_form import ComposeRig, compose_rig

from office_mcp.features.calendar.compose.models import Repeat, RepeatRule
from office_mcp.features.calendar.compose.repeat import next_date, series_label
from office_mcp.features.calendar.compose.requests import event_plan
from office_mcp.shared.errors import ActionNotVerifiedError, TargetError
from office_mcp.shared.runner import Deadline

TUESDAY = "2026-11-17"


def create(
    rig: ComposeRig,
    repeat: str | None = "weekly",
    until: str | None = "2027-01-12",
    day: str = TUESDAY,
    dry_run: bool = True,
) -> dict[str, object]:
    plan = event_plan(
        UTC,
        "Atlas kickoff",
        f"{day}T14:00",
        f"{day}T14:45",
        teams_meeting=False,
        repeat=repeat,
        repeat_until=until,
        dry_run=dry_run,
    )
    return rig.compose.writer.create(plan, Deadline.after(FakeClock(), 90.0)).to_record()


@pytest.mark.parametrize(
    ("repeat", "until"),
    [
        ("daily", "2026-11-20"),
        ("weekdays", "2026-12-31"),
        ("weekly", "2027-01-12"),
        ("monthly", "2027-11-17"),
    ],
)
def test_a_dry_run_fills_in_each_repetition_and_discards(repeat: str, until: str) -> None:
    rig = compose_rig()

    record = create(rig, repeat, until)

    assert (record["status"], record["repeat"], record["repeat_until"]) == (
        "dry_run",
        repeat,
        until,
    )
    assert (rig.desk.committed, rig.desk.discards) == ([], 1)


def test_a_repeating_event_is_checked_on_its_second_date() -> None:
    record = create(compose_rig(), dry_run=False)

    assert record["status"] == "created"
    assert "it repeats" in str(record["detail"])


def test_a_missing_second_date_is_unconfirmed() -> None:
    rig = compose_rig()
    rig.desk.drops_repeat = True

    record = create(rig, dry_run=False)

    assert record["status"] == "unconfirmed"
    assert "check that it repeats" in str(record["detail"])
    assert record["event"]
    assert len(rig.desk.sent_forms) == 1


def test_an_end_date_that_does_not_take_sends_nothing() -> None:
    rig = compose_rig()
    rig.desk.keeps_until = True

    with pytest.raises(ActionNotVerifiedError, match="nothing was sent"):
        create(rig, dry_run=False)
    assert rig.desk.committed == []


def test_an_event_without_repeat_has_no_repeat_fields() -> None:
    assert "repeat" not in create(compose_rig(), None, None)


@pytest.mark.parametrize(
    ("repeat", "until", "day", "reason"),
    [
        ("weekly", None, TUESDAY, "together"),
        (None, "2027-01-12", TUESDAY, "together"),
        ("hourly", "2027-01-12", TUESDAY, "one of"),
        ("weekly", "soon", TUESDAY, "ISO date"),
        ("weekly", "2026-11-20", TUESDAY, "second date"),
        ("daily", "2026-11-17", TUESDAY, "second date"),
        ("weekly", "2027-12-01", TUESDAY, "one year"),
        ("weekdays", "2027-01-12", "2026-11-21", "Monday to Friday"),
        ("monthly", "2027-06-30", "2026-11-30", "day 1 to 28"),
    ],
)
def test_plans_that_cannot_repeat_are_refused(
    repeat: str | None, until: str | None, day: str, reason: str
) -> None:
    rig = compose_rig()

    with pytest.raises(TargetError, match=reason):
        create(rig, repeat, until, day)
    assert rig.desk.form is None


@pytest.mark.parametrize(
    ("repeat", "first", "second"),
    [
        (Repeat.DAILY, date(2026, 12, 31), date(2027, 1, 1)),
        (Repeat.WEEKDAYS, date(2026, 11, 20), date(2026, 11, 23)),
        (Repeat.WEEKLY, date(2026, 12, 28), date(2027, 1, 4)),
        (Repeat.MONTHLY, date(2026, 12, 28), date(2027, 1, 28)),
    ],
)
def test_the_second_date(repeat: Repeat, first: date, second: date) -> None:
    assert next_date(RepeatRule(repeat, date(2027, 6, 1)), first) == second


def test_the_label_of_the_form_is_taken_apart() -> None:
    shown = series_label(
        "Occurs every Monday from 12:00 to 12:30 effective Mon 12/28/2026 until Mon 06/21/2027"
    )

    assert shown is not None
    assert (shown.pattern, shown.start, shown.end) == ("every Monday", "12:00", "12:30")
    assert (shown.first, shown.last) == ("Mon 12/28/2026", "Mon 06/21/2027")
    assert series_label("Mon 12/28/2026 12:00 - 12:30") is None
