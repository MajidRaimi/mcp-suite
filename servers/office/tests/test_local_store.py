from __future__ import annotations

from collections.abc import Callable
from datetime import UTC, date, datetime, timedelta
from pathlib import Path

import pytest
from fakes.clock import FakeClock
from fakes.lock import MemoryUiLock
from fakes.store import Obj, StoreBuilder

from office_mcp.features.calendar.models import DateRange, EventQuery
from office_mcp.features.calendar.recent import RecentWeeks
from office_mcp.shared.changes import ChangeStamp, Settling
from office_mcp.shared.errors import OutlookUnavailableError
from office_mcp.shared.hxstore.blocks import StoreFile, lz4_inflater
from office_mcp.shared.hxstore.index import StoreIndex
from office_mcp.shared.hxstore.tables import Table, object_key
from office_mcp.shared.local_store import LocalStore, StoreHealth
from office_mcp.shared.runner import Runner


class Moments:
    def __init__(self, now: float = 1_000_000.0) -> None:
        self.now = now

    def __call__(self) -> float:
        return self.now


def local_store(
    folder: Path,
    health: Callable[[], StoreHealth] = lambda: StoreHealth(True),
    now: Callable[[], datetime] = lambda: datetime.now(UTC),
    sleep: Callable[[float], None] = lambda _: None,
) -> LocalStore:
    builder = StoreBuilder(folder / "HxStore.hxd")
    builder.add(Obj(0x4F, 0x200, 7))
    table = Table(0x4F, 0x200, lambda item: item.key, object_key)
    index = StoreIndex(StoreFile(builder.save(), lz4_inflater()), [table])
    return LocalStore(index, health, now=now, sleep=sleep)


def calm(folder: Path) -> Settling:
    return Settling(ChangeStamp(folder / "changed"), 8.0)


def test_answer_waits_until_the_store_was_read_once(tmp_path: Path) -> None:
    store = local_store(tmp_path)

    early = store.answer(lambda _: "answer", calm(tmp_path))
    problem = store.problem
    store.refresh()

    assert early is None
    assert "first time" in problem
    assert store.answer(lambda _: "answer", calm(tmp_path)) == ("answer", ())
    assert store.to_record() == {"local_store_ready": True, "local_store_problem": None}


def test_answer_carries_the_health_warnings(tmp_path: Path) -> None:
    store = local_store(tmp_path, lambda: StoreHealth(True, ("Sign-in needed",)))
    store.refresh()

    assert store.answer(lambda _: 1, calm(tmp_path)) == (1, ("Sign-in needed",))


def test_a_short_settling_time_is_waited_for(tmp_path: Path) -> None:
    clock = Moments()
    waits: list[float] = []
    settling = Settling(ChangeStamp(tmp_path / "changed", clock), 4.0)
    store = local_store(tmp_path, sleep=waits.append)
    store.refresh()

    settling.stamp.mark()
    clock.now += 1
    during = store.answer(lambda _: 1, settling)
    clock.now += 5
    after = store.answer(lambda _: 1, settling)

    assert during == after == (1, ())
    assert waits == [pytest.approx(3)]


def test_no_answer_while_a_long_settling_time_runs(tmp_path: Path) -> None:
    clock = Moments()
    settling = Settling(ChangeStamp(tmp_path / "changed", clock), 300.0)
    store = local_store(tmp_path)
    store.refresh()

    settling.stamp.mark()
    during = store.answer(lambda _: 1, settling)
    clock.now += 297

    assert during is None
    assert store.answer(lambda _: 1, settling) == (1, ())


def test_no_answer_when_outlook_is_not_working(tmp_path: Path) -> None:
    def health() -> StoreHealth:
        raise OutlookUnavailableError("Outlook is offline")

    store = local_store(tmp_path, health)
    store.refresh()

    assert store.answer(lambda _: 1, calm(tmp_path)) is None
    assert store.problem == "Outlook is offline"


@pytest.mark.parametrize(("confirmed", "expected"), [(True, (1, ())), (False, None)])
def test_old_file_needs_a_confirmed_outlook(
    tmp_path: Path, confirmed: bool, expected: object
) -> None:
    later = datetime.now(UTC) + timedelta(hours=2)
    store = local_store(tmp_path, lambda: StoreHealth(confirmed), lambda: later)
    store.refresh()

    assert store.answer(lambda _: 1, calm(tmp_path)) == expected


def test_tasks_run_after_each_refresh(tmp_path: Path) -> None:
    store = local_store(tmp_path)
    seen: list[object] = []
    store.prepare(lambda revision: seen.append(revision))
    store.follow(lambda: seen.append("followed"))

    store.refresh()

    assert seen == [1, "followed"]


def test_change_stamp_is_shared_through_its_file(tmp_path: Path) -> None:
    clock = Moments()
    path = tmp_path / "state" / "changed"
    writer, reader = ChangeStamp(path, clock), ChangeStamp(path, clock)

    before = reader.age()
    writer.mark()
    clock.now += 3

    assert before is None
    assert reader.age() == pytest.approx(3)


def test_writes_are_noted_before_and_after_and_reads_are_not() -> None:
    noted: list[str] = []
    runner = Runner(MemoryUiLock(), FakeClock(), 20, 10, on_write=lambda: noted.append("changed"))

    runner.read(lambda _: noted.append("read"))
    runner.write(lambda _: noted.append("write"))

    assert noted == ["read", "changed", "write", "changed"]


def test_clearing_the_remembered_weeks_is_announced() -> None:
    told: list[bool] = []

    RecentWeeks(FakeClock(), on_clear=lambda: told.append(True)).clear()

    assert told == [True]


def test_an_unexpected_failure_falls_back_and_is_logged(
    tmp_path: Path, caplog: pytest.LogCaptureFixture
) -> None:
    def broken(_revision: int) -> None:
        raise IndexError("odd content")

    store = local_store(tmp_path)
    store.prepare(broken)
    store.refresh()

    assert "does not understand" in store.problem
    assert store.answer(broken, calm(tmp_path)) is None
    assert "odd content" in caplog.text


def test_a_store_older_than_the_last_change_does_not_answer(tmp_path: Path) -> None:
    clock = Moments(datetime.now(UTC).timestamp() + 5)
    settling = Settling(ChangeStamp(tmp_path / "changed", clock), 4.0, seen_within=60.0)
    store = local_store(tmp_path)
    store.refresh()

    settling.stamp.mark()
    clock.now += 10
    unseen = store.answer(lambda _: 1, settling)
    clock.now += 60

    assert unseen is None
    assert store.answer(lambda _: 1, settling) == (1, ())


def test_an_unknown_layout_is_named_as_the_problem(tmp_path: Path) -> None:
    builder = StoreBuilder(tmp_path / "HxStore.hxd")
    builder.add(Obj(0x4F, 0x208, 7))
    table = Table(0x4F, 0x200, lambda item: item.key, object_key)
    index = StoreIndex(StoreFile(builder.save(), lz4_inflater()), [table])
    store = LocalStore(index, lambda: StoreHealth(True))
    store.refresh()

    assert store.answer(lambda _: 1, calm(tmp_path)) is None
    assert "layout" in store.problem


def test_weeks_read_before_a_change_elsewhere_are_forgotten() -> None:
    clock = FakeClock()
    changed: list[float | None] = [None]
    weeks = RecentWeeks(clock, changed_ago=lambda: changed[0])
    query = EventQuery(date(2026, 11, 16), 1, False, 10)
    weeks.keep(DateRange(date(2026, 11, 15), date(2026, 11, 21)), [])
    clock.sleep(10)
    before = weeks.answer(query)

    changed[0] = 3.0

    assert before is not None
    assert weeks.answer(query) is None
