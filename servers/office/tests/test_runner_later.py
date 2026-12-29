from __future__ import annotations

import asyncio
import threading
import time

import pytest
import uvicorn
from fakes.clock import FakeClock
from fakes.lock import MemoryUiLock
from starlette.applications import Starlette
from uvicorn.lifespan.off import LifespanOff

from office_mcp.server import PatientServer
from office_mcp.shared.runner import Runner


def finishing_threads() -> list[threading.Thread]:
    return [thread for thread in threading.enumerate() if thread.name == "office-finishing"]


def test_the_answer_comes_before_the_way_back_and_the_lock_stays_held() -> None:
    lock = MemoryUiLock()
    runner = Runner(lock, FakeClock(), 20, 10)
    go_on = threading.Event()
    held: list[bool] = []

    def way_back() -> None:
        go_on.wait(5)
        held.append(lock.held)

    def work(_deadline: object) -> str:
        runner.later(way_back)
        return "answer"

    answer = runner.read(work)
    held_after_answer = lock.held
    threads = finishing_threads()
    go_on.set()
    for thread in threads:
        thread.join(5)

    assert (answer, held_after_answer, held) == ("answer", True, [True])
    assert not lock.held


@pytest.mark.filterwarnings("ignore::pytest.PytestUnhandledThreadExceptionWarning")
def test_a_failed_way_back_still_frees_the_lock() -> None:
    lock = MemoryUiLock()
    runner = Runner(lock, FakeClock(), 20, 10)

    def broken() -> None:
        raise RuntimeError("no way back")

    runner.read(lambda _deadline: runner.later(broken))
    for thread in finishing_threads():
        thread.join(5)

    assert not lock.held
    assert runner.read(lambda _deadline: 1) == 1


def test_a_server_that_stops_waits_for_the_way_back() -> None:
    runner = Runner(MemoryUiLock(), FakeClock(), 20, 10)
    done: list[bool] = []

    def way_back() -> None:
        time.sleep(0.05)
        done.append(True)

    server = PatientServer(uvicorn.Config(Starlette()), lambda: runner.await_finished(5))
    server.servers = []
    server.lifespan = LifespanOff(server.config)
    runner.read(lambda _deadline: runner.later(way_back))
    asyncio.run(server.shutdown())

    assert done == [True]
