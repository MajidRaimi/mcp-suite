from __future__ import annotations

import logging
import threading
import time
from collections.abc import Callable
from dataclasses import dataclass
from datetime import UTC, datetime
from typing import Any

from office_mcp.shared.changes import Settling
from office_mcp.shared.errors import LocalStoreError, OfficeError
from office_mcp.shared.hxstore.index import StoreIndex

QUIET_SECONDS = 900.0
REFRESH_SECONDS = 10.0
HEALTH_SECONDS = 5.0
PATIENCE_SECONDS = 4.0
SETTLING = "something was just changed through this server"
NOT_READY = "Outlook's local store is still being read for the first time"
UNEXPECTED = "Outlook's local store holds something this version does not understand"
QUIET = "Outlook has not written to its local store for a while"

logger = logging.getLogger(__name__)

Warnings = tuple[str, ...]


@dataclass(frozen=True)
class StoreHealth:
    confirmed: bool
    warnings: Warnings = ()


class LocalStore:
    def __init__(
        self,
        index: StoreIndex,
        health: Callable[[], StoreHealth],
        clock: Callable[[], float] = time.monotonic,
        now: Callable[[], datetime] = lambda: datetime.now(UTC),
        sleep: Callable[[float], None] = time.sleep,
    ) -> None:
        self._sleep = sleep
        self._index = index
        self._health = health
        self._clock = clock
        self._now = now
        self._checked: tuple[float, StoreHealth] | None = None
        self._stopping = threading.Event()
        self._prepared: list[Callable[[int], None]] = []
        self._followers: list[Callable[[], None]] = []
        self.problem = ""

    @property
    def revision(self) -> int:
        return self._index.revision

    def prepare(self, task: Callable[[int], None]) -> None:
        self._prepared.append(task)

    def follow(self, task: Callable[[], None]) -> None:
        self._followers.append(task)

    def answer[T](
        self, work: Callable[[int], T | None], settling: Settling
    ) -> tuple[T, Warnings] | None:
        try:
            self._let_settle(settling)
            if not self._index.ready:
                raise LocalStoreError(self._index.refusal or NOT_READY)
            health = self._current_health()
            with self._index.current() as revision:
                self._require_recent(health, settling)
                found = work(revision)
        except OfficeError as error:
            self.problem = str(error)
            return None
        except Exception:
            self._failed()
            return None
        self.problem = ""
        return None if found is None else (found, health.warnings)

    def _let_settle(self, settling: Settling) -> None:
        remaining = settling.remaining
        if remaining > PATIENCE_SECONDS:
            raise LocalStoreError(SETTLING)
        if remaining:
            self._sleep(remaining)

    def start(self) -> None:
        threading.Thread(target=self._keep_warm, name="outlook-store", daemon=True).start()

    def stop(self) -> None:
        self._stopping.set()

    def to_record(self) -> dict[str, Any]:
        return {"local_store_ready": self._index.ready, "local_store_problem": self.problem or None}

    def refresh(self) -> None:
        try:
            with self._index.current() as revision:
                for prepare in self._prepared:
                    prepare(revision)
            for follow in self._followers:
                follow()
        except OfficeError as error:
            self.problem = str(error)
        except Exception:
            self._failed()

    def _failed(self) -> None:
        logger.exception(UNEXPECTED)
        self.problem = UNEXPECTED

    def _keep_warm(self) -> None:
        while not self._stopping.is_set():
            self.refresh()
            self._stopping.wait(REFRESH_SECONDS)

    def _current_health(self) -> StoreHealth:
        kept = self._checked
        if kept is not None and self._clock() - kept[0] < HEALTH_SECONDS:
            return kept[1]
        health = self._health()
        self._checked = (self._clock(), health)
        return health

    def _require_recent(self, health: StoreHealth, settling: Settling) -> None:
        written = self._index.written_at
        if written is None:
            raise LocalStoreError(QUIET)
        if settling.is_missing_from(written):
            raise LocalStoreError(SETTLING)
        if not health.confirmed and (self._now() - written).total_seconds() > QUIET_SECONDS:
            raise LocalStoreError(QUIET)
