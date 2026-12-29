from __future__ import annotations

import os
import time
from collections.abc import Callable
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

FOLDER_MODE = 0o700


class ChangeStamp:
    def __init__(self, path: Path, now: Callable[[], float] = time.time) -> None:
        self._path = path
        self._now = now

    def mark(self) -> None:
        moment = self._now()
        self._path.parent.mkdir(mode=FOLDER_MODE, parents=True, exist_ok=True)
        self._path.touch(mode=0o600)
        os.utime(self._path, (moment, moment))

    def moment(self) -> float | None:
        try:
            return self._path.stat().st_mtime
        except FileNotFoundError:
            return None

    def age(self) -> float | None:
        moment = self.moment()
        return None if moment is None else max(self._now() - moment, 0.0)


@dataclass(frozen=True)
class Settling:
    stamp: ChangeStamp
    seconds: float
    seen_within: float = 0.0

    @property
    def remaining(self) -> float:
        age = self.stamp.age()
        return 0.0 if age is None else max(self.seconds - age, 0.0)

    def is_missing_from(self, written: datetime) -> bool:
        moment, age = self.stamp.moment(), self.stamp.age()
        if moment is None or age is None or age > self.seen_within:
            return False
        return written.timestamp() <= moment
