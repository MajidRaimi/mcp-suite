from __future__ import annotations

import os
import time
from collections.abc import Callable
from dataclasses import dataclass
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

    def age(self) -> float | None:
        try:
            return max(self._now() - self._path.stat().st_mtime, 0.0)
        except FileNotFoundError:
            return None


@dataclass(frozen=True)
class Settling:
    stamp: ChangeStamp
    seconds: float

    @property
    def active(self) -> bool:
        age = self.stamp.age()
        return age is not None and age < self.seconds
