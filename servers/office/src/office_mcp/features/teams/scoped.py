from __future__ import annotations

from collections import deque
from collections.abc import Callable
from contextlib import AbstractContextManager, ExitStack
from dataclasses import dataclass, field
from functools import partial

from office_mcp.shared.errors import CleanupError, error_text
from office_mcp.shared.scope import ScopeOptions


@dataclass(frozen=True)
class Finished[S, T]:
    scope: S
    value: T
    warnings: tuple[str, ...] = ()


Afterwards = Callable[[Callable[[], None]], None]
LATE_NOTE = "after the last Teams answer: {}"


def at_once(finish: Callable[[], None]) -> None:
    finish()


@dataclass(frozen=True)
class LeavingNotes:
    _notes: deque[str] = field(default_factory=deque)

    def add(self, note: str) -> None:
        self._notes.append(note)

    def take(self) -> tuple[str, ...]:
        return tuple(self._notes.popleft() for _ in range(len(self._notes)))

    def take_late(self) -> tuple[str, ...]:
        return tuple(LATE_NOTE.format(note) for note in self.take())


def answer_in_scope[S, T](
    scopes: Callable[[ScopeOptions], AbstractContextManager[S]],
    options: ScopeOptions,
    work: Callable[[S], T],
    notes: LeavingNotes,
    afterwards: Afterwards = at_once,
) -> Finished[S, T]:
    with ExitStack() as entered:
        scope = entered.enter_context(scopes(options))
        value = work(scope)
        leaving = entered.pop_all()
    late = notes.take_late()
    afterwards(partial(leave, leaving, notes))
    return Finished(scope, value, (*late, *notes.take()))


def leave(entered: ExitStack[bool | None], notes: LeavingNotes) -> None:
    try:
        entered.close()
    except CleanupError as error:
        notes.add(error_text(error))


def finish_in_scope[S, T](
    scopes: Callable[[ScopeOptions], AbstractContextManager[S]],
    options: ScopeOptions,
    work: Callable[[S], T],
) -> Finished[S, T]:
    done: list[Finished[S, T]] = []
    try:
        with scopes(options) as scope:
            done.append(Finished(scope, work(scope)))
    except CleanupError as error:
        if not done:
            raise
        return Finished(done[0].scope, done[0].value, (error_text(error),))
    return done[0]
