from __future__ import annotations

from collections.abc import Callable
from contextlib import AbstractContextManager
from dataclasses import dataclass

from office_mcp.shared.errors import CleanupError, error_text
from office_mcp.shared.scope import ScopeOptions


@dataclass(frozen=True)
class Finished[S, T]:
    scope: S
    value: T
    warnings: tuple[str, ...] = ()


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
