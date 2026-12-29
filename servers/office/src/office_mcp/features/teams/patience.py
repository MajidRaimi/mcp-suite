from __future__ import annotations

from collections.abc import Callable
from contextlib import suppress
from dataclasses import dataclass, replace

from office_mcp.features.teams.gateway import TeamsGateway
from office_mcp.shared.errors import OfficeError, error_text
from office_mcp.shared.node import Node
from office_mcp.shared.waiting import Waiter

FIRST_LOOK = 6.0
SECOND_LOOK = 12.0
LOOK_POLL = 0.1


def look_only(_root: Node) -> None:
    return None


@dataclass(frozen=True)
class Patience:
    gateway: TeamsGateway
    waiter: Waiter
    first: float = FIRST_LOOK
    second: float = SECOND_LOOK

    def reach[T](
        self,
        act: Callable[[Node], None],
        look: Callable[[Node], T | None],
        failure: Callable[[], OfficeError],
        root: Node | None = None,
    ) -> T:
        problems: list[str] = []
        if self._acted(act, root, problems):
            found = self._watch(look, self.first)
            if found is not None:
                return found
        self._clear_the_way()
        self._acted(act, None, problems)
        found = self._watch(look, self.second)
        if found is None:
            raise explained(failure(), problems)
        return found

    def find[T](self, look: Callable[[Node], T | None], failure: Callable[[], OfficeError]) -> T:
        found = look(self.gateway.snapshot())
        return found if found is not None else self.reach(look_only, look, failure)

    def _acted(self, act: Callable[[Node], None], root: Node | None, problems: list[str]) -> bool:
        try:
            act(self.gateway.snapshot() if root is None else root)
        except OfficeError as error:
            problems.append(error_text(error))
            return False
        return True

    def _watch[T](self, look: Callable[[Node], T | None], seconds: float) -> T | None:
        keen = replace(self.waiter, poll=LOOK_POLL)
        return keen.until(lambda: look(self.gateway.snapshot()), seconds)

    def _clear_the_way(self) -> None:
        with suppress(OfficeError):
            self.gateway.close_popups()


def explained(error: OfficeError, problems: list[str]) -> OfficeError:
    for problem in dict.fromkeys(problems):
        error.add_note(problem)
    return error
