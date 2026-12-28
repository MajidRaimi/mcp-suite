from __future__ import annotations

from collections.abc import Callable, Mapping
from dataclasses import dataclass

from office_mcp.features.outlook.settings.pages import Page
from office_mcp.features.outlook.settings.service import SettingsDesk
from office_mcp.shared.errors import CleanupError, OfficeError, error_text
from office_mcp.shared.focus import FocusOutcome
from office_mcp.shared.results import ChangeResult, ChangeStatus

Facts = Mapping[str, object]


@dataclass(frozen=True)
class Change:
    action: str
    target: str
    page: Page
    wanted: Facts
    unconfirmed: str
    notes: tuple[str, ...] = ()

    def result(
        self,
        status: ChangeStatus,
        before: Facts | None,
        after: Facts | None,
        notes: tuple[str, ...] = (),
    ) -> ChangeResult:
        return ChangeResult(
            self.action,
            self.target,
            before,
            after,
            status,
            (*notes, *self.notes),
            FocusOutcome.NOT_NEEDED,
        )


class PageChanger:
    def __init__(self, desk: SettingsDesk) -> None:
        self._desk = desk

    def apply(
        self, change: Change, read: Callable[[], Facts], act: Callable[[Callable[[], None]], None]
    ) -> ChangeResult:
        pressed: list[bool] = []
        with self._desk.session():
            before: Facts | None = None
            try:
                with self._desk.shown(change.page):
                    before = read()
                    if before == change.wanted:
                        return change.result(ChangeStatus.UNCHANGED, before, before)
                    act(lambda: pressed.append(True))
                with self._desk.shown(change.page):
                    after = read()
            except (OfficeError, CleanupError) as failure:
                if not pressed:
                    raise
                notes = (change.unconfirmed, error_text(failure))
                return change.result(ChangeStatus.UNCONFIRMED, before, None, notes)
        if after != change.wanted:
            return change.result(ChangeStatus.UNCONFIRMED, before, after, (change.unconfirmed,))
        return change.result(ChangeStatus.CHANGED, before, after)
