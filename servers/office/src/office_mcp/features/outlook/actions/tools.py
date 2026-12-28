from __future__ import annotations

from collections.abc import Callable
from typing import Annotated, Any, Literal

from pydantic import Field

from office_mcp.features.outlook.actions import descriptions as text
from office_mcp.features.outlook.actions.flags import FlagState
from office_mcp.features.outlook.actions.labels import MarkChange
from office_mcp.features.outlook.actions.service import MAX_REFS, ActionsService
from office_mcp.features.outlook.actions.snooze import SnoozeUntil
from office_mcp.features.outlook.folders.tools import FolderTools
from office_mcp.shared.owner import Owner
from office_mcp.shared.registry import (
    EXPERIMENTAL_PREFIX,
    Effect,
    Stability,
    ToolGroup,
    ToolSpec,
)
from office_mcp.shared.results import ActionResult
from office_mcp.shared.runner import BATCH_BUDGET, Deadline, Lazy, Runner

Record = dict[str, Any]
Keys = Annotated[list[str], Field(min_length=1, max_length=MAX_REFS, description=text.REFS_HELP)]
FolderHint = Annotated[str | None, Field(description=text.FOLDER_HELP)]
DestinationName = Annotated[
    str, Field(min_length=1, max_length=256, description=text.DESTINATION_HELP)
]
ReadFlag = Annotated[bool | None, Field(description=text.READ_HELP)]
PinFlag = Annotated[bool | None, Field(description=text.PIN_HELP)]
CopyFlag = Annotated[bool, Field(description=text.COPY_HELP)]
CategoryName = Annotated[str, Field(min_length=1, max_length=256)]
Categories = Annotated[
    list[CategoryName] | None, Field(max_length=MAX_REFS, description=text.CATEGORIES_HELP)
]
SnoozeChoice = Annotated[
    Literal["later_today", "this_evening", "tomorrow", "this_weekend", "next_week", "clear"],
    Field(description=text.SNOOZE_HELP),
]
FlagChoice = Annotated[
    Literal["today", "tomorrow", "this_week", "next_week", "no_date", "clear"],
    Field(description=text.STATE_HELP),
]
Work = Callable[[ActionsService, Deadline], ActionResult]


class ActionsTools:
    def __init__(self, runner: Runner, actions: Lazy[ActionsService], owner: Owner) -> None:
        self._runner = runner
        self._actions = actions
        self._owner = owner

    def outlook_archive(self, refs: Keys, folder: FolderHint = None) -> Record:
        return self._batch(lambda service, deadline: service.archive(refs, folder, deadline))

    def outlook_delete(self, refs: Keys, folder: FolderHint = None) -> Record:
        return self._batch(lambda service, deadline: service.delete(refs, folder, deadline))

    def outlook_move(
        self,
        refs: Keys,
        destination: DestinationName,
        folder: FolderHint = None,
        copy: CopyFlag = False,
    ) -> Record:
        if copy:
            return self._batch(
                lambda service, deadline: service.copy(refs, destination, folder, deadline)
            )
        return self._batch(
            lambda service, deadline: service.move(refs, destination, folder, deadline)
        )

    def outlook_mark(
        self,
        refs: Keys,
        read: ReadFlag = None,
        folder: FolderHint = None,
        pinned: PinFlag = None,
        add_categories: Categories = None,
        remove_categories: Categories = None,
    ) -> Record:
        change = MarkChange(
            read, pinned, tuple(add_categories or ()), tuple(remove_categories or ())
        )
        return self._batch(lambda service, deadline: service.change(refs, change, folder, deadline))

    def outlook_snooze(self, refs: Keys, until: SnoozeChoice, folder: FolderHint = None) -> Record:
        chosen = SnoozeUntil(until)
        return self._batch(lambda service, deadline: service.snooze(refs, chosen, folder, deadline))

    def outlook_flag(
        self, refs: Keys, state: FlagChoice = "no_date", folder: FolderHint = None
    ) -> Record:
        chosen = FlagState(state)
        return self._batch(lambda service, deadline: service.flag(refs, chosen, folder, deadline))

    def specs(self) -> list[ToolSpec]:
        folders = Lazy(lambda: self._actions.get().folders())
        return [
            *self._mail_specs(),
            *FolderTools(self._runner, folders, self._owner).specs(),
        ]

    def _mail_specs(self) -> list[ToolSpec]:
        owner = self._owner
        return [
            organize(self.outlook_archive, text.outlook_archive(owner), Effect.ORGANIZES),
            organize(self.outlook_delete, text.outlook_delete(owner), Effect.SOFT_DELETES),
            organize(self.outlook_move, text.outlook_move(owner), Effect.ORGANIZES),
            organize(self.outlook_mark, text.outlook_mark(owner), Effect.ORGANIZES),
            organize(self.outlook_flag, text.outlook_flag(owner), Effect.ORGANIZES),
            organize(
                self.outlook_snooze,
                EXPERIMENTAL_PREFIX + text.outlook_snooze(owner),
                Effect.ORGANIZES,
                Stability.EXPERIMENTAL,
            ),
        ]

    def _batch(self, work: Work) -> Record:
        return self._runner.write(
            lambda deadline: work(self._actions.get(), deadline).to_record(), BATCH_BUDGET
        )


def organize(
    function: Callable[..., object],
    description: str,
    effect: Effect,
    stability: Stability = Stability.STABLE,
) -> ToolSpec:
    return ToolSpec(
        name=function.__name__,
        function=function,
        description=description,
        group=ToolGroup.ORGANIZE,
        effect=effect,
        stability=stability,
    )
