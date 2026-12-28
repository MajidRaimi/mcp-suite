from __future__ import annotations

from typing import Annotated, Any

from pydantic import Field

from office_mcp.features.outlook.folders.service import FolderChange, FolderService
from office_mcp.shared.owner import Owner
from office_mcp.shared.registry import (
    EXPERIMENTAL_PREFIX,
    Effect,
    Stability,
    ToolGroup,
    ToolSpec,
)
from office_mcp.shared.runner import Lazy, Runner

FOLDER_BUDGET = 60.0
FolderName = Annotated[str, Field(min_length=1, max_length=512)]


class FolderTools:
    def __init__(self, runner: Runner, folders: Lazy[FolderService], owner: Owner) -> None:
        self._runner = runner
        self._folders = folders
        self._owner = owner

    def specs(self) -> list[ToolSpec]:
        return [
            ToolSpec(
                "outlook_folder_set",
                self.outlook_folder_set,
                EXPERIMENTAL_PREFIX + outlook_folder_set(self._owner),
                ToolGroup.ORGANIZE,
                Effect.ORGANIZES,
                Stability.EXPERIMENTAL,
            )
        ]

    def outlook_folder_set(
        self,
        folder: FolderName,
        create: bool = False,
        parent: FolderName | None = None,
        new_name: FolderName | None = None,
        favorite: bool | None = None,
    ) -> dict[str, Any]:
        change = FolderChange(folder, create, parent, new_name, favorite)
        return self._runner.write(
            lambda _: self._folders.get().change(change).to_record(), FOLDER_BUDGET
        )


def outlook_folder_set(owner: Owner) -> str:
    return (
        f"Create, rename, move or favorite one mail folder in {owner.possessive} mailbox; one "
        "change per call, and only on their explicit request. `create` true makes `folder` inside "
        "`parent`, which is required because Outlook offers no new folder at the top. `new_name` "
        "renames `folder`, `parent` alone moves it there, and `favorite` adds it to or removes it "
        "from Favorites. Folders are names or full paths from outlook_folders. Folders of Outlook "
        "itself, such as Inbox, Sent and Archive, cannot be created, renamed or moved, and nothing "
        "goes into Deleted Items or Junk Email. Returns `status`, `before` and `after` with the "
        "path. After a rename or move, keys from that folder no longer work. A folder is never "
        "deleted here, so a new one stays until it is deleted in Outlook. If the status is "
        "unconfirmed, check outlook_folders before trying again."
    )
