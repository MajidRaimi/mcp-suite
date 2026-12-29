from __future__ import annotations

from collections import Counter
from collections.abc import Iterable, Mapping
from dataclasses import dataclass

from office_mcp.features.outlook.listing import same_place
from office_mcp.features.outlook.local.layout import FolderType, StoredFolder
from office_mcp.shared.text import normalize

PATH_SEPARATOR = "/"
MAX_DEPTH = 32


@dataclass(frozen=True)
class FolderTree:
    folders: Mapping[int, StoredFolder]
    root: int

    @property
    def own(self) -> list[StoredFolder]:
        return [folder for folder in self.folders.values() if self.belongs(folder)]

    def belongs(self, folder: StoredFolder) -> bool:
        return bool(folder.name) and root_of(self.folders, folder) == self.root

    def named(self, wanted: str) -> StoredFolder | None:
        target = normalize(wanted)
        by_path = [folder for folder in self.own if normalize(self.path(folder)) == target]
        if len(by_path) == 1:
            return by_path[0]
        by_name = [folder for folder in self.own if same_place(folder.name, wanted)]
        return by_name[0] if len(by_name) == 1 else None

    def of_type(self, kind: FolderType) -> StoredFolder | None:
        return next((folder for folder in self.own if folder.type == kind), None)

    def path(self, folder: StoredFolder) -> str:
        names = [folder.name]
        above = self.folders.get(folder.parent)
        while above is not None and above.name and len(names) < MAX_DEPTH:
            names.append(above.name)
            above = self.folders.get(above.parent)
        return PATH_SEPARATOR.join(reversed(names))

    def below(self, folder: StoredFolder) -> list[StoredFolder]:
        return [found for found in self.own if folder.key in ancestors(self.folders, found)]


def ancestors(folders: Mapping[int, StoredFolder], folder: StoredFolder) -> list[int]:
    keys = [folder.key]
    above = folders.get(folder.parent)
    while above is not None and len(keys) < MAX_DEPTH:
        keys.append(above.key)
        above = folders.get(above.parent)
    return keys


def root_of(folders: Mapping[int, StoredFolder], folder: StoredFolder) -> int:
    top = folders.get(ancestors(folders, folder)[-1])
    return top.parent if top is not None else folder.parent


def folder_tree(folders: Iterable[StoredFolder], used: Counter[int]) -> FolderTree | None:
    known = {folder.key: folder for folder in folders}
    kinds: dict[int, set[int]] = {}
    mail: Counter[int] = Counter()
    for folder in known.values():
        root = root_of(known, folder)
        kinds.setdefault(root, set()).add(folder.type)
        mail[root] += used[folder.key]
    mailboxes = [
        root
        for root, count in mail.items()
        if count and {FolderType.INBOX, FolderType.SENT} <= kinds[root]
    ]
    return FolderTree(known, mailboxes[0]) if len(mailboxes) == 1 else None
