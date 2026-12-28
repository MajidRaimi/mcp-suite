from __future__ import annotations

from dataclasses import asdict, dataclass
from enum import StrEnum
from typing import Any


class ResultType(StrEnum):
    MESSAGE = "message"
    GROUP_CHAT = "group_chat"
    PERSON = "person"
    FILE = "file"
    SUGGESTION = "suggestion"


class Match(StrEnum):
    ALL = "all"
    SOME = "some"
    NONE = "none"


@dataclass(frozen=True)
class SearchResult:
    type: ResultType
    text: str
    chat: str = ""
    members: str = ""
    time: str = ""
    match: Match = Match.ALL

    def to_record(self) -> dict[str, Any]:
        return {**asdict(self), "type": self.type.value, "match": self.match.value}


@dataclass(frozen=True)
class SearchAnswer:
    results: tuple[SearchResult, ...]
    notes: tuple[str, ...] = ()
