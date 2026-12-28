from __future__ import annotations

from collections.abc import Callable
from typing import Annotated, Any

from pydantic import Field

from office_mcp.features.people import descriptions as text
from office_mcp.features.people.models import OrgRequest
from office_mcp.features.people.service import PeopleService
from office_mcp.shared.owner import Owner
from office_mcp.shared.registry import Effect, ToolGroup, ToolSpec
from office_mcp.shared.runner import Lazy, Runner

Record = dict[str, Any]
PersonRef = Annotated[str, Field(min_length=2, max_length=256)]


class PeopleTools:
    def __init__(self, runner: Runner, people: Lazy[PeopleService], owner: Owner) -> None:
        self._runner = runner
        self._people = people
        self._owner = owner

    def specs(self) -> list[ToolSpec]:
        return [
            read_spec(self.people_search, text.PEOPLE_SEARCH),
            read_spec(self.people_profile, text.PEOPLE_PROFILE),
            read_spec(self.people_org, text.people_org(self._owner)),
        ]

    def people_search(
        self,
        query: Annotated[str, Field(min_length=2, max_length=100)],
        limit: Annotated[int, Field(ge=1, le=10)] = 5,
    ) -> Record:
        return self._runner.read(lambda _: self._people.get().search(query, limit).to_record())

    def people_profile(self, person: PersonRef) -> Record:
        return self._runner.read(lambda _: self._people.get().profile(person).to_record())

    def people_org(
        self, person: PersonRef | None = None, peers: bool = True, reports: bool = True
    ) -> Record:
        request = OrgRequest(peers, reports)
        return self._runner.read(
            lambda deadline: self._people.get().org(person, request, deadline).to_record()
        )


def read_spec(function: Callable[..., object], description: str) -> ToolSpec:
    return ToolSpec(
        name=function.__name__,
        function=function,
        description=description,
        group=ToolGroup.READ,
        effect=Effect.READS,
    )
