from __future__ import annotations

from typing import Annotated, Any, Literal

from pydantic import Field

from office_mcp.features.outlook.actions.reactions import MailReaction, ReactionService
from office_mcp.shared.owner import Owner
from office_mcp.shared.registry import (
    EXPERIMENTAL_PREFIX,
    Effect,
    Stability,
    ToolGroup,
    ToolSpec,
)
from office_mcp.shared.runner import Lazy, Runner

REACT_BUDGET = 60.0
Key = Annotated[str, Field(min_length=1, max_length=256)]
FolderHint = Annotated[str | None, Field(max_length=512)]
ReactionName = Literal["like", "love", "laugh", "celebrate", "surprised", "sad"]


class ReactionTools:
    def __init__(self, runner: Runner, reactions: Lazy[ReactionService], owner: Owner) -> None:
        self._runner = runner
        self._reactions = reactions
        self._owner = owner

    def specs(self) -> list[ToolSpec]:
        return [
            ToolSpec(
                "outlook_react",
                self.outlook_react,
                EXPERIMENTAL_PREFIX + outlook_react(self._owner),
                ToolGroup.SEND,
                Effect.SENDS,
                Stability.EXPERIMENTAL,
            )
        ]

    def outlook_react(
        self,
        ref: Key,
        reaction: ReactionName = "like",
        remove: bool = False,
        folder: FolderHint = None,
    ) -> dict[str, Any]:
        chosen = MailReaction(reaction)
        return self._runner.write(
            lambda _: self._reactions.get().react(ref, chosen, remove, folder).to_record(),
            REACT_BUDGET,
        )


def outlook_react(owner: Owner) -> str:
    return (
        f"React to one mail as {owner.label}, or take that reaction back with `remove` true. "
        "Everyone on the mail can see it, so use it only on their explicit request. `ref` is a "
        "key from outlook_conversations or outlook_search, and the reaction goes to the message "
        "that the list shows. Outlook allows one reaction for each person and only inside the "
        "organization, so a new one replaces the old one. The mail is refused when not all of "
        "its addresses can be read or when one of them is not allowed. The result has the "
        "`reactions` after the change. If it is not verified, look at the mail with outlook_read "
        "before trying again."
    )
