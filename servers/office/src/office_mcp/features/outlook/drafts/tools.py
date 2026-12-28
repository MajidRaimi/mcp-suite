from __future__ import annotations

from collections.abc import Callable
from typing import Annotated

from pydantic import Field

from office_mcp.features.outlook.compose.recipients import MAX_PER_FIELD
from office_mcp.features.outlook.compose.tools import (
    Attachments,
    ExtraRecipients,
    FolderHint,
    Key,
    Recipients,
    Record,
    SendAt,
    Sensitivity,
    Subject,
    send_spec,
)
from office_mcp.features.outlook.drafts import descriptions as text
from office_mcp.features.outlook.drafts.factory import Drafts
from office_mcp.features.outlook.drafts.models import DraftKind, DraftRequest, DraftSend
from office_mcp.shared.drafts import Channel
from office_mcp.shared.owner import Owner
from office_mcp.shared.registry import (
    EXPERIMENTAL_PREFIX,
    Effect,
    Stability,
    ToolGroup,
    ToolSpec,
)
from office_mcp.shared.runner import SEND_BUDGET, Lazy, Runner

DraftSubject = Annotated[str | None, Field(max_length=255)]
DraftBody = Annotated[str | None, Field(max_length=20000)]
DraftRecipients = Annotated[list[str] | None, Field(max_length=MAX_PER_FIELD)]


class DraftTools:
    def __init__(
        self,
        runner: Runner,
        drafts: Lazy[Drafts],
        owner: Owner,
        rules_text: Callable[[Channel], str],
    ) -> None:
        self._runner = runner
        self._drafts = drafts
        self._owner = owner
        self._rules_text = rules_text

    def outlook_draft_save(
        self,
        kind: DraftKind = DraftKind.NEW,
        ref: Key | None = None,
        to: DraftRecipients = None,
        cc: DraftRecipients = None,
        bcc: DraftRecipients = None,
        subject: DraftSubject = None,
        body: DraftBody = None,
        attachments: Attachments = None,
        sensitivity: Sensitivity = None,
        folder: FolderHint = None,
    ) -> Record:
        request = DraftRequest(
            kind=kind,
            ref=ref or "",
            to=optional(to),
            cc=optional(cc),
            bcc=optional(bcc),
            subject=subject,
            body=body,
            attachments=tuple(attachments or ()),
            sensitivity=tuple(sensitivity or ()),
            folder=folder,
        )
        return self._runner.write(
            lambda _deadline: self._drafts.get().writer.save(request).to_record(), SEND_BUDGET
        )

    def outlook_draft_send(
        self,
        ref: Key,
        to: Recipients,
        subject: Subject,
        cc: ExtraRecipients = None,
        bcc: ExtraRecipients = None,
        attachments: Attachments = None,
        send_at: SendAt = None,
        allow_duplicate: bool = False,
        dry_run: bool = False,
    ) -> Record:
        request = DraftSend(
            ref=ref,
            to=tuple(to),
            subject=subject,
            cc=tuple(cc or ()),
            bcc=tuple(bcc or ()),
            attachments=tuple(attachments or ()),
            send_at=send_at or "",
            allow_duplicate=allow_duplicate,
            dry_run=dry_run,
        )
        return self._runner.write(
            lambda deadline: self._drafts.get().sender.send(request, deadline).to_record(),
            SEND_BUDGET,
        )

    def specs(self) -> list[ToolSpec]:
        rules = self._rules_text(Channel.EMAIL)
        return [
            ToolSpec(
                name="outlook_draft_save",
                function=self.outlook_draft_save,
                description=EXPERIMENTAL_PREFIX + text.outlook_draft_save(self._owner, rules),
                group=ToolGroup.ORGANIZE,
                effect=Effect.WRITES_LOCAL,
                stability=Stability.EXPERIMENTAL,
            ),
            send_spec(
                self.outlook_draft_send,
                EXPERIMENTAL_PREFIX + text.outlook_draft_send(self._owner, rules),
                Stability.EXPERIMENTAL,
            ),
        ]


def optional(addresses: list[str] | None) -> tuple[str, ...] | None:
    return None if addresses is None else tuple(addresses)
