from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path

from fakes.p3_compose import OWNER, SIGNATURE, ComposeRig, FakeCompose, FakeDraft, compose_rig
from office_mcp.features.outlook.compose.gateway import RecipientField
from office_mcp.features.outlook.drafts.factory import Drafts, build_drafts

SUBJECT = "Office check draft"
TEXT = "Hello there"


@dataclass
class DraftRig:
    compose: ComposeRig
    drafts: Drafts
    key: str

    def keep_on_leave(self, subject: str = SUBJECT, preview: str = TEXT) -> None:
        self.compose.compose.on_leave = lambda: self._put(subject, preview)

    def _put(self, subject: str, preview: str) -> None:
        self.compose.put_in_drafts(subject, preview, time_label="9:29 AM")

    def recipients(self, field: RecipientField) -> list[str | None]:
        fake = self.compose.compose
        return [token.address for token in fake._tokens.get(field, [])]


def draft_rig(
    draft: FakeDraft | None = None,
    allowlist: str | None = None,
    uploads: Path | None = None,
    baseline: str = SIGNATURE,
    prepare: Callable[[ComposeRig], None] | None = None,
) -> DraftRig:
    shown = draft or FakeDraft(to=(OWNER,), subject=SUBJECT, body=f"{TEXT}{SIGNATURE}")
    compose = compose_rig(
        compose=FakeCompose(draft=shown, baseline=baseline), allowlist=allowlist, uploads=uploads
    )
    compose.put_in_drafts(shown.subject, TEXT)
    key = compose.service.dispatcher.tracker.drafts()[0].summary.key
    if prepare is not None:
        prepare(compose)
    return DraftRig(compose, build_drafts(compose.service, compose.outlook), key)
