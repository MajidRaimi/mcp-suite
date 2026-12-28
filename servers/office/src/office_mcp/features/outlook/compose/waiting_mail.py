from __future__ import annotations

import re
from collections.abc import Callable, Sequence
from dataclasses import dataclass
from enum import StrEnum

from office_mcp.features.outlook.compose.deps import ComposeDeps
from office_mcp.features.outlook.compose.gateway import ComposeSurface, ShownMail
from office_mcp.features.outlook.compose.matching import spaced, spoken_start, spoken_words
from office_mcp.features.outlook.compose.people_fit import rules_out
from office_mcp.features.outlook.compose.verify import (
    FORWARD_PREFIXES,
    base_subject,
    first_prefix,
    shows_topic,
)
from office_mcp.features.outlook.models import Row
from office_mcp.shared.errors import DuplicateSendError, ElementNotFoundError
from office_mcp.shared.recipients import normalize_email

STATE_SECONDS = 6.0
PREVIEW_START = 40
PREFIXES = re.compile(r"(?:^|, )((?:(?:re|fwd?)\s*:\s*)+)$")
WAITS_ALREADY = (
    "the same mail already waits in Drafts for its send time (key {key}), so nothing was sent; "
    "cancel it with outlook_undo_send and that key, or pass allow_duplicate=true only if it really "
    "must go out twice"
)
MAY_WAIT = (
    "Drafts holds the same mail (key {key}) and Outlook did not show whether it waits for a send "
    "time, so nothing was sent; look at it on the Mac, or pass allow_duplicate=true only if it "
    "really must go out twice"
)


class DraftState(StrEnum):
    ORDINARY = "ordinary"
    SCHEDULED = "scheduled"
    UNKNOWN = "unknown"


@dataclass(frozen=True)
class ShownDraft:
    state: DraftState
    surface: ComposeSurface | None = None


@dataclass(frozen=True)
class Outgoing:
    subject: str
    body: str
    to: tuple[str, ...]

    def could_be_row(self, row: Row) -> bool:
        title = row.summary.title
        if not shows_topic(title, self.subject):
            return False
        base = spaced(base_subject(self.subject))
        before = spaced(title).removesuffix(base)
        prefixes = PREFIXES.search(before)
        if prefixes and self._answers_otherwise(prefixes[1]):
            return False
        if rules_out(PREFIXES.sub("", before).strip(", "), self.to):
            return False
        start = spoken_start(self.body)[:PREVIEW_START]
        return start in spoken_words(row.summary.preview)

    def is_not(self, shown: ShownMail | None) -> bool:
        if shown is None:
            return False
        if self._answers_otherwise(shown.subject):
            return True
        found = [person.address for person in shown.people]
        if not found or None in found:
            return False
        wanted = {normalize_email(address) for address in self.to}
        return wanted.isdisjoint(normalize_email(address) for address in found if address)

    def _answers_otherwise(self, subject: str) -> bool:
        return not spoken_start(self.body) and answer_kind(subject) != answer_kind(self.subject)


def answer_kind(subject: str) -> str:
    prefix = first_prefix(subject)
    return "forward" if prefix in FORWARD_PREFIXES else prefix


class DraftLook:
    def __init__(self, deps: ComposeDeps) -> None:
        self._deps = deps

    def open(self, row: Row) -> ShownDraft:
        try:
            self._deps.gateway.show_row(row.node)
        except ElementNotFoundError:
            return ShownDraft(DraftState.UNKNOWN)
        shown = self._deps.waiter.until(self._shown, STATE_SECONDS)
        return shown or ShownDraft(DraftState.UNKNOWN)

    def _shown(self) -> ShownDraft | None:
        if self._deps.schedule.scheduled_notice():
            return ShownDraft(DraftState.SCHEDULED)
        gateway = self._deps.gateway
        return next(
            (
                ShownDraft(DraftState.ORDINARY, surface)
                for surface in gateway.surfaces()
                if surface.inline and gateway.is_loaded(surface)
            ),
            None,
        )


class WaitingMail:
    def __init__(
        self, deps: ComposeDeps, leave: Callable[[ComposeSurface, Row, frozenset[str]], None]
    ) -> None:
        self._deps = deps
        self._look = DraftLook(deps)
        self._leave = leave

    def refuse(self, rows: Sequence[Row], mail: Outgoing, own: str) -> None:
        before = frozenset(row.summary.key for row in rows)
        for row in rows:
            if row.summary.key == own or not mail.could_be_row(row):
                continue
            shown = self._look.open(row)
            if shown.state is DraftState.UNKNOWN:
                raise DuplicateSendError(MAY_WAIT.format(key=row.summary.key))
            if shown.surface is not None:
                self._leave(shown.surface, row, before)
            elif not mail.is_not(self._deps.gateway.shown_mail()):
                raise DuplicateSendError(WAITS_ALREADY.format(key=row.summary.key))
