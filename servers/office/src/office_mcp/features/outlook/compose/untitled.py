from __future__ import annotations

from collections import deque
from collections.abc import Sequence
from dataclasses import dataclass, field

from office_mcp.features.outlook.compose.matching import NO_SUBJECT, spaced, spoken_words
from office_mcp.features.outlook.compose.people_fit import NO_RECIPIENT
from office_mcp.features.outlook.compose.signature import STOCK_SIGNATURES, worded_lines
from office_mcp.features.outlook.models import Row
from office_mcp.shared.text import normalize

UNTITLED = f"{NO_RECIPIENT}, {NO_SUBJECT}"
PREVIEW_START = 40
KNOWN_CARDS = 10

type Lines = tuple[str, ...]

STOCK_CARDS: frozenset[Lines] = frozenset((stock,) for stock in STOCK_SIGNATURES)


class SignatureCards:
    def __init__(self) -> None:
        self._known: deque[Lines] = deque(maxlen=KNOWN_CARDS)

    def remember(self, lines: Lines) -> None:
        if lines and lines not in self._known:
            self._known.append(lines)

    def holds(self, lines: Lines) -> bool:
        return lines in self._known or lines in STOCK_CARDS

    def begins(self, lines: Lines) -> bool:
        return any(lines[: len(card)] == card for card in self._known)


@dataclass(frozen=True)
class UntitledDrafts:
    previews: tuple[str, ...] = ()
    cards: SignatureCards = field(default_factory=SignatureCards)

    @classmethod
    def among(cls, rows: Sequence[Row], cards: SignatureCards) -> UntitledDrafts:
        untitled = [row.summary for row in rows if spaced(row.summary.title) == UNTITLED]
        return cls(tuple(spoken_words(summary.preview) for summary in untitled), cards)

    def may_hold(self, body: str, sender: str) -> bool:
        lines = worded_lines(body)
        if not self._lists(body) or self.cards.holds(lines):
            return False
        return self.cards.begins(lines) or lines[0] != normalize(sender)

    def learn(self, body: str) -> None:
        if not self._lists(body):
            self.cards.remember(worded_lines(body))

    def _lists(self, body: str) -> bool:
        start = spoken_words(body)[:PREVIEW_START]
        return bool(start) and any(start in preview for preview in self.previews)
