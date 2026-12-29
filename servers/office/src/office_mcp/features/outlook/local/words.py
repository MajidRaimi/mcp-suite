from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass
from html import unescape

from office_mcp.shared.text import ARABIC_FOLDS

SILENT_PARTS = re.compile(r"<(script|style|head|title)\b.*?</\1\s*>|<!--.*?-->", re.I | re.S)
TAGS = re.compile(r"<[^>]*>")
MARKS = re.compile(
    "[\u0300-\u036f\u0610-\u061a\u064b-\u065f\u0670\u200b-\u200f\u202a-\u202e\u2066-\u2069\ufeff]"
)
ARABIC = re.compile("[\u0600-\u06ff]")
PIECES = re.compile(r'"([^"]*)"|(\S+)')
OPERATORS = re.compile(
    r"(?<!\S)[A-Za-z]+:(?!//)\S|[()]|(?<!\S)(?:AND|OR|NOT|NEAR)(?!\S)|\*|(?<!\S)-\S"
)
MAX_CONTENT = 200_000
MAX_WORDS = 40_000


def fold(text: str) -> str:
    if not text.isascii():
        text = MARKS.sub("", unicodedata.normalize("NFKD", text)).translate(ARABIC_FOLDS)
    return " ".join(text.casefold().split())


def content_words(html: str) -> str:
    visible = TAGS.sub(" ", SILENT_PARTS.sub(" ", html[:MAX_CONTENT]))
    return fold(unescape(visible)[:MAX_WORDS])


def uses_operators(query: str) -> bool:
    return OPERATORS.search(query) is not None


@dataclass(frozen=True)
class Term:
    text: str
    pattern: re.Pattern[str]

    def found_in(self, folded: str) -> bool:
        return self.text in folded and self.pattern.search(folded) is not None


def terms_of(query: str) -> tuple[Term, ...]:
    pieces = (fold(quoted or word) for quoted, word in PIECES.findall(query))
    return tuple(Term(piece, pattern_for(piece)) for piece in pieces if piece)


def pattern_for(piece: str) -> re.Pattern[str]:
    starts_word = piece[0].isalnum() and ARABIC.search(piece) is None
    return re.compile((r"(?<!\w)" if starts_word else "") + re.escape(piece))
