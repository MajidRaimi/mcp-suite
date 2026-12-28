from __future__ import annotations

import re
from collections.abc import Callable
from dataclasses import dataclass

from office_mcp.shared.errors import ComposeError
from office_mcp.shared.text import normalize
from office_mcp.shared.waiting import Waiter

WORD = re.compile(r"\w")
STOCK_SIGNATURES = frozenset({"get outlook for mac"})
QUOTE_START = "from: "
QUOTE_FIELDS = ("date:", "sent:", "to:", "cc:", "subject:")
SIGNATURE_SECONDS = 5.0
BLANK_ROUNDS = 5
CHANGE_SECONDS = 2.0
INVISIBLE = dict.fromkeys(map(ord, "￼​⁠﻿"))
SIGNATURE_MISSING_NOTE = (
    "WARNING: the formal signature card is missing. Outlook put its own signature 'Get Outlook "
    "for Mac' under the text because the signature add-in is not running. Outlook must be "
    "restarted to bring the card back; this server never restarts it"
)
NO_SIGNATURE = (
    "I cannot tell your text from the quoted mail, because the signature was not found in the "
    "draft. Send it in Outlook, or write it again with outlook_reply"
)
SIGNATURE_UNSEEN_NOTE = "the signature could not be checked: {reason}"


def plain_line(line: str) -> str:
    return normalize(line.translate(INVISIBLE))


def signature_lines(baseline: str) -> list[str]:
    lines: list[str] = []
    for line in baseline.splitlines():
        shown = plain_line(line)
        if shown.startswith(QUOTE_START):
            break
        if shown:
            lines.append(shown)
    return lines


def worded_lines(body: str) -> tuple[str, ...]:
    return tuple(shown for line in body.splitlines() if WORD.search(shown := plain_line(line)))


def is_stock_signature(baseline: str) -> bool:
    lines = signature_lines(baseline)
    return bool(lines) and lines[0] in STOCK_SIGNATURES


def shows_stock_signature(body: str) -> bool:
    return any(split_at_signature(body, stock) is not None for stock in STOCK_SIGNATURES)


def settled_baseline(read: Callable[[], str], waiter: Waiter) -> str:
    seen = [read()]

    def steady() -> bool:
        seen.append(read())
        rounds = 2 if signature_lines(seen[-1]) else BLANK_ROUNDS
        return len(set(seen[-rounds:])) == 1 and (
            len(seen) >= rounds and not is_stock_signature(seen[-1])
        )

    waiter.sleep(waiter.poll)
    waiter.until(steady, SIGNATURE_SECONDS)
    return seen[-1]


def changed_baseline(read: Callable[[], str], before: str, waiter: Waiter) -> str:
    waiter.until(lambda: read() != before, CHANGE_SECONDS)
    seen = [read()]

    def steady() -> bool:
        seen.append(read())
        return seen[-1] == seen[-2]

    waiter.sleep(waiter.poll)
    waiter.until(steady, SIGNATURE_SECONDS)
    return seen[-1]


@dataclass(frozen=True)
class DraftText:
    own: str
    tail: str


def split_at_signature(body: str, signature: str) -> DraftText | None:
    wanted = signature_lines(signature)
    if not wanted:
        return None
    lines = body.splitlines(keepends=True)
    shown = [(index, text) for index, line in enumerate(lines) if (text := plain_line(line))]
    size = len(wanted)
    for start in range(len(shown) - size + 1):
        window = shown[start : start + size]
        if [text for _, text in window] == wanted:
            return cut_text(body, "".join(lines[: window[0][0]]))
    return None


def text_below(tail: str, signature: str) -> str:
    own_card = [line for line in signature_lines(signature) if WORD.search(line)]
    wanted = [own_card, *([stock] for stock in STOCK_SIGNATURES)]
    lines = [line for line in tail.splitlines() if WORD.search(plain_line(line))]
    shown = [plain_line(line) for line in lines]
    for known in wanted:
        if known and shown[: len(known)] == known:
            rest = shown[len(known) :]
            quote = next(
                (index for index in range(len(rest)) if starts_quoted_mail(rest[index:])),
                len(rest),
            )
            return " ".join(line.strip() for line in lines[len(known) :][:quote])
    return ""


def starts_quoted_mail(lines: list[str]) -> bool:
    return lines[0].startswith(QUOTE_START) and (
        len(lines) > 1 and lines[1].startswith(QUOTE_FIELDS)
    )


def cut_text(body: str, above: str) -> DraftText | None:
    if any(plain_line(line).startswith(QUOTE_START) for line in above.splitlines()):
        return None
    own = above.rstrip()
    return DraftText(own=own, tail=body[len(own) :])


def own_text(body: str, signature: str) -> DraftText:
    for candidate in (signature, *STOCK_SIGNATURES):
        found = split_at_signature(body, candidate)
        if found is not None:
            return found
    if not "".join(map(plain_line, body.splitlines())):
        return DraftText(own="", tail=body)
    raise ComposeError(NO_SIGNATURE)
