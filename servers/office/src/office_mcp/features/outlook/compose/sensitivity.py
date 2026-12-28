from __future__ import annotations

import re
from collections.abc import Sequence

from office_mcp.shared.errors import ComposeError, TextEntryError

MAX_LEVELS = 3
MAX_LABEL = 120
SHOWN_SEPARATOR = "\\"
SPACED_SEPARATOR = re.compile(r"\s*\\\s*")

LabelPath = tuple[str, ...]


def validate_sensitivity(path: Sequence[str]) -> LabelPath:
    labels = tuple(label.strip() for label in path)
    if len(labels) > MAX_LEVELS:
        raise ComposeError(f"sensitivity takes a menu path of at most {MAX_LEVELS} labels")
    for label in labels:
        if not label or len(label) > MAX_LABEL:
            raise ComposeError(f"each sensitivity label takes 1 to {MAX_LABEL} characters")
        if "\n" in label or "\r" in label:
            raise ComposeError("each sensitivity label must be a single line")
    return labels


def fold(text: str) -> str:
    return " ".join(text.split()).casefold()


def same_path(first: LabelPath, second: LabelPath) -> bool:
    return [fold(label) for label in first] == [fold(label) for label in second]


def show_label(path: LabelPath) -> str:
    return " > ".join(path)


def shows_label(shown: str, path: LabelPath) -> bool:
    text = SPACED_SEPARATOR.sub(lambda _found: SHOWN_SEPARATOR, fold(shown))
    wanted = [fold(label) for label in path]
    return bool(wanted) and text in (SHOWN_SEPARATOR.join(wanted), wanted[-1])


def names_a_label(text: str, offered: Sequence[LabelPath]) -> bool:
    return SHOWN_SEPARATOR in text or any(shows_label(text, path) for path in offered)


def shown_path(shown: Sequence[str], offered: Sequence[LabelPath]) -> LabelPath:
    found = [path for path in offered if any(shows_label(text, path) for text in shown)]
    return found[0] if len(found) == 1 else ()


def require_label(shown: Sequence[str], path: LabelPath) -> None:
    if not path or any(shows_label(text, path) for text in shown):
        return
    raise TextEntryError(f"the compose does not show the sensitivity label {show_label(path)!r}")
