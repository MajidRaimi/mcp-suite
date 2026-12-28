from __future__ import annotations

import re
from collections import Counter
from collections.abc import Sequence
from enum import StrEnum

from office_mcp.features.outlook.compose.gateway import RecipientToken
from office_mcp.features.outlook.compose.recipients import EMBEDDED_EMAIL
from office_mcp.shared.recipients import normalize_email
from office_mcp.shared.text import normalize

WORDS = re.compile(r"\w+")
MORE_PEOPLE = re.compile(r"[\s,]*(?:\+\s*\d+|\band \d+)(?:\s+(?:more|others?))?$")
NO_RECIPIENT = "(no recipient)"
ADDRESS_MARK = "@"
LONGEST_NAME = 3


class Fit(StrEnum):
    SAME = "same"
    UNPROVEN = "unproven"
    OTHER = "other"


def people_fit(head: str, people: Sequence[RecipientToken]) -> Fit:
    if head == NO_RECIPIENT:
        return Fit.OTHER if people else Fit.SAME
    if not head or not people:
        return Fit.UNPROVEN
    shown = MORE_PEOPLE.sub("", head)
    segments = head_segments(shown)
    addresses = {normalize_email(person.address) for person in people if person.address}
    unread = any(person.address is None for person in people)
    named = [address for segment in segments for address in addresses_in(segment)]
    if not unread and not addresses.issuperset(named):
        return Fit.OTHER
    rest = [person for person in people if normalize_email(person.address or "") not in named]
    names = [segment for segment in segments if ADDRESS_MARK not in segment]
    fit = names_fit(names, [name_words(person) for person in rest])
    uncertain = shown != head or not addresses.issuperset(named)
    return Fit.UNPROVEN if fit is Fit.SAME and uncertain else fit


def names_fit(names: Sequence[str], people: Sequence[Counter[str]]) -> Fit:
    left = [words for words in people if words]
    nameless = len(left) < len(people)
    proven = not nameless
    start = 0
    while start < len(names):
        length = take_exact(names[start:], left)
        if length == 0:
            proven = False
            length = take_part(names[start:], left)
        if length == 0 and not nameless:
            return Fit.OTHER
        start += max(length, 1)
    return Fit.SAME if proven and not left else Fit.UNPROVEN


def take_exact(names: Sequence[str], left: list[Counter[str]]) -> int:
    for length in range(1, min(LONGEST_NAME, len(names)) + 1):
        words = words_of(" ".join(names[:length]))
        if words in left:
            left.remove(words)
            return length
    return 0


def take_part(names: Sequence[str], left: list[Counter[str]]) -> int:
    for length in range(min(LONGEST_NAME, len(names)), 0, -1):
        words = words_of(" ".join(names[:length]))
        for person in left:
            if words and (words <= person or (length == 1 and person <= words)):
                left.remove(person)
                return length
    return 0


def rules_out(head: str, addresses: Sequence[str]) -> bool:
    if head == NO_RECIPIENT:
        return True
    segments = head_segments(head)
    if (
        MORE_PEOPLE.search(head)
        or not segments
        or not all(ADDRESS_MARK in segment for segment in segments)
    ):
        return False
    shown = {address for segment in segments for address in addresses_in(segment)}
    return shown.isdisjoint(map(normalize_email, addresses))


def head_segments(head: str) -> list[str]:
    return [segment for part in head.split(",") if (segment := part.strip())]


def addresses_in(segment: str) -> list[str]:
    return [normalize_email(found) for found in EMBEDDED_EMAIL.findall(segment)]


def name_words(person: RecipientToken) -> Counter[str]:
    return words_of(given_name(person))


def words_of(text: str) -> Counter[str]:
    return Counter(WORDS.findall(text))


def given_name(person: RecipientToken) -> str:
    label = normalize(person.label)
    name = label.split(normalize(person.address), maxsplit=1)[0] if person.address else label
    return name.strip(" ,<(")
