from __future__ import annotations

import re
from collections.abc import Iterable, Sequence

from office_mcp.features.people.labels import tidy
from office_mcp.features.people.models import DirectoryHit, Resolved
from office_mcp.shared.errors import AmbiguousTargetError, TargetNotFoundError
from office_mcp.shared.recipients import is_email, normalize_email
from office_mcp.shared.text import normalize

SUGGESTION_CAP = 3
PEOPLE_SUGGESTION = re.compile(
    r"\bpeople suggestion\s+\d+\s+of\s+\d+(?:\s+highlighted)?\.?\s+", re.IGNORECASE
)
NAME_TRIM = " ,;:<>()[]"
NAME_BREAK = re.compile(r"[\s\-,.'()]+")
INCOMPLETE = (
    f"Outlook suggests at most {SUGGESTION_CAP} people, so more may exist. "
    "Use the exact email address."
)

NAMESAKES = (
    "This is {person}. "
    f"Outlook suggests at most {SUGGESTION_CAP} people, so someone else with the same name may "
    "exist. Use the exact email address to be sure."
)


def parse_hit(text: str) -> DirectoryHit | None:
    line = tidy(text)
    marker = PEOPLE_SUGGESTION.search(line)
    if marker is None:
        return None
    rest = line[marker.end() :]
    address = rest.rpartition(" ")[2].strip(NAME_TRIM)
    if not is_email(address):
        return None
    name = rest.rpartition(" ")[0].strip(NAME_TRIM)
    return DirectoryHit(name=name or address, email=address)


def fits(hit: DirectoryHit, query: str) -> bool:
    if is_email(query):
        return hit.address == normalize_email(query)
    words = words_of(query)
    known = (*words_of(hit.name), hit.address.partition("@")[0])
    return bool(words) and all(any(part.startswith(word) for part in known) for word in words)


def words_of(text: str) -> tuple[str, ...]:
    return tuple(part for part in NAME_BREAK.split(normalize(text)) if part)


def pick(query: str, hits: Sequence[DirectoryHit]) -> DirectoryHit:
    fitting = [hit for hit in hits if fits(hit, query)]
    if is_email(query):
        return exact_address(query, fitting)
    named = [hit for hit in fitting if normalize(hit.name) == normalize(query)]
    if len(named) == 1:
        return named[0]
    if not fitting:
        raise TargetNotFoundError(not_found(query, hits))
    if len(fitting) == 1 and not may_have_more(hits):
        return fitting[0]
    raise AmbiguousTargetError(
        f"More than one person may fit {query!r}. {INCOMPLETE}", describe_all(named or fitting)
    )


def resolve(query: str, hits: Sequence[DirectoryHit]) -> Resolved:
    hit = pick(query, hits)
    certain = is_email(query) or not may_have_more(hits)
    return Resolved(hit, () if certain else (NAMESAKES.format(person=hit.describe()),))


def may_have_more(hits: Sequence[DirectoryHit]) -> bool:
    return len(hits) >= SUGGESTION_CAP


def exact_address(query: str, fitting: Sequence[DirectoryHit]) -> DirectoryHit:
    if not fitting:
        raise TargetNotFoundError(
            f"Outlook's people suggestions do not show the address {query}. Check the spelling."
        )
    return fitting[0]


def not_found(query: str, hits: Sequence[DirectoryHit]) -> str:
    message = f"Outlook's people suggestions show nobody named {query!r}."
    if not hits:
        return message
    return f"{message} It suggested instead: {'; '.join(describe_all(hits))}"


def describe_all(hits: Iterable[DirectoryHit]) -> list[str]:
    return [hit.describe() for hit in hits]
