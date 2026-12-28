from __future__ import annotations

import re
from collections.abc import Iterable
from urllib.parse import parse_qs, urlsplit

SAFE_LINKS_HOST = "safelinks.protection.outlook.com"
MEETING_URL = re.compile(
    r"https?://(?:"
    r"teams\.(?:microsoft|live)\.com/(?:meet/|l/meetup-join/)"
    r"|(?:[\w-]+\.)*zoom\.us/(?:j|my|w)/"
    r"|meet\.google\.com/"
    r"|(?:[\w-]+\.)*webex\.com/(?:meet/|[\w./-]*j\.php)"
    r")[^\s<>\"']+",
    re.IGNORECASE,
)


def unwrap_safe_link(url: str) -> str:
    parts = urlsplit(url)
    if not (parts.hostname or "").endswith(SAFE_LINKS_HOST):
        return url
    return next(iter(parse_qs(parts.query).get("url", [])), url)


def meeting_url(candidates: Iterable[str]) -> str:
    for candidate in candidates:
        for piece in candidate.split():
            match = MEETING_URL.search(unwrap_safe_link(piece))
            if match is not None:
                return match.group()
    return ""
