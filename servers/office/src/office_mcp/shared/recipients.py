from __future__ import annotations

import re
from collections.abc import Callable, Sequence
from dataclasses import dataclass

from office_mcp.shared.errors import OfficeError, RecipientNotAllowedError, SettingsError

SELF_ENTRY = "teams:self"
OUTLOOK_SELF_ENTRY = "outlook:self"
TEAMS_PREFIX = "teams:"
ALLOWLIST_VARIABLE = "OFFICE_MCP_SEND_ONLY_TO"
DOMAIN = r"[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?(?:\.[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?)+"
EMAIL_PATTERN = re.compile(rf"[a-z0-9_%+'-]+(?:\.[a-z0-9_%+'-]+)*@{DOMAIN}", re.IGNORECASE)
DOMAIN_PATTERN = re.compile(DOMAIN, re.IGNORECASE)
THREAD_PATTERN = re.compile(r"[^\s,]+")
OWN_ADDRESS_UNKNOWN = (
    f" {OUTLOOK_SELF_ENTRY} allows nothing right now because the signed-in Outlook address could "
    "not be read."
)


@dataclass(frozen=True)
class Allowlist:
    emails: frozenset[str]
    domains: frozenset[str]
    teams_threads: frozenset[str]
    teams_self: bool
    outlook_self: bool = False

    def entries(self) -> tuple[str, ...]:
        return (
            *sorted(self.emails),
            *(f"@{domain}" for domain in sorted(self.domains)),
            *((OUTLOOK_SELF_ENTRY,) if self.outlook_self else ()),
            *((SELF_ENTRY,) if self.teams_self else ()),
            *(f"{TEAMS_PREFIX}{thread}" for thread in sorted(self.teams_threads)),
        )

    def allows_email(self, address: str, own_address: str = "") -> bool:
        normalized = normalize_email(address)
        if not is_email(normalized):
            return False
        if normalized in self.emails or normalized.rpartition("@")[2] in self.domains:
            return True
        return self.outlook_self and normalized == normalize_email(own_address)

    def allows_thread(self, thread_id: str, self_thread: str) -> bool:
        if thread_id in self.teams_threads:
            return True
        return self.teams_self and bool(self_thread) and thread_id == self_thread


def is_email(text: str) -> bool:
    return EMAIL_PATTERN.fullmatch(text.strip()) is not None


def normalize_email(text: str) -> str:
    return text.strip().lower()


def parse_allowlist(raw: str | None) -> Allowlist | None:
    if raw is None or not raw.strip():
        return None
    entries = [entry.strip() for entry in raw.split(",") if entry.strip()]
    if not entries:
        raise SettingsError(f"{ALLOWLIST_VARIABLE} is set but lists no entries")
    emails: set[str] = set()
    domains: set[str] = set()
    threads: set[str] = set()
    teams_self = False
    outlook_self = False
    for entry in entries:
        if entry.lower() == SELF_ENTRY:
            teams_self = True
        elif entry.lower() == OUTLOOK_SELF_ENTRY:
            outlook_self = True
        elif entry.lower().startswith(TEAMS_PREFIX):
            threads.add(parse_thread_entry(entry))
        elif entry.startswith("@"):
            domains.add(parse_domain_entry(entry))
        elif is_email(entry):
            emails.add(normalize_email(entry))
        else:
            raise SettingsError(invalid_entry(entry))
    return Allowlist(
        frozenset(emails), frozenset(domains), frozenset(threads), teams_self, outlook_self
    )


def parse_thread_entry(entry: str) -> str:
    thread = entry[len(TEAMS_PREFIX) :].strip()
    if not THREAD_PATTERN.fullmatch(thread):
        raise SettingsError(invalid_entry(entry))
    return thread


def parse_domain_entry(entry: str) -> str:
    domain = entry[1:].strip().lower()
    if not DOMAIN_PATTERN.fullmatch(domain):
        raise SettingsError(invalid_entry(entry))
    return domain


def invalid_entry(entry: str) -> str:
    return (
        f"{ALLOWLIST_VARIABLE} entry {entry!r} must be user@domain, @domain, "
        f"{OUTLOOK_SELF_ENTRY}, {SELF_ENTRY} or {TEAMS_PREFIX}<thread id>"
    )


class RecipientGuard:
    def __init__(
        self,
        allowlist: Allowlist | None,
        self_thread: str,
        own_address: Callable[[], str | None] | None = None,
    ) -> None:
        self._allowlist = allowlist
        self._self_thread = self_thread.strip()
        self._own_address = own_address

    def bind_own_address(self, resolve: Callable[[], str | None]) -> None:
        self._own_address = resolve

    @property
    def active(self) -> bool:
        return self._allowlist is not None

    def require_emails(self, addresses: Sequence[str]) -> None:
        if self._allowlist is None:
            return
        own = self._resolve_own_address()
        blocked = [item for item in addresses if not self._allowlist.allows_email(item, own)]
        if blocked:
            raise RecipientNotAllowedError(self._refusal(blocked, self._unresolved(own)))

    def require_thread(self, thread_id: str) -> None:
        if self._allowlist is None:
            return
        if not self._allowlist.allows_thread(thread_id, self._self_thread):
            raise RecipientNotAllowedError(self._refusal([f"{TEAMS_PREFIX}{thread_id}"]))

    def describe(self) -> list[str] | None:
        return None if self._allowlist is None else list(self._allowlist.entries())

    def _resolve_own_address(self) -> str:
        if self._allowlist is None or not self._allowlist.outlook_self:
            return ""
        try:
            found = self._own_address() if self._own_address is not None else None
        except OfficeError:
            return ""
        return normalize_email(found) if found and is_email(found) else ""

    def _unresolved(self, own_address: str) -> str:
        wanted = self._allowlist is not None and self._allowlist.outlook_self
        return OWN_ADDRESS_UNKNOWN if wanted and not own_address else ""

    def _refusal(self, blocked: Sequence[str], reason: str = "") -> str:
        allowed = ", ".join(self.describe() or [])
        return (
            f"Not sent: {', '.join(blocked)} not allowed by {ALLOWLIST_VARIABLE} "
            f"(allowed: {allowed}).{reason} Nothing was sent."
        )
