from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass
from datetime import datetime, timedelta, tzinfo
from enum import StrEnum

from office_mcp.features.outlook.settings.preferences import PreferenceChanger
from office_mcp.shared.drafts import Channel, Draft, TextGuard
from office_mcp.shared.errors import SendRefusedError, TargetError
from office_mcp.shared.focus import FocusOutcome
from office_mcp.shared.recipients import RecipientGuard
from office_mcp.shared.results import ChangeResult, ChangeStatus

MAX_DAYS = 90
ACTION = "turn on"
TARGET = "automatic replies"
DRY_RUN = "dry run: the texts and times were checked; Outlook was not opened and nothing changed"
ALLOWLIST_ACTIVE = (
    "automatic replies answer anyone who writes, so they cannot be turned on while this server may "
    "only send to a list of addresses; nothing changed"
)
NOT_PROVEN = (
    "turning automatic replies on is not available: it is not known whether Outlook starts "
    "answering before the new text is in place. The owner can turn them on under Tools > Automatic "
    "Replies. Nothing changed"
)


class Audience(StrEnum):
    NONE = "none"
    CONTACTS = "contacts"
    EVERYONE = "everyone"


@dataclass(frozen=True)
class ReplyPlan:
    internal_text: str
    start: datetime
    end: datetime
    audience: Audience = Audience.NONE
    external_text: str = ""

    def to_record(self) -> dict[str, object]:
        return {
            "enabled": True,
            "internal_text": self.internal_text,
            "start": self.start.isoformat(),
            "end": self.end.isoformat(),
            "external_audience": self.audience.value,
            "external_text": self.external_text or None,
        }


def parse_time(name: str, text: str, zone: tzinfo) -> datetime:
    try:
        moment = datetime.fromisoformat(text.strip())
    except ValueError as error:
        raise TargetError(f"{name} must be a date and time such as 2026-11-15T14:30") from error
    return moment.replace(tzinfo=zone) if moment.tzinfo is None else moment.astimezone(zone)


def reply_plan(
    now: datetime,
    zone: tzinfo,
    internal_text: str | None,
    end: str | None,
    start: str | None = None,
    external_audience: str = "none",
    external_text: str | None = None,
) -> ReplyPlan:
    if not (internal_text or "").strip() or end is None:
        raise TargetError("turning automatic replies on needs internal_text and end")
    audience = Audience(external_audience)
    outside = (external_text or "").strip()
    if (audience is Audience.NONE) is bool(outside):
        raise TargetError(
            "external_text and an external_audience of contacts or everyone belong together"
        )
    first = now.astimezone(zone) if start is None else parse_time("start", start, zone)
    last = parse_time("end", end, zone)
    if last <= max(first, now.astimezone(zone)):
        raise TargetError("end must be after start and in the future")
    if last - now.astimezone(zone) > timedelta(days=MAX_DAYS):
        raise TargetError(f"end may be at most {MAX_DAYS} days away")
    return ReplyPlan((internal_text or "").strip(), first, last, audience, outside)


class AutoReplies:
    def __init__(
        self,
        preferences: PreferenceChanger,
        recipients: RecipientGuard,
        guard: TextGuard,
        now: Callable[[], datetime],
        zone: tzinfo,
    ) -> None:
        self._preferences = preferences
        self._recipients = recipients
        self._guard = guard
        self.now = now
        self.zone = zone

    def turn_off(self, dry_run: bool) -> ChangeResult:
        if dry_run:
            return self._dry_run("turn off", {"enabled": False})
        return self._preferences.stop_replies()

    def turn_on(self, plan: ReplyPlan, dry_run: bool) -> ChangeResult:
        for text in filter(None, (plan.internal_text, plan.external_text)):
            self._guard.require_clean(Draft(Channel.EMAIL, text, TARGET))
        if dry_run:
            return self._dry_run(ACTION, plan.to_record())
        raise SendRefusedError(ALLOWLIST_ACTIVE if self._recipients.active else NOT_PROVEN)

    @staticmethod
    def _dry_run(action: str, wanted: dict[str, object]) -> ChangeResult:
        return ChangeResult(
            action,
            TARGET,
            None,
            wanted,
            ChangeStatus.DRY_RUN,
            (DRY_RUN,),
            FocusOutcome.NOT_NEEDED,
        )
