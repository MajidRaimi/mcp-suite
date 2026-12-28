from __future__ import annotations

from dataclasses import dataclass, replace

from office_mcp.features.outlook.compose.delivery import Tracker
from office_mcp.features.outlook.compose.deps import ComposeDeps
from office_mcp.features.outlook.compose.gateway import ComposeSurface, RecipientField
from office_mcp.features.outlook.compose.recipients import token_addresses
from office_mcp.features.outlook.compose.schedule import notice_time
from office_mcp.features.outlook.drafts.models import DraftPage
from office_mcp.features.outlook.gateway import OutlookGateway
from office_mcp.features.outlook.models import Email, Person, Row
from office_mcp.features.outlook.reading import parse_email
from office_mcp.shared.errors import ActionNotVerifiedError, ComposeError

OPEN_SECONDS = 10.0
SETTLE_SECONDS = 4.0
KEY_LOST = (
    "the draft was read, but its row in Drafts changed and could not be found again; list Drafts "
    "for its new key"
)
NOT_SHOWN = "Outlook showed neither the draft nor its scheduled mail, so nothing was read"


@dataclass(frozen=True)
class Shown:
    surface: ComposeSurface | None = None
    notice: str = ""


class DraftReader:
    def __init__(self, deps: ComposeDeps, outlook: OutlookGateway, tracker: Tracker) -> None:
        self._deps = deps
        self._outlook = outlook
        self._tracker = tracker

    def read(self, row: Row) -> DraftPage:
        before = self._tracker.draft_keys()
        gateway = self._deps.gateway
        gateway.show_row(row.node)
        shown = self._deps.waiter.until(self._opened, OPEN_SECONDS)
        if shown is None:
            raise ComposeError(NOT_SHOWN)
        if not gateway.shows_row(row.node):
            raise ComposeError(NOT_SHOWN)
        if shown.surface is None:
            return self._scheduled(row, shown.notice)
        return self._draft(row, shown.surface, before)

    def _draft(self, row: Row, surface: ComposeSurface, before: frozenset[str]) -> DraftPage:
        page = self.page(surface, row.summary.key)
        found = self._tracker.leave_and_find(surface, before, row.summary.key)
        if found is None:
            raise ActionNotVerifiedError(KEY_LOST)
        return at_key(page, found.summary.key)

    def page(self, surface: ComposeSurface, key: str) -> DraftPage:
        gateway = self._deps.gateway
        fields = {
            field: token_addresses(field, gateway.recipients(surface, field))
            for field in RecipientField
        }
        return DraftPage(
            to=fields[RecipientField.TO],
            cc=fields[RecipientField.CC],
            bcc=fields[RecipientField.BCC],
            subject=gateway.subject(surface),
            body=self._steady_body(surface),
            attachments=self._deps.attachments.attached(surface),
            scheduled_for="",
            key=key,
        )

    def _steady_body(self, surface: ComposeSurface) -> str:
        gateway = self._deps.gateway
        seen = [gateway.body(surface)]

        def steady() -> bool:
            seen.append(gateway.body(surface))
            return seen[-1] == seen[-2]

        self._deps.waiter.sleep(self._deps.waiter.poll)
        self._deps.waiter.until(steady, SETTLE_SECONDS)
        return seen[-1]

    def _opened(self) -> Shown | None:
        notice = self._deps.schedule.scheduled_notice()
        if notice:
            return Shown(notice=notice)
        inline = (surface for surface in self._deps.gateway.surfaces() if surface.inline)
        return next(
            (Shown(surface) for surface in inline if self._deps.gateway.is_loaded(surface)), None
        )

    def _scheduled(self, row: Row, notice: str) -> DraftPage:
        pane = self._outlook.reading_pane()
        email = parse_email(pane) if pane is not None else None
        if email is None:
            raise ComposeError(NOT_SHOWN)
        when = notice_time(notice)
        return DraftPage(
            to=addresses(email, "to"),
            cc=addresses(email, "cc"),
            bcc=addresses(email, "bcc"),
            subject=email.subject,
            body=email.body,
            attachments=tuple(file.name for file in email.attachments),
            scheduled_for=when.isoformat(timespec="minutes") if when is not None else "",
            key=row.summary.key,
        )


def addresses(email: Email, field: str) -> tuple[str, ...]:
    people: list[Person] = email.recipients.get(field, [])
    return tuple(person.email or person.name for person in people)


def at_key(page: DraftPage, key: str) -> DraftPage:
    return replace(page, key=key)
