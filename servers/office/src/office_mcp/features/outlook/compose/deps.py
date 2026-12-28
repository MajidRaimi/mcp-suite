from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass, field
from datetime import datetime

from office_mcp.features.outlook.compose.attachments import AttachmentGateway, UploadFolder
from office_mcp.features.outlook.compose.gateway import ComposeGateway
from office_mcp.features.outlook.compose.guard import SendGuard
from office_mcp.features.outlook.compose.labels import LabelBook
from office_mcp.features.outlook.compose.options import OptionsGateway
from office_mcp.features.outlook.compose.schedule import ScheduleGateway
from office_mcp.features.outlook.compose.sensitivity import LabelPath
from office_mcp.features.outlook.compose.untitled import SignatureCards
from office_mcp.features.outlook.conversation import ConversationReader
from office_mcp.features.outlook.notices import Notices
from office_mcp.features.outlook.rows import RowFinder
from office_mcp.shared.drafts import TextGuard
from office_mcp.shared.recipients import RecipientGuard
from office_mcp.shared.scope import ScopeFactory
from office_mcp.shared.waiting import Waiter


@dataclass(frozen=True)
class ComposeDeps:
    gateway: ComposeGateway
    options: OptionsGateway
    attachments: AttachmentGateway
    schedule: ScheduleGateway
    uploads: UploadFolder
    rows: RowFinder
    scope: ScopeFactory
    reader: ConversationReader
    guard: TextGuard
    recipients: RecipientGuard
    sends: SendGuard
    waiter: Waiter
    now: Callable[[], datetime]
    owner_email: Callable[[], str | None]
    notices: Notices = field(default_factory=Notices)
    labels: LabelBook = field(default_factory=LabelBook)
    default_label: LabelPath = ()
    cards: SignatureCards = field(default_factory=SignatureCards)
