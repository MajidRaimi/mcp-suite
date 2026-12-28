from __future__ import annotations

from dataclasses import dataclass

from office_mcp.features.outlook.compose.service import ComposeService
from office_mcp.features.outlook.drafts.desk import DraftDesk
from office_mcp.features.outlook.drafts.reader import DraftReader
from office_mcp.features.outlook.drafts.sending import DraftSender
from office_mcp.features.outlook.drafts.writing import DraftWriter
from office_mcp.features.outlook.gateway import OutlookGateway


@dataclass(frozen=True)
class Drafts:
    reader: DraftReader
    writer: DraftWriter
    sender: DraftSender


def build_drafts(compose: ComposeService, outlook: OutlookGateway) -> Drafts:
    deps, planner, dispatcher = compose.deps, compose.planner, compose.dispatcher
    reader = DraftReader(deps, outlook, dispatcher.tracker)
    desk = DraftDesk(deps, dispatcher.tracker, reader)
    writer = DraftWriter(
        deps, planner, dispatcher.tracker, dispatcher.labels, dispatcher.writer, desk
    )
    return Drafts(reader, writer, DraftSender(deps, planner, dispatcher, desk))
