from __future__ import annotations

import time

from office_mcp.features.outlook.compose.attach_panel import AxAttachments
from office_mcp.features.outlook.compose.attachments import UploadFolder
from office_mcp.features.outlook.compose.ax import AxCompose
from office_mcp.features.outlook.compose.deps import ComposeDeps
from office_mcp.features.outlook.compose.guard import SendGuard
from office_mcp.features.outlook.compose.labels import LabelBook
from office_mcp.features.outlook.compose.options_ax import AxMailOptions
from office_mcp.features.outlook.compose.schedule_ax import AxSchedule, foundation_date
from office_mcp.features.outlook.compose.service import ComposeService
from office_mcp.features.outlook.conversation import ConversationReader
from office_mcp.features.outlook.driver import OutlookDriver
from office_mcp.features.outlook.owner_address import owner_address
from office_mcp.shared.drafts import TextGuard
from office_mcp.shared.runtime import Runtime

LABELS_FILE = "sensitivity-labels.json"


def build_compose(
    runtime: Runtime, outlook: OutlookDriver, reader: ConversationReader, guard: TextGuard
) -> ComposeService:
    gateway = AxCompose(
        outlook.app,
        outlook.windows,
        outlook.menus,
        outlook.popups,
        outlook.text,
        outlook.gateway,
        outlook.waiter,
    )
    return ComposeService(
        ComposeDeps(
            gateway=gateway,
            options=AxMailOptions(outlook.app, outlook.menus, gateway, outlook.waiter),
            attachments=AxAttachments(outlook.app, outlook.menus, outlook.popups, outlook.waiter),
            schedule=AxSchedule(
                outlook.app, outlook.menus, outlook.gateway, outlook.waiter, foundation_date
            ),
            uploads=UploadFolder(runtime.settings.upload_dir),
            rows=outlook.rows,
            scope=outlook.scope,
            reader=reader,
            guard=guard,
            recipients=runtime.recipients,
            sends=SendGuard(time.monotonic),
            waiter=outlook.waiter,
            now=runtime.now,
            owner_email=owner_address(runtime.settings.owner_email, outlook.gateway),
            notices=outlook.notices,
            labels=LabelBook(runtime.settings.lock_file.with_name(LABELS_FILE)),
            default_label=runtime.settings.default_sensitivity,
        )
    )
