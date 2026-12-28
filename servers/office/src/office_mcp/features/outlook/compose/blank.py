from __future__ import annotations

from office_mcp.features.outlook.compose.gateway import (
    ComposeGateway,
    ComposeSurface,
    RecipientField,
)
from office_mcp.features.outlook.compose.recipients import is_blank
from office_mcp.features.outlook.compose.verify import body_is_free
from office_mcp.shared.errors import OfficeError


def is_blank_mail(gateway: ComposeGateway, surface: ComposeSurface) -> bool:
    try:
        if not gateway.is_loaded(surface) or not body_is_free(gateway.body(surface)):
            return False
        if gateway.subject(surface).strip():
            return False
        return all(is_blank(gateway.recipients(surface, field)) for field in RecipientField)
    except OfficeError:
        return False
