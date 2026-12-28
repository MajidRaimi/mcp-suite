from __future__ import annotations

from collections.abc import Callable
from typing import TYPE_CHECKING

from office_mcp.shared.errors import OfficeError

if TYPE_CHECKING:
    from office_mcp.features.outlook.gateway import OutlookGateway


def owner_address(configured: str | None, gateway: OutlookGateway) -> Callable[[], str | None]:
    def address() -> str | None:
        if configured:
            return configured
        try:
            return gateway.account()
        except OfficeError:
            return None

    return address
