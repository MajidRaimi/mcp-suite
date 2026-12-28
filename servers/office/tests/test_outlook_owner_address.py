from __future__ import annotations

from fakes.outlook_gateway import FakeOutlookGateway

from office_mcp.features.outlook.owner_address import owner_address
from office_mcp.shared.errors import ElementNotFoundError


class NoWindow(FakeOutlookGateway):
    def account(self) -> str | None:
        raise ElementNotFoundError("the main Outlook mail window is not open")


def test_the_configured_address_wins_over_the_screen() -> None:
    assert owner_address("alex@example.com", FakeOutlookGateway())() == "alex@example.com"


def test_the_address_comes_from_outlook_and_is_unknown_without_a_window() -> None:
    assert owner_address(None, FakeOutlookGateway())() == "jane@example.com"
    assert owner_address(None, NoWindow())() is None
