from __future__ import annotations

from collections.abc import Callable

from office_mcp.features.outlook.gateway import OutlookGateway
from office_mcp.features.outlook.window import OutlookMode, OutlookModule
from office_mcp.shared.errors import OfficeError, error_text


def reach_mail_baseline(gateway: OutlookGateway) -> tuple[str, ...]:
    if owner_is_searching(gateway):
        return attempt(gateway.dismiss_known_popovers)
    return attempt(
        gateway.dismiss_known_popovers,
        gateway.close_search_suggestions,
        lambda: leave_search(gateway),
        lambda: leave_other_modules(gateway),
    )


def owner_is_searching(gateway: OutlookGateway) -> bool:
    if not (gateway.frontmost() and gateway.search_focused()):
        return False
    return bool(gateway.typed_query().strip()) or gateway.mode() is OutlookMode.SEARCH


def leave_search(gateway: OutlookGateway) -> None:
    if gateway.mode() is OutlookMode.SEARCH:
        gateway.cancel_search()
    if gateway.typed_query():
        gateway.type_query("")


def leave_other_modules(gateway: OutlookGateway) -> None:
    if gateway.mode() is OutlookMode.OTHER:
        gateway.show_module(OutlookModule.MAIL)


def attempt(*steps: Callable[[], object]) -> tuple[str, ...]:
    failures: list[str] = []
    for step in steps:
        try:
            step()
        except OfficeError as error:
            failures.append(f"Outlook was not tidied up before this call: {error_text(error)}")
    return tuple(failures)
