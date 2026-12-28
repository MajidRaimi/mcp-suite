from __future__ import annotations

from office_mcp.shared.errors import OfficeError

ALREADY_OPEN = (
    "the Outlook settings window is already open. Close the Outlook settings window first, then "
    "try again"
)


class SettingsWindowOpenError(OfficeError):
    pass


class PageNotLoadedError(OfficeError):
    pass


class RuleRefusedError(OfficeError):
    pass


class SettingRefusedError(OfficeError):
    pass


def not_loaded(page: str, detail: str = "") -> PageNotLoadedError:
    reason = f": {detail}" if detail else ""
    return PageNotLoadedError(f"Outlook did not load this page ({page}){reason}")
