from __future__ import annotations

from typing import Any

from office_mcp.features.outlook.driver import OutlookDriver
from office_mcp.features.outlook.window import OutlookWindow, classify_window
from office_mcp.features.people.ax import EXPLORER, NO_EXPLORER
from office_mcp.shared.errors import OfficeError, error_text

OUTLOOK_FIRST = "People are read through Outlook, and Outlook is not running."
NO_MAIN_WINDOW = (
    "The main Outlook window is not open, so the Org Explorer button could not be checked. The "
    "next Outlook or people tool opens it."
)


def people_record(outlook: OutlookDriver) -> dict[str, Any]:
    if not (outlook.app.trusted() and outlook.app.running()):
        return record(None, OUTLOOK_FIRST)
    try:
        main = outlook.windows.first(classify_window, OutlookWindow.MAIN)
    except OfficeError as error:
        return record(None, error_text(error))
    if main is None:
        return record(None, NO_MAIN_WINDOW)
    return record(True) if EXPLORER in main.landmarks else record(False, NO_EXPLORER)


def record(ready: bool | None, *problems: str) -> dict[str, Any]:
    return {"people_ready": ready, "people_problems": list(problems)}
