from __future__ import annotations

from collections.abc import Callable
from contextlib import suppress
from datetime import UTC, datetime
from importlib import import_module

from office_mcp.features.outlook.compose.activation import activate
from office_mcp.features.outlook.compose.gateway import ComposeSurface
from office_mcp.features.outlook.compose.schedule import names_day, notice_time
from office_mcp.features.outlook.compose.surface import SurfaceFinder
from office_mcp.features.outlook.gateway import OutlookGateway
from office_mcp.shared.ax import MENU_OPEN_CODES, AxApp, as_sequence
from office_mcp.shared.errors import ActionNotVerifiedError, ComposeError
from office_mcp.shared.menus import MenuBar
from office_mcp.shared.tree import element_label, find, find_all
from office_mcp.shared.waiting import Waiter

SCHEDULE_MENU = ("Draft", "Schedule Send")
TIME_ROLE = "AXDateTimeArea"
TIME_TITLE = "Send time"
SELECTED_DAY = "Selected, "
CONFIRM = "OK"
CANCEL = "Cancel"
TODAY = "Today"
INFO_BAR = "InfoBarContainer"
CANCEL_SEND = "Cancel Send"
CANCEL_QUESTION = "sure you want to cancel"
YES = "Yes"
NO = "No"
DIALOG_DEPTH = 5
BAR_DEPTH = 12
HEAVY_ROLES = frozenset({"AXTable", "AXOutline", "AXWebArea"})
OPEN_SECONDS = 6.0
STEP_SECONDS = 4.0


class AxSchedule:
    def __init__(
        self,
        app: AxApp,
        menus: MenuBar,
        outlook: OutlookGateway,
        waiter: Waiter,
        to_date: Callable[[datetime], object],
    ) -> None:
        self._app = app
        self._finder = SurfaceFinder(app)
        self._menus = menus
        self._outlook = outlook
        self._waiter = waiter
        self._to_date = to_date

    def prepare(self, surface: ComposeSurface, when: datetime) -> object:
        if self._dialog(surface) is not None:
            raise ComposeError("Outlook already shows its Schedule Send dialog")
        activate(self._app, self._finder, surface)
        self._menus.press(SCHEDULE_MENU)
        dialog = self._waiter.require(
            lambda: self._dialog(surface),
            lambda: ComposeError("Outlook did not open its Schedule Send dialog"),
            OPEN_SECONDS,
        )
        local = when.astimezone()
        if not self._shows_day(dialog, local):
            self._press(dialog, TODAY)
        self._waiter.require(
            lambda: self._shows_day(dialog, local),
            lambda: ComposeError(
                f"the Schedule Send dialog does not offer {local:%Y-%m-%d}, so nothing was "
                f"scheduled (it shows {self._selected_day(dialog)[:80]!r})"
            ),
            STEP_SECONDS,
        )
        self._app.set_attribute(self._time_area(dialog), "AXValue", self._to_date(when))
        self._waiter.require(
            lambda: self._shows_day(dialog, local) and self._shown_time(dialog) == when,
            lambda: ComposeError(
                "the Schedule Send dialog did not take the wanted time, so nothing was scheduled"
            ),
            STEP_SECONDS,
        )
        return dialog

    def confirm(self, dialog: object) -> None:
        self._press(dialog, CONFIRM)
        self._waiter.until(lambda: self._app.attribute(dialog, "AXRole") is None, STEP_SECONDS)

    def is_open(self, surface: ComposeSurface) -> bool:
        return self._dialog(surface) is not None

    def cancel(self, surface: ComposeSurface) -> None:
        dialog = self._dialog(surface)
        if dialog is None:
            return
        self._press(dialog, CANCEL)
        self._waiter.until(lambda: self._dialog(surface) is None, STEP_SECONDS)

    def scheduled_notice(self) -> str:
        texts = (
            self._app.text(element, "AXValue")
            for element in self._bar_elements(lambda e: self._role(e) == "AXStaticText")
        )
        return next((text for text in texts if notice_time(text) is not None), "")

    def cancel_send(self) -> None:
        buttons = self._bar_elements(lambda e: self._is_button(e, CANCEL_SEND))
        if len(buttons) != 1:
            raise ActionNotVerifiedError("the mail shows no Cancel Send button")
        self._app.perform(buttons[0], "AXPress", CANCEL_SEND, tolerate=MENU_OPEN_CODES)
        question = self._waiter.require(
            self._cancel_question,
            lambda: ActionNotVerifiedError("Outlook did not ask to confirm Cancel Send"),
            STEP_SECONDS,
        )
        self._press(question, YES)
        self._waiter.require(
            lambda: not self.scheduled_notice() and self._cancel_question() is None,
            lambda: ActionNotVerifiedError("the mail still shows as scheduled after Cancel Send"),
            OPEN_SECONDS,
        )

    def _cancel_question(self) -> object | None:
        for sheet in self._sheets(self._main()):
            texts = find_all(
                self._app, sheet, lambda e: self._role(e) == "AXStaticText", DIALOG_DEPTH
            )
            shown = " ".join(self._app.text(text, "AXValue") for text in texts)
            if CANCEL_QUESTION in shown and self._button(sheet, YES) and self._button(sheet, NO):
                return sheet
        return None

    def _bar_elements(self, matches: Callable[[object], bool]) -> list[object]:
        bar = find(
            self._app,
            self._main(),
            lambda element: self._app.text(element, "AXIdentifier") == INFO_BAR,
            BAR_DEPTH,
            prune=lambda element: self._role(element) in HEAVY_ROLES,
        )
        return find_all(self._app, bar, matches, DIALOG_DEPTH) if bar is not None else []

    def _dialog(self, surface: ComposeSurface) -> object | None:
        return next(
            (
                sheet
                for sheet in self._sheets(surface.window)
                if self._find_time_area(sheet) is not None
            ),
            None,
        )

    def _sheets(self, window: object) -> list[object]:
        return [
            child
            for child in as_sequence(self._app.attribute(window, "AXChildren"))
            if self._role(child) == "AXSheet"
        ]

    def _find_time_area(self, dialog: object) -> object | None:
        return find(
            self._app,
            dialog,
            lambda element: (
                self._role(element) == TIME_ROLE
                and self._app.text(element, "AXTitle") == TIME_TITLE
            ),
            DIALOG_DEPTH,
        )

    def _time_area(self, dialog: object) -> object:
        area = self._find_time_area(dialog)
        if area is None:
            raise ComposeError("the Schedule Send dialog has no time field")
        return area

    def _shown_time(self, dialog: object) -> datetime | None:
        value = self._app.attribute(self._time_area(dialog), "AXValue")
        seconds = getattr(value, "timeIntervalSince1970", None)
        if not callable(seconds):
            return None
        with suppress(TypeError, ValueError, OSError):
            return datetime.fromtimestamp(round(float(seconds())), UTC)
        return None

    def _selected_day(self, dialog: object) -> str:
        found = find(
            self._app,
            dialog,
            lambda element: self._app.text(element, "AXDescription").startswith(SELECTED_DAY),
            DIALOG_DEPTH,
        )
        return self._app.text(found, "AXDescription") if found is not None else ""

    def _shows_day(self, dialog: object, local: datetime) -> bool:
        return names_day(self._selected_day(dialog), local)

    def _button(self, root: object, label: str) -> object | None:
        return find(self._app, root, lambda e: self._is_button(e, label), DIALOG_DEPTH)

    def _is_button(self, element: object, label: str) -> bool:
        return self._role(element) == "AXButton" and element_label(self._app, element) == label

    def _press(self, root: object, label: str) -> None:
        button = self._button(root, label)
        if button is None:
            raise ComposeError(f"Outlook's dialog has no {label!r} button")
        self._app.perform(button, "AXPress", label, tolerate=MENU_OPEN_CODES)

    def _main(self) -> object:
        return self._outlook.main_probe().handle

    def _role(self, element: object) -> str:
        return self._app.text(element, "AXRole")


def foundation_date(when: datetime) -> object:
    return import_module("Foundation").NSDate.dateWithTimeIntervalSince1970_(when.timestamp())
