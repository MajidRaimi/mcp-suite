from __future__ import annotations

import re
from collections.abc import Callable
from dataclasses import dataclass
from enum import StrEnum

from office_mcp.features.outlook.settings.changes import Change, Facts, PageChanger
from office_mcp.features.outlook.settings.errors import SettingRefusedError
from office_mcp.features.outlook.settings.pages import (
    NEW_MESSAGE_ALERT,
    NEW_MESSAGE_SOUND,
    REMINDER_TIME,
    SEND_REPLIES,
    Control,
    Kind,
    Page,
)
from office_mcp.features.outlook.settings.service import SettingsDesk
from office_mcp.features.outlook.settings.values import find_control, read_control
from office_mcp.shared.errors import ActionNotVerifiedError
from office_mcp.shared.node import Node
from office_mcp.shared.results import ChangeResult

DURATION = re.compile(r"(?P<count>\d+) (?P<unit>minute|hour|day|week)s?", re.IGNORECASE)
UNIT_MINUTES = {"minute": 1, "hour": 60, "day": 1440, "week": 10080}
TAKE_SECONDS = 3.0
CHECK_SETTINGS = "The setting may have changed. Check it with outlook_settings."
CHECK_REPLIES = (
    "Automatic replies may be ON. Open Tools > Automatic Replies in Outlook and check now."
)


class Setting(StrEnum):
    REMINDER = "default_reminder_minutes"
    ALERTS = "desktop_alerts"
    SOUND = "new_mail_sound"


@dataclass(frozen=True)
class Place:
    page: Page
    control: Control


PLACES = {
    Setting.REMINDER: Place(Page.VIEWING, Control(REMINDER_TIME, Kind.CHOICE)),
    Setting.ALERTS: Place(Page.NOTIFICATIONS, Control(NEW_MESSAGE_ALERT)),
    Setting.SOUND: Place(Page.NOTIFICATIONS, Control(NEW_MESSAGE_SOUND)),
}
REPLIES = Place(Page.AUTOMATIC_REPLIES, Control(SEND_REPLIES))


def minutes_of(label: str) -> int | None:
    match = DURATION.fullmatch(label.strip())
    return None if match is None else int(match["count"]) * UNIT_MINUTES[match["unit"].casefold()]


def setting_choice(name: str, value: bool | int) -> tuple[Setting, bool | int]:
    try:
        setting = Setting(name)
    except ValueError as error:
        choices = ", ".join(item.value for item in Setting)
        raise SettingRefusedError(f"only these settings can be changed here: {choices}") from error
    numeric = setting is Setting.REMINDER
    if numeric is isinstance(value, bool):
        wanted = "a number of minutes" if numeric else "true or false"
        raise SettingRefusedError(f"{setting.value} takes {wanted}")
    return setting, value


class PreferenceChanger:
    def __init__(self, desk: SettingsDesk) -> None:
        self._desk = desk
        self._changer = PageChanger(desk)

    def set(self, setting: Setting, value: bool | int) -> ChangeResult:
        place = PLACES[setting]
        change = Change("set", setting.value, place.page, {"value": value}, CHECK_SETTINGS)
        if setting is Setting.REMINDER:
            return self._changer.apply(
                change, lambda: self._minutes(place), lambda mark: self._choose(place, value, mark)
            )
        return self._flip(change, place)

    def stop_replies(self) -> ChangeResult:
        change = Change(
            "turn off", "automatic replies", REPLIES.page, {"value": False}, CHECK_REPLIES
        )
        return self._flip(change, REPLIES)

    def _flip(self, change: Change, place: Place) -> ChangeResult:
        return self._changer.apply(
            change, lambda: self._state(place), lambda mark: self._press(place, change.wanted, mark)
        )

    def _node(self, place: Place) -> Node:
        return self._desk.load(place.page, lambda content: find_control(content, place.control))

    def _state(self, place: Place) -> Facts:
        node = self._node(place)
        return {"value": read_control(node, place.control)}

    def _minutes(self, place: Place) -> Facts:
        shown = self._node(place).value
        minutes = minutes_of(shown)
        if minutes is None:
            raise ActionNotVerifiedError(f"the reminder time {shown!r} was not understood")
        return {"value": minutes}

    def _press(self, place: Place, wanted: Facts, mark: Callable[[], None]) -> None:
        if self._state(place) == wanted:
            return
        node = self._node(place)
        mark()
        self._desk.gateway.press(node)
        self._await(lambda: self._state(place) == wanted)

    def _choose(self, place: Place, value: bool | int, mark: Callable[[], None]) -> None:
        offered = self._desk.gateway.options(self._node(place))
        option = next((item for item in offered if minutes_of(item) == value), None)
        if option is None:
            minutes = (minutes_of(item) for item in offered)
            known = ", ".join(str(found) for found in minutes if found is not None)
            raise SettingRefusedError(f"Outlook offers only these minutes: {known}")
        node = self._node(place)
        mark()
        self._desk.gateway.choose(node, option)
        self._await(lambda: self._minutes(place) == {"value": value})

    def _await(self, done: Callable[[], bool]) -> None:
        self._desk.gateway.require(
            lambda: done() or None,
            lambda: ActionNotVerifiedError("the setting did not change on the page"),
            TAKE_SECONDS,
        )
