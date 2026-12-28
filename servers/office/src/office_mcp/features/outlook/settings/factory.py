from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass

from office_mcp.features.outlook.driver import OutlookDriver
from office_mcp.features.outlook.settings.ax import AxSettingsWindow
from office_mcp.features.outlook.settings.preferences import PreferenceChanger
from office_mcp.features.outlook.settings.replies import AutoReplies
from office_mcp.features.outlook.settings.rule_writer import RuleWriter
from office_mcp.features.outlook.settings.senders import SenderLists
from office_mcp.features.outlook.settings.service import SettingsDesk, SettingsReader
from office_mcp.shared.drafts import TextGuard
from office_mcp.shared.runtime import Runtime


@dataclass(frozen=True)
class OutlookSettings:
    reader: SettingsReader
    preferences: PreferenceChanger
    replies: AutoReplies
    senders: SenderLists
    rules: RuleWriter


def build_outlook_settings(
    runtime: Runtime,
    outlook: OutlookDriver,
    guard: TextGuard,
    own_address: Callable[[], str | None],
) -> OutlookSettings:
    desk = SettingsDesk(AxSettingsWindow(outlook), outlook.scope)
    reader = SettingsReader(desk)
    preferences = PreferenceChanger(desk)
    return OutlookSettings(
        reader=reader,
        preferences=preferences,
        replies=AutoReplies(
            preferences, runtime.recipients, guard, runtime.now, runtime.settings.zone.info
        ),
        senders=SenderLists(desk, reader, own_address),
        rules=RuleWriter(desk),
    )
