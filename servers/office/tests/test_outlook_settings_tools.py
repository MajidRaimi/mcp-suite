from __future__ import annotations

from datetime import UTC
from typing import get_args

import pytest
from fakes.clock import FakeClock
from fakes.drivers import FAKE_NOW
from fakes.guard import RecordingGuard
from fakes.lock import MemoryUiLock
from fakes.p12_settings import FakeSettings, settings_desk
from mcp.server.mcpserver.exceptions import ToolError

from office_mcp.features.outlook.settings.factory import OutlookSettings
from office_mcp.features.outlook.settings.pages import Section
from office_mcp.features.outlook.settings.preferences import PreferenceChanger, Setting
from office_mcp.features.outlook.settings.replies import AutoReplies
from office_mcp.features.outlook.settings.rule_writer import RuleWriter
from office_mcp.features.outlook.settings.senders import SenderLists
from office_mcp.features.outlook.settings.service import SettingsReader
from office_mcp.features.outlook.settings.tools import (
    OutlookSettingsTools,
    SectionName,
    SettingName,
)
from office_mcp.shared.owner import Owner
from office_mcp.shared.recipients import RecipientGuard
from office_mcp.shared.registry import Effect, Stability, ToolGroup
from office_mcp.shared.runner import Lazy, Runner


def tools_for(fake: FakeSettings) -> OutlookSettingsTools:
    desk = settings_desk(fake)
    reader = SettingsReader(desk)
    preferences = PreferenceChanger(desk)
    built = OutlookSettings(
        reader,
        preferences,
        AutoReplies(
            preferences,
            RecipientGuard(None, "48:notes"),
            RecordingGuard(),
            lambda: FAKE_NOW,
            UTC,
        ),
        SenderLists(desk, reader, lambda: "alex@example.com"),
        RuleWriter(desk),
    )
    runner = Runner(MemoryUiLock(), FakeClock(), lock_timeout=20, stale_after=10)
    return OutlookSettingsTools(runner, Lazy(lambda: built), Owner("Alex Example"))


def test_specs_are_experimental_and_grouped() -> None:
    specs = {spec.name: spec for spec in tools_for(FakeSettings()).specs()}

    assert {name: (spec.group, spec.effect) for name, spec in specs.items()} == {
        "outlook_settings": (ToolGroup.READ, Effect.READS),
        "outlook_auto_reply_set": (ToolGroup.SEND, Effect.SENDS),
        "outlook_rule_set": (ToolGroup.ORGANIZE, Effect.CHANGES_SETTINGS),
        "outlook_sender_list": (ToolGroup.ORGANIZE, Effect.CHANGES_SETTINGS),
        "outlook_setting_set": (ToolGroup.ORGANIZE, Effect.CHANGES_SETTINGS),
    }
    assert {spec.stability for spec in specs.values()} == {Stability.EXPERIMENTAL}


def test_descriptions_warn_and_hold_no_dashes() -> None:
    for spec in tools_for(FakeSettings()).specs():
        assert not {"\u2013", "\u2014"} & set(spec.description)
        assert spec.effect is Effect.READS or "only when the owner asked" in spec.description


def test_the_offered_names_match_the_code() -> None:
    assert set(get_args(SectionName)) == {section.value for section in Section}
    assert set(get_args(SettingName)) == {setting.value for setting in Setting}


def test_the_tools_return_records() -> None:
    fake = FakeSettings()
    tools = tools_for(fake)

    assert tools.outlook_settings("junk")["section"] == "junk"
    assert tools.outlook_setting_set("new_mail_sound", True)["status"] == "changed"
    assert tools.outlook_sender_list("new@example.net")["status"] == "changed"
    assert tools.outlook_auto_reply_set(False)["status"] == "changed"
    dry = tools.outlook_auto_reply_set(True, "Away.", "2026-10-25", dry_run=True)
    assert dry["status"] == "dry_run"


def test_a_rule_call_makes_exactly_one_change() -> None:
    tools = tools_for(FakeSettings())

    with pytest.raises(ToolError, match="exactly one"):
        tools.outlook_rule_set("Reports")
    with pytest.raises(ToolError, match="exactly one"):
        tools.outlook_rule_set("Reports", enabled=False, position="top")
    assert tools.outlook_rule_set("Reports", enabled=False)["status"] == "changed"
    assert tools.outlook_rule_set("Quiet", position="top")["status"] == "changed"
    created = tools.outlook_rule_set(
        "Office check", {"subject_includes": "status"}, {"move_to": "Archive"}, dry_run=True
    )
    assert created["status"] == "dry_run"
