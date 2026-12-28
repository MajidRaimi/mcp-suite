from __future__ import annotations

from collections.abc import Callable
from typing import Annotated, Any, Literal

from pydantic import Field

from office_mcp.features.outlook.settings import descriptions as text
from office_mcp.features.outlook.settings.errors import RuleRefusedError
from office_mcp.features.outlook.settings.factory import OutlookSettings
from office_mcp.features.outlook.settings.pages import Section
from office_mcp.features.outlook.settings.preferences import setting_choice
from office_mcp.features.outlook.settings.replies import reply_plan
from office_mcp.features.outlook.settings.rule_plan import Position, rule_name, rule_plan
from office_mcp.features.outlook.settings.senders import SenderList
from office_mcp.shared.owner import Owner
from office_mcp.shared.registry import (
    EXPERIMENTAL_PREFIX,
    Effect,
    Stability,
    ToolGroup,
    ToolSpec,
)
from office_mcp.shared.results import ChangeResult
from office_mcp.shared.runner import SEND_BUDGET, Lazy, Runner

Record = dict[str, Any]
SectionName = Literal[
    "automatic_replies",
    "rules",
    "categories",
    "junk",
    "signatures",
    "notifications",
    "reading",
    "composing",
    "viewing",
    "work_schedule",
    "sync",
    "storage",
]
AudienceName = Literal["none", "contacts", "everyone"]
PositionName = Literal["top", "bottom", "up", "down"]
SettingName = Literal["default_reminder_minutes", "desktop_alerts", "new_mail_sound"]
ReplyText = Annotated[str | None, Field(max_length=5000)]
RuleName = Annotated[str, Field(min_length=1, max_length=120)]
Parts = dict[str, bool | str]
ONE_CHANGE = (
    "give conditions and actions to create a rule, or exactly one of enabled and position to "
    "change one"
)


class OutlookSettingsTools:
    def __init__(self, runner: Runner, settings: Lazy[OutlookSettings], owner: Owner) -> None:
        self._runner = runner
        self._settings = settings
        self._owner = owner

    def specs(self) -> list[ToolSpec]:
        owner = self._owner
        return [
            experimental(
                self.outlook_settings, text.outlook_settings(owner), ToolGroup.READ, Effect.READS
            ),
            experimental(
                self.outlook_auto_reply_set,
                text.outlook_auto_reply_set(owner),
                ToolGroup.SEND,
                Effect.SENDS,
            ),
            experimental(self.outlook_rule_set, text.outlook_rule_set(owner)),
            experimental(self.outlook_sender_list, text.outlook_sender_list(owner)),
            experimental(self.outlook_setting_set, text.outlook_setting_set(owner)),
        ]

    def outlook_settings(self, section: SectionName) -> Record:
        return self._runner.read(
            lambda _deadline: self._settings.get().reader.read(Section(section)).to_record()
        )

    def outlook_auto_reply_set(
        self,
        enabled: bool,
        internal_text: ReplyText = None,
        end: str | None = None,
        start: str | None = None,
        external_audience: AudienceName = "none",
        external_text: ReplyText = None,
        dry_run: bool = False,
    ) -> Record:
        def change(settings: OutlookSettings) -> ChangeResult:
            replies = settings.replies
            if not enabled:
                return replies.turn_off(dry_run)
            plan = reply_plan(
                replies.now(),
                replies.zone,
                internal_text,
                end,
                start,
                external_audience,
                external_text,
            )
            return replies.turn_on(plan, dry_run)

        return self._change(change)

    def outlook_rule_set(
        self,
        name: RuleName,
        conditions: Parts | None = None,
        actions: Parts | None = None,
        stop_processing: bool = True,
        enabled: bool | None = None,
        position: PositionName | None = None,
        dry_run: bool = False,
    ) -> Record:
        def change(settings: OutlookSettings) -> ChangeResult:
            rules = settings.rules
            creates = conditions is not None or actions is not None
            if [creates, enabled is not None, position is not None].count(True) != 1:
                raise RuleRefusedError(ONE_CHANGE)
            if enabled is not None:
                return rules.switch(rule_name(name), enabled, dry_run)
            if position is not None:
                return rules.move(rule_name(name), Position(position), dry_run)
            plan = rule_plan(name, conditions or {}, actions or {}, stop_processing)
            return rules.create(plan, dry_run)

        return self._change(change)

    def outlook_sender_list(
        self, address: str, list: Literal["blocked", "safe"] = "blocked", remove: bool = False
    ) -> Record:
        return self._change(
            lambda settings: settings.senders.set(address, SenderList(list), remove)
        )

    def outlook_setting_set(self, setting: SettingName, value: bool | int) -> Record:
        return self._change(
            lambda settings: settings.preferences.set(*setting_choice(setting, value))
        )

    def _change(self, change: Callable[[OutlookSettings], ChangeResult]) -> Record:
        return self._runner.write(
            lambda _deadline: change(self._settings.get()).to_record(), SEND_BUDGET
        )


def experimental(
    function: Callable[..., object],
    description: str,
    group: ToolGroup = ToolGroup.ORGANIZE,
    effect: Effect = Effect.CHANGES_SETTINGS,
) -> ToolSpec:
    return ToolSpec(
        name=function.__name__,
        function=function,
        description=EXPERIMENTAL_PREFIX + description,
        group=group,
        effect=effect,
        stability=Stability.EXPERIMENTAL,
    )
