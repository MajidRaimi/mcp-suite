from __future__ import annotations

from collections.abc import Callable
from dataclasses import replace

from office_mcp.features.outlook.settings.changes import Change, Facts, PageChanger
from office_mcp.features.outlook.settings.errors import RuleRefusedError
from office_mcp.features.outlook.settings.pages import Page
from office_mcp.features.outlook.settings.rule_editor import RuleEditor
from office_mcp.features.outlook.settings.rule_plan import Position, RulePlan, same_name
from office_mcp.features.outlook.settings.rules import (
    DANGER,
    MORE_ACTIONS,
    SENTENCE,
    Rule,
    rule_switch,
    rules_area,
    web_button,
)
from office_mcp.features.outlook.settings.service import SettingsDesk
from office_mcp.shared.errors import ActionNotVerifiedError, OfficeError, TargetNotFoundError
from office_mcp.shared.node import Node
from office_mcp.shared.results import ChangeResult, ChangeStatus

CHECK_RULES = (
    "The rule may have been saved. Check outlook_settings with section rules before trying again."
)
DRY_CREATE = "dry run: the rule was filled in, read back and discarded; nothing was saved"
DRY_CHANGE = "dry run: the rule was read and nothing was pressed"
NO_DELETE = "this server cannot delete a rule; switch it off with enabled=false"
MARKS_READ = "mark the message as read"
STOPS = "stop processing more rules"
MENU_POSITIONS = {Position.TOP: "Move to top", Position.BOTTOM: "Move to bottom"}
STEP_POSITIONS = {Position.UP: "Move rule up: ", Position.DOWN: "Move rule down: "}


class RuleWriter:
    def __init__(self, desk: SettingsDesk) -> None:
        self._desk = desk
        self._changer = PageChanger(desk)
        self._saved: Rule | None = None

    def create(self, plan: RulePlan, dry_run: bool) -> ChangeResult:
        change = Change(
            "create rule", plan.name, Page.RULES, plan.to_record(), CHECK_RULES, (NO_DELETE,)
        )
        if dry_run:
            with self._desk.session(), self._desk.shown(Page.RULES):
                self._require_new(plan.name)
                self._filled(plan).discard()
            return change.result(ChangeStatus.DRY_RUN, None, plan.to_record(), (DRY_CREATE,))
        result = self._changer.apply(
            change, lambda: self._created(plan), lambda mark: self._save(plan, mark)
        )
        saved = self._saved
        if saved is None or result.status is not ChangeStatus.CHANGED:
            return result
        return replace(result, after=saved.to_record())

    def switch(self, name: str, enabled: bool, dry_run: bool) -> ChangeResult:
        change = Change(
            "switch rule", name, Page.RULES, {"enabled": enabled}, CHECK_RULES, (NO_DELETE,)
        )
        return self._change(
            change,
            lambda: self._switched(name, enabled),
            lambda mark: self._flip(name, enabled, mark),
            dry_run,
        )

    def move(self, name: str, position: Position, dry_run: bool) -> ChangeResult:
        with self._desk.session(), self._desk.shown(Page.RULES):
            rules = self._desk.rules()
            rule = self._only(rules, name)
            require_harmless(rule)
        wanted = new_position(rule.position, len(rules), position)
        change = Change("move rule", name, Page.RULES, {"position": wanted}, CHECK_RULES)
        return self._change(
            change,
            lambda: {"position": self._rule(name).position},
            lambda mark: self._shift(name, position, mark),
            dry_run,
        )

    def _change(
        self,
        change: Change,
        read: Callable[[], Facts],
        act: Callable[[Callable[[], None]], None],
        dry_run: bool,
    ) -> ChangeResult:
        if not dry_run:
            return self._changer.apply(change, read, act)
        with self._desk.session(), self._desk.shown(Page.RULES):
            before = read()
        return change.result(ChangeStatus.DRY_RUN, before, change.wanted, (DRY_CHANGE,))

    def _created(self, plan: RulePlan) -> Facts:
        found = [rule for rule in self._desk.rules() if same_name(rule.name, plan.name)]
        self._saved = found[0] if len(found) == 1 else None
        if not found:
            return {}
        rule = found[0]
        return plan.to_record() if len(found) == 1 and holds(rule, plan) else rule.to_record()

    def _require_new(self, name: str) -> None:
        if any(same_name(rule.name, name) for rule in self._desk.rules()):
            raise RuleRefusedError(f"a rule named {name!r} already exists; nothing was saved")

    def _save(self, plan: RulePlan, mark: Callable[[], None]) -> None:
        self._require_new(plan.name)
        editor = self._filled(plan)
        mark()
        editor.save()

    def _filled(self, plan: RulePlan) -> RuleEditor:
        editor = RuleEditor(self._desk)
        try:
            editor.fill(plan)
        except OfficeError:
            editor.abandon()
            raise
        return editor

    def _rule(self, name: str) -> Rule:
        return self._only(self._desk.rules(), name)

    @staticmethod
    def _only(rules: tuple[Rule, ...], name: str) -> Rule:
        found = [rule for rule in rules if same_name(rule.name, name)]
        if len(found) != 1:
            reason = "no rule has" if not found else "several rules have"
            raise TargetNotFoundError(f"{reason} the name {name!r}; see outlook_settings")
        return found[0]

    def _switched(self, name: str, enabled: bool) -> Facts:
        rule = self._rule(name)
        if enabled:
            require_harmless(rule)
        return {"enabled": rule.enabled}

    def _flip(self, name: str, enabled: bool, mark: Callable[[], None]) -> None:
        rule = self._rule(name)
        button = rule_switch(rule.block)
        if button is None or rule.enabled == enabled:
            raise ActionNotVerifiedError("the switch of the rule was not found; nothing changed")
        mark()
        self._desk.gateway.press(button)
        self._await(lambda: self._rule(name).enabled == enabled)

    def _shift(self, name: str, position: Position, mark: Callable[[], None]) -> None:
        rule = self._rule(name)
        require_harmless(rule)
        item = MENU_POSITIONS.get(position)
        button = (
            web_button(rule.block, f"{STEP_POSITIONS[position]}{rule.name}")
            if item is None
            else self._menu_item(rule, item)
        )
        if button is None or button.enabled is False:
            raise ActionNotVerifiedError("Outlook does not offer this move; nothing changed")
        mark()
        self._desk.gateway.press(button)
        self._await(lambda: self._rule(name).position != rule.position)

    def _menu_item(self, rule: Rule, title: str) -> Node | None:
        more = rule.block.find(
            lambda node: node.role == "AXPopUpButton" and node.title == MORE_ACTIONS
        )
        if more is None:
            return None
        self._desk.gateway.press(more)
        return self._desk.load(
            Page.RULES,
            lambda content: (rules_area(content) or content).find(
                lambda node: node.role == "AXMenuItem" and node.title == title
            ),
        )

    def _await(self, done: Callable[[], bool]) -> None:
        self._desk.gateway.require(
            lambda: done() or None,
            lambda: ActionNotVerifiedError("the rule did not change on the page"),
            5.0,
        )


def require_harmless(rule: Rule) -> None:
    if rule.problem:
        raise RuleRefusedError(
            f"the rule {rule.name!r} is not switched on or moved, because {rule.problem}"
        )


def new_position(current: int, total: int, position: Position) -> int:
    match position:
        case Position.TOP:
            return 1
        case Position.BOTTOM:
            return total
        case Position.UP:
            return max(1, current - 1)
        case Position.DOWN:
            return min(total, current + 1)


def holds(rule: Rule, plan: RulePlan) -> bool:
    sentence = rule.sentence
    parts = [f"'{words}'" for words in plan.words]
    if plan.folder:
        parts.append(f"move the message to folder '{plan.folder}'")
    without_words = sentence
    for part in parts:
        without_words = without_words.replace(part, "''")
    return (
        rule.enabled
        and all(part in sentence for part in parts)
        and (MARKS_READ in sentence) == plan.mark_read
        and (STOPS in sentence) == plan.stop_processing
        and SENTENCE.fullmatch(sentence) is not None
        and DANGER.search(without_words) is None
    )
