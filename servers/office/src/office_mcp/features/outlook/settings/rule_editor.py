from __future__ import annotations

from collections.abc import Callable
from contextlib import suppress

from office_mcp.features.outlook.settings.pages import Page
from office_mcp.features.outlook.settings.rule_plan import (
    ACTION_OPTIONS,
    CONDITION_OPTIONS,
    RulePlan,
)
from office_mcp.features.outlook.settings.rules import ADD_RULE, rules_area, web_button
from office_mcp.features.outlook.settings.service import SettingsDesk
from office_mcp.features.outlook.settings.values import is_on
from office_mcp.shared.errors import ActionNotVerifiedError, OfficeError
from office_mcp.shared.node import Node

STEP_SECONDS = 6.0
CONDITIONS = "Select a conditional"
ACTIONS = "Select a action"
OPTION_ID = "fluent-option"
COMBO = "AXComboBox"
FIELD = "AXTextField"
FOLDER_MENU = "Select a folder"
OTHER_FOLDER = "Select a different folder"
MOVE_DIALOG = "Move items"
NAME_HINT = "Name your rule"
STOP = "Stop processing more rules"
RUN_NOW = "Run rule now"
CANCEL = "Cancel"
DISCARD = "Discard"
NOTHING_SAVED = "nothing was saved"


class RuleEditor:
    def __init__(self, desk: SettingsDesk) -> None:
        self._desk = desk
        self._gateway = desk.gateway

    def fill(self, plan: RulePlan) -> None:
        self._press_button(ADD_RULE)
        self._write(self._need(self._name_field, "the name box"), plan.name)
        for index, (condition, words) in enumerate(plan.conditions):
            if index:
                self._press_button("Add another condition")
            self._pick(CONDITIONS, index, CONDITION_OPTIONS[condition])
            if words:
                self._write_words(index, words)
        for index, action in enumerate(plan.actions):
            if index:
                self._press_button("Add another action")
            self._pick(ACTIONS, index, ACTION_OPTIONS[action])
            if index == 0 and plan.folder:
                self._choose_folder(plan.folder)
        self._set_box(STOP, plan.stop_processing)
        self._require_filled(plan)

    def save(self) -> None:
        self._gateway.press(self._need(self._save_button, "a Save button that is on"))
        self._gateway.require(
            lambda: self._button(ADD_RULE),
            lambda: ActionNotVerifiedError("the rule editor stayed open after Save was pressed"),
            STEP_SECONDS,
        )

    def discard(self) -> None:
        self._press_button(DISCARD)
        self._need(lambda: self._button(ADD_RULE), "the list of rules after Discard")

    def abandon(self) -> None:
        for title in (CANCEL, DISCARD):
            button = self._button(title)
            if button is not None:
                with suppress(OfficeError):
                    self._gateway.press(button)

    def _area(self) -> Node | None:
        content = self._gateway.content(Page.RULES)
        return None if content is None else rules_area(content)

    def _need[T](self, ready: Callable[[], T | None], what: str) -> T:
        return self._gateway.require(
            ready,
            lambda: ActionNotVerifiedError(f"the rule editor did not show {what}; {NOTHING_SAVED}"),
            STEP_SECONDS,
        )

    def _nodes(self) -> list[Node]:
        area = self._area()
        return [] if area is None else list(area.walk())

    def _button(self, title: str) -> Node | None:
        area = self._area()
        return None if area is None else web_button(area, title)

    def _press_button(self, title: str) -> None:
        self._gateway.press(self._need(lambda: self._button(title), title))

    def _name_field(self) -> Node | None:
        fields = [node for node in self._nodes() if node.role == FIELD]
        first = fields[0] if fields else None
        named = first is not None and self._gateway.placeholder(first) == NAME_HINT
        return first if named else None

    def _combos(self, label: str) -> list[Node]:
        return [node for node in self._nodes() if node.role == COMBO and node.title == label]

    def _shown(self, label: str) -> tuple[str, ...]:
        return tuple(node.value.split("\n")[0].strip() for node in self._combos(label))

    def _pick(self, label: str, index: int, option: str) -> None:
        def box() -> Node | None:
            found = self._combos(label)
            return found[index] if len(found) == index + 1 else None

        self._gateway.press(self._need(box, label))
        self._gateway.press(self._need(lambda: self._option(option), f"the choice {option}"))
        self._need(
            lambda: self._shown(label)[index : index + 1] == (option,) or None, f"{option} chosen"
        )

    def _option(self, title: str) -> Node | None:
        found = [
            node
            for node in self._nodes()
            if node.dom_id.startswith(OPTION_ID) and node.title == title
        ]
        return found[0] if len(found) == 1 else None

    def _after_combo(self, index: int) -> list[Node]:
        nodes = self._nodes()
        combos = [place for place, node in enumerate(nodes) if node.role == COMBO]
        if len(combos) <= index:
            return []
        end = combos[index + 1] if len(combos) > index + 1 else len(nodes)
        return nodes[combos[index] : end]

    def _words_field(self, index: int) -> Node | None:
        return next((node for node in self._after_combo(index) if node.role == FIELD), None)

    def _write_words(self, index: int, words: str) -> None:
        self._write(self._need(lambda: self._words_field(index), "the words box"), words)

    def _write(self, field: Node, text: str) -> None:
        self._gateway.set_text(field, text)
        self._need(lambda: self._holds(text) or None, "the typed text")

    def _holds(self, text: str) -> bool:
        return any(node.role == FIELD and node.value == text for node in self._nodes())

    def _choose_folder(self, folder: str) -> None:
        self._gateway.press(
            self._need(lambda: self._labelled("AXPopUpButton", FOLDER_MENU), FOLDER_MENU)
        )
        self._gateway.press(
            self._need(lambda: self._labelled("AXMenuItem", OTHER_FOLDER), OTHER_FOLDER)
        )
        self._need(lambda: self._labelled("AXGroup", MOVE_DIALOG), "the folder list")
        self._gateway.press(self._need(lambda: self._folder_row(folder), f"one folder {folder!r}"))
        self._gateway.press(self._need(lambda: self._labelled("AXButton", "Move", True), "Move"))
        self._need(lambda: self._labelled("AXPopUpButton", folder), f"{folder!r} as the target")

    def _labelled(self, role: str, title: str, enabled: bool = False) -> Node | None:
        return next(
            (
                node
                for node in self._nodes()
                if node.role == role
                and node.title == title
                and (not enabled or node.enabled is not False)
            ),
            None,
        )

    def _folder_row(self, folder: str) -> Node | None:
        found = [
            node for node in self._nodes() if node.role == "AXRow" and node.description == folder
        ]
        return found[0] if len(found) == 1 else None

    def _box(self, title: str) -> Node | None:
        return self._labelled("AXCheckBox", title)

    def _set_box(self, title: str, wanted: bool) -> None:
        box = self._need(lambda: self._box(title), title)
        if is_on(box) != wanted:
            self._gateway.press(box)

        def matches() -> bool | None:
            shown = self._box(title)
            return (shown is not None and is_on(shown) == wanted) or None

        self._need(matches, title)

    def _save_button(self) -> Node | None:
        return self._labelled("AXButton", "Save", True)

    def _require_filled(self, plan: RulePlan) -> None:
        self._set_box(RUN_NOW, False)
        self._need(lambda: self._matches(plan) or None, "what was asked for")
        self._need(self._save_button, "a Save button that is on")

    def _matches(self, plan: RulePlan) -> bool:
        nodes = self._nodes()
        buttons = {node.title for node in nodes if node.role == "AXButton"}
        name = next((node.value for node in nodes if node.role == FIELD), "")
        return (
            name == plan.name
            and self._shown(CONDITIONS)
            == tuple(CONDITION_OPTIONS[condition] for condition, _words in plan.conditions)
            and self._shown(ACTIONS) == tuple(ACTION_OPTIONS[action] for action in plan.actions)
            and all(f"Remove {words}" in buttons for words in plan.words)
            and (not plan.folder or self._labelled("AXPopUpButton", plan.folder) is not None)
        )
