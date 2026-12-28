from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass
from enum import StrEnum

from office_mcp.features.outlook.settings.errors import RuleRefusedError
from office_mcp.features.outlook.settings.rules import DANGER
from office_mcp.shared.text import normalize

MIN_WORD = 3
MAX_NAME = 120
MAX_WORDS = 200
QUOTES = frozenset("'\u2018\u2019")


class Condition(StrEnum):
    SENDER = "sender_includes"
    SUBJECT = "subject_includes"
    BODY = "body_includes"
    ANYWHERE = "subject_or_body_includes"
    ATTACHMENT = "has_attachment"


class Action(StrEnum):
    MOVE = "move_to"
    READ = "mark_read"


CONDITION_OPTIONS = {
    Condition.SENDER: "Sender address includes",
    Condition.SUBJECT: "Subject includes",
    Condition.BODY: "Message body includes",
    Condition.ANYWHERE: "Subject or body includes",
    Condition.ATTACHMENT: "Has attachment",
}
ACTION_OPTIONS = {Action.MOVE: "Move to", Action.READ: "Mark as read"}


class Position(StrEnum):
    TOP = "top"
    BOTTOM = "bottom"
    UP = "up"
    DOWN = "down"


@dataclass(frozen=True)
class RulePlan:
    name: str
    conditions: tuple[tuple[Condition, str], ...]
    folder: str = ""
    mark_read: bool = False
    stop_processing: bool = True

    @property
    def actions(self) -> tuple[Action, ...]:
        chosen = ((Action.MOVE, bool(self.folder)), (Action.READ, self.mark_read))
        return tuple(action for action, wanted in chosen if wanted)

    @property
    def words(self) -> tuple[str, ...]:
        return tuple(words for _condition, words in self.conditions if words)

    def to_record(self) -> dict[str, object]:
        return {
            "name": self.name,
            "enabled": True,
            "conditions": {condition.value: words or True for condition, words in self.conditions},
            "actions": {
                **({"move_to": self.folder} if self.folder else {}),
                **({"mark_read": True} if self.mark_read else {}),
            },
            "stop_processing": self.stop_processing,
        }


def rule_name(text: str) -> str:
    name = " ".join(text.split())
    if not name or len(name) > MAX_NAME:
        raise RuleRefusedError(f"name must have 1 to {MAX_NAME} characters")
    return name


def rule_plan(
    name: str,
    conditions: Mapping[str, str | bool],
    actions: Mapping[str, str | bool],
    stop_processing: bool = True,
) -> RulePlan:
    if not conditions:
        raise RuleRefusedError("a rule without a condition is refused, it would touch every mail")
    if not actions:
        raise RuleRefusedError("a rule needs an action: move_to or mark_read")
    unknown = sorted(set(actions) - set(Action))
    if unknown:
        raise RuleRefusedError(
            f"{', '.join(unknown)} is refused; a rule here can only use move_to and mark_read, and "
            "never forward, redirect, delete or mark as junk"
        )
    folder = actions.get(Action.MOVE.value, "")
    marks = actions.get(Action.READ.value, False)
    if not isinstance(folder, str) or (Action.MOVE.value in actions and not folder.strip()):
        raise RuleRefusedError("move_to must be the name of a folder")
    if not isinstance(marks, bool) or not (folder or marks):
        raise RuleRefusedError("mark_read must be true")
    return RulePlan(
        rule_name(name),
        tuple(condition_of(key, value) for key, value in conditions.items()),
        safe_folder(folder),
        marks,
        stop_processing,
    )


def condition_of(key: str, value: str | bool) -> tuple[Condition, str]:
    if key not in set(Condition):
        known = ", ".join(item.value for item in Condition)
        raise RuleRefusedError(f"{key} is not a condition here; use one of {known}")
    condition = Condition(key)
    if condition is Condition.ATTACHMENT:
        if value is not True:
            raise RuleRefusedError("has_attachment must be true")
        return condition, ""
    if not isinstance(value, str):
        raise RuleRefusedError(f"{key} must be text")
    words = " ".join(value.split())
    if sum(map(str.isalnum, words)) < MIN_WORD:
        raise RuleRefusedError(f"{key} needs at least {MIN_WORD} letters, or it matches too much")
    if len(words) > MAX_WORDS or QUOTES & set(words):
        raise RuleRefusedError(f"{key} is too long or holds an apostrophe")
    return condition, words


def safe_folder(text: str) -> str:
    folder = " ".join(text.split())
    if DANGER.search(folder) or QUOTES & set(folder):
        raise RuleRefusedError(
            f"a rule never moves mail to {folder!r}: deleted, junk and forward folders are refused"
        )
    return folder


def same_name(first: str, second: str) -> bool:
    return normalize(first) == normalize(second)
