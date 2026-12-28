from __future__ import annotations

from collections.abc import Callable, Iterator, Sequence
from contextlib import contextmanager
from dataclasses import dataclass, field

from office_mcp.features.outlook.settings import lists
from office_mcp.features.outlook.settings.errors import not_loaded
from office_mcp.features.outlook.settings.gateway import SettingsGateway
from office_mcp.features.outlook.settings.pages import (
    CONTROLS,
    SEND_REPLIES,
    UNDO_DELAY,
    Control,
    Page,
    Section,
)
from office_mcp.features.outlook.settings.rules import (
    EXPAND_RULE,
    Rule,
    read_rules,
    rules_area,
    web_button,
)
from office_mcp.features.outlook.settings.values import read_control
from office_mcp.shared.errors import OfficeError
from office_mcp.shared.node import Node
from office_mcp.shared.scope import ScopeFactory, ScopeOptions, UiScope

LOAD_SECONDS = 20.0
FULL_PAGE_SECONDS = 2.0
CLOSE_SETTINGS = "close the Outlook settings window"
SETTINGS_OPTIONS = ScopeOptions(foreground=True)
REPLIES_ON = (
    "automatic replies are on; this server can read only the switch, so look at the texts and "
    "times on the Automatic Replies page in Outlook"
)


@dataclass(frozen=True)
class SettingsReport:
    section: Section
    values: dict[str, object] = field(default_factory=dict)
    items: tuple[dict[str, object], ...] | None = None
    notes: tuple[str, ...] = ()

    def to_record(self) -> dict[str, object]:
        record: dict[str, object] = {"section": self.section.value}
        if self.values:
            record["values"] = self.values
        if self.items is not None:
            record["items"] = list(self.items)
        return {**record, "notes": list(self.notes)}


class SettingsDesk:
    def __init__(self, gateway: SettingsGateway, scope: ScopeFactory) -> None:
        self.gateway = gateway
        self._scope = scope

    @contextmanager
    def session(self) -> Iterator[UiScope]:
        with self._scope(SETTINGS_OPTIONS) as scope:
            yield scope

    @contextmanager
    def shown(self, page: Page) -> Iterator[None]:
        self.gateway.require_closed()
        failed = True
        try:
            self.gateway.open(page)
            yield
            failed = False
        finally:
            self._close(quiet=failed)

    def _close(self, quiet: bool) -> None:
        try:
            self.gateway.close()
        except OfficeError:
            if not quiet:
                raise

    def load[T](self, page: Page, read: Callable[[Node], T | None], detail: str = "") -> T:
        def ready() -> T | None:
            content = self.gateway.content(page)
            return None if content is None else read(content)

        return self.gateway.require(ready, lambda: not_loaded(page, detail), LOAD_SECONDS)

    def rules(self) -> tuple[Rule, ...]:
        found = self.load(Page.RULES, self._rules_in, "the list of rules stayed empty")
        for rule in found:
            self._expand(rule)
        return self.load(Page.RULES, self._described, "the descriptions did not appear")

    def _expand(self, rule: Rule) -> None:
        def described(content: Node) -> Rule | None:
            shown = self._rules_in(content) or ()
            same = (item for item in shown if item.position == rule.position)
            return next((item for item in same if item.sentence), None)

        button = web_button(rule.block, EXPAND_RULE)
        if button is None:
            return
        self.gateway.press(button)
        self.load(Page.RULES, described, "a description did not appear")

    @staticmethod
    def _rules_in(content: Node) -> tuple[Rule, ...] | None:
        area = rules_area(content)
        return None if area is None else read_rules(area)

    def _described(self, content: Node) -> tuple[Rule, ...] | None:
        found = self._rules_in(content)
        return found if found and all(rule.sentence for rule in found) else None


class SettingsReader:
    def __init__(self, desk: SettingsDesk) -> None:
        self._desk = desk
        self._undo_delay: int | None = None
        self._special: dict[Section, Callable[[], SettingsReport]] = {
            Section.AUTOMATIC_REPLIES: self._automatic_replies,
            Section.RULES: self._rules,
            Section.CATEGORIES: self._categories,
            Section.JUNK: self._junk,
            Section.SIGNATURES: self._signatures,
            Section.STORAGE: self._storage,
        }

    @property
    def undo_delay(self) -> int | None:
        return self._undo_delay

    def read(self, section: Section) -> SettingsReport:
        with self._desk.session(), self._desk.shown(section.page):
            return self._special.get(section, lambda: self._labelled(section))()

    def _labelled(self, section: Section) -> SettingsReport:
        values, notes = self._values(section.page)
        if section is Section.COMPOSING:
            seconds = values.get(UNDO_DELAY)
            self._undo_delay = seconds if isinstance(seconds, int) else None
        return SettingsReport(section, values, notes=notes)

    def _values(self, page: Page) -> tuple[dict[str, object], tuple[str, ...]]:
        controls = CONTROLS[page]
        self._desk.load(page, lambda content: read_all(content, controls) or None)
        found = self._desk.gateway.until(
            lambda: complete(self._desk.gateway.content(page), controls), FULL_PAGE_SECONDS
        )
        values = found or self._desk.load(page, lambda node: read_all(node, controls) or None)
        missing = [control.name for control in controls if control.name not in values]
        notes = (f"not shown by this Outlook: {', '.join(missing)}",) if missing else ()
        return values, notes

    def _automatic_replies(self) -> SettingsReport:
        control = Control(SEND_REPLIES)
        enabled = self._desk.load(
            Page.AUTOMATIC_REPLIES, lambda content: known(read_control(content, control))
        )
        on = enabled == (True,)
        return SettingsReport(
            Section.AUTOMATIC_REPLIES, {"enabled": on}, notes=(REPLIES_ON,) if on else ()
        )

    def _rules(self) -> SettingsReport:
        found = self._desk.rules()
        return SettingsReport(Section.RULES, items=tuple(rule.to_record() for rule in found))

    def _categories(self) -> SettingsReport:
        found = self._desk.load(Page.CATEGORIES, lambda content: lists.categories(content) or None)
        return SettingsReport(Section.CATEGORIES, items=tuple(item.to_record() for item in found))

    def _signatures(self) -> SettingsReport:
        values, notes = self._values(Page.SIGNATURES)
        names = self._desk.load(Page.SIGNATURES, lambda c: known(lists.outline_names(c)))[0]
        return SettingsReport(
            Section.SIGNATURES, values, tuple({"name": name} for name in names), notes
        )

    def _junk(self) -> SettingsReport:
        blocked = self.senders(lists.BLOCKED)
        safe = self.senders(lists.SAFE)
        return SettingsReport(Section.JUNK, {"blocked": list(blocked), "safe": list(safe)})

    def senders(self, name: str) -> tuple[str, ...]:
        chosen = self._desk.load(Page.JUNK, lambda content: lists.segment(content, name))
        self._desk.gateway.press(chosen)
        return self._desk.load(Page.JUNK, lambda content: known(lists.senders(content, name)))[0]

    def _storage(self) -> SettingsReport:
        values = self._desk.load(Page.STORAGE, lists.storage)
        folders = self._desk.load(Page.STORAGE, lambda c: lists.storage_folders(c) or None)
        return SettingsReport(Section.STORAGE, values, folders)


def known[T](value: T | None) -> tuple[T] | None:
    return None if value is None else (value,)


def read_all(content: Node, controls: Sequence[Control]) -> dict[str, object]:
    found = ((control.name, read_control(content, control)) for control in controls)
    return {name: value for name, value in found if value is not None}


def complete(content: Node | None, controls: Sequence[Control]) -> dict[str, object] | None:
    values = {} if content is None else read_all(content, controls)
    return values if len(values) == len(controls) else None
