from __future__ import annotations

from collections.abc import Callable, Sequence
from dataclasses import dataclass, field

from fakes.clock import FakeClock, fake_waiter
from fakes.scope import recording_factory
from office_mcp.features.outlook.settings.errors import SettingsWindowOpenError
from office_mcp.features.outlook.settings.pages import Page
from office_mcp.features.outlook.settings.service import SettingsDesk
from office_mcp.shared.errors import OfficeError
from office_mcp.shared.node import Node

Act = Callable[[], None]
OPTION_IDS = "fluent-option"
SUBJECT = "Subject includes"
MOVE = "Move to"
FOLDERS = ("Inbox", "Archive", "Projects", "Deleted Items")
CONDITION_WORDS = {
    "Subject includes": "includes specific words in the subject",
    "Subject or body includes": "includes specific words in the subject or body",
}


def text(value: str) -> Node:
    return Node("AXStaticText", value=value)


def group(*kids: Node, title: str = "") -> Node:
    return Node("AXGroup", title=title, children=kids)


def switch(label: str, on: bool, act: Act | None = None) -> Node:
    return Node("AXCheckBox", description=label, value="1" if on else "0", handle=act)


def popup(label: str, value: str) -> Node:
    return Node("AXPopUpButton", description=label, value=value, handle=label)


def web(role: str, title: str, act: Act | None = None, value: str = "", on: bool = True) -> Node:
    return Node(role, title=title, value=value, handle=act, enabled=on)


@dataclass
class FakeRule:
    name: str
    sentence: str
    enabled: bool = True
    expanded: bool = False


@dataclass
class Slot:
    option: str = ""
    words: str = ""


@dataclass
class Typed:
    write: Callable[[str], None]
    placeholder: str = ""
    confirm: Act | None = None


@dataclass
class EditorState:
    name: str = ""
    conditions: list[Slot] = field(default_factory=lambda: [Slot()])
    actions: list[Slot] = field(default_factory=lambda: [Slot()])
    stop: bool = True
    run_now: bool = False
    choosing: Slot | None = None
    offered: tuple[str, ...] = ()
    folder_menu: bool = False
    dialog: bool = False
    folder: str = ""

    def complete(self) -> bool:
        return bool(self.name and self.conditions[0].option and self.actions[0].option)

    def sentence(self) -> str:
        parts = [
            f"{CONDITION_WORDS.get(slot.option, slot.option)} '{slot.words}'"
            for slot in self.conditions
        ]
        acts = [
            f"move the message to folder '{self.folder}'"
            if slot.option == MOVE
            else "mark the message as read"
            for slot in self.actions
        ]
        if self.stop:
            acts.append("stop processing more rules on this message")
        return f"If the message {' and '.join(parts)}, {', and '.join(acts)}."


def sample_rules() -> list[FakeRule]:
    return [
        FakeRule(
            "Reports",
            "If the message was received from 'Alice Example', "
            "move the message to folder 'Projects', "
            "and stop processing more rules on this message.",
        ),
        FakeRule(
            "Copies",
            "If the message includes specific words in the subject 'copy', "
            "forward the message to 'bob@example.com'.",
            enabled=False,
        ),
        FakeRule(
            "Quiet",
            "If the message has an attachment, mark the message as read.",
            enabled=False,
        ),
    ]


@dataclass
class FakeSettings:
    clock: FakeClock = field(default_factory=FakeClock)
    page: Page | None = None
    owner_opened: bool = False
    empty: set[Page] = field(default_factory=set)
    opened: list[Page] = field(default_factory=list)
    closed: int = 0
    rules: list[FakeRule] = field(default_factory=sample_rules)
    more_open: int | None = None
    editor: EditorState | None = None
    saves: int = 0
    loses_save: bool = False
    stays_after_save: bool = False
    saves_extra: str = ""
    folders: tuple[str, ...] = FOLDERS
    lists: dict[str, list[str]] = field(
        default_factory=lambda: {
            "Blocked Senders": ["spam@example.net"],
            "Safe Senders": ["alice@example.com"],
        }
    )
    tab: str = "Blocked Senders"
    tab_loads: bool = True
    chosen_row: str = ""
    new_boxes: int = 0
    boxes_per_add: int = 1
    loses_sender: bool = False
    replies: bool = True
    stuck: bool = False
    alert: bool = True
    sound: bool = False
    reminder: str = "15 Minutes"
    reminders: tuple[str, ...] = ("0 Minutes", "5 Minutes", "15 Minutes", "1 Hour", "1 Day")
    presses: int = 0
    typed_sender: str = ""

    def require_closed(self) -> None:
        if self.owner_opened or self.page is not None:
            raise SettingsWindowOpenError("the Outlook settings window is already open")

    def open(self, page: Page) -> None:
        self.page = page
        self.opened.append(page)

    def close(self) -> None:
        self.page, self.editor, self.more_open = None, None, None
        self.closed += 1

    def content(self, page: Page) -> Node | None:
        if self.page is not page or page in self.empty:
            return None
        pages: dict[Page, Callable[[], Node]] = {
            Page.RULES: self._rules_page,
            Page.JUNK: self._junk_page,
            Page.AUTOMATIC_REPLIES: self._replies_page,
            Page.NOTIFICATIONS: self._notifications_page,
            Page.VIEWING: self._viewing_page,
            Page.CATEGORIES: self._categories_page,
            Page.STORAGE: self._storage_page,
            Page.COMPOSING: self._composing_page,
        }
        return pages[page]()

    def press(self, node: Node) -> None:
        self.presses += 1
        assert callable(node.handle), f"{node.label()} cannot be pressed"
        node.handle()

    def select(self, node: Node) -> None:
        self.chosen_row = node.text()

    def options(self, popup_node: Node) -> tuple[str, ...]:
        return self.reminders

    def choose(self, popup_node: Node, option: str) -> None:
        self.reminder = option

    def placeholder(self, node: Node) -> str:
        return self._typed(node).placeholder

    def type_text(self, field_node: Node, value: str) -> None:
        self._typed(field_node).write(value)

    def set_text(self, field_node: Node, value: str) -> None:
        self._typed(field_node).write(value)

    def confirm(self, field_node: Node) -> None:
        confirm = self._typed(field_node).confirm
        assert confirm is not None
        confirm()

    def until[T](self, ready: Callable[[], T | None], seconds: float) -> T | None:
        return fake_waiter(self.clock).until(ready, seconds)

    def require[T](
        self, ready: Callable[[], T | None], failure: Callable[[], OfficeError], seconds: float
    ) -> T:
        return fake_waiter(self.clock).require(ready, failure, seconds)

    @staticmethod
    def _typed(node: Node) -> Typed:
        assert isinstance(node.handle, Typed)
        return node.handle

    def _set(self, name: str, value: object) -> Act:
        def act() -> None:
            if not self.stuck:
                setattr(self, name, value)

        return act

    def _replies_page(self) -> Node:
        return group(
            switch("Send Automatic Replies", self.replies, self._set("replies", not self.replies))
        )

    def _notifications_page(self) -> Node:
        return group(
            switch(
                "Display new message alert on desktop",
                self.alert,
                self._set("alert", not self.alert),
            ),
            switch("New Message", self.sound, self._set("sound", not self.sound)),
        )

    def _viewing_page(self) -> Node:
        return group(popup("Default reminder time", self.reminder))

    def _categories_page(self) -> Node:
        def row(name: str, colour: str) -> Node:
            return Node(
                "AXRow",
                children=(
                    Node("AXTextField", value=name, dom_id="Category Name Cell"),
                    Node("AXButton", title=colour, dom_id="Category Color Cell"),
                ),
            )

        rows = (row("Planning", "Blue"), row("Travel", "Green"))
        return group(Node("AXTable", description="Categories", children=rows))

    def _composing_page(self) -> Node:
        return Node(
            "AXGroup",
            children=(
                Node("AXStaticText", value="Wait to send messages for"),
                Node("AXStaticText", value="0"),
            ),
        )

    def _storage_page(self) -> Node:
        def row(name: str, mails: str, size: str) -> Node:
            cells = (text(f"Name: {name}"), text(f"Emails: {mails}"), text(f"Size: {size}"))
            return Node("AXRow", children=cells)

        outline = Node("AXOutline", children=(row("Inbox", "12", "3 MB"),))
        return group(text("Storage used: 1 GB, Available: 99 GB"), outline)

    def _junk_page(self) -> Node:
        kind = self.tab.removesuffix("s")
        listed = self.lists[self.tab] if self.tab_loads else []
        rows = [
            Node("AXRow", children=(text(item),), selected=item == self.chosen_row)
            for item in ("Example: someone@example.org", *listed)
        ]
        boxes = [
            Node("AXTextField", handle=Typed(self._keep, confirm=self._commit))
            for _ in range(self.new_boxes)
        ]
        return group(
            *(
                Node(
                    "AXRadioButton",
                    description=name,
                    value="1" if name == self.tab else "0",
                    handle=self._set("tab", name),
                )
                for name in self.lists
            ),
            Node("AXTextField", subrole="AXSearchField", handle=Typed(lambda _value: None)),
            Node("AXOutline", children=tuple(rows) if self.tab_loads else ()),
            *boxes,
            Node(
                "AXButton",
                description=f"Add {kind}",
                handle=self._set("new_boxes", self.boxes_per_add),
            ),
            Node(
                "AXButton",
                description=f"Remove {kind}",
                handle=self._remove_sender,
                enabled=self.chosen_row in listed,
            ),
        )

    def _keep(self, value: str) -> None:
        self.typed_sender = value

    def _commit(self) -> None:
        if not self.loses_sender:
            self.lists[self.tab].append(self.typed_sender)
        self.new_boxes = 0

    def _remove_sender(self) -> None:
        self.lists[self.tab].remove(self.chosen_row)
        self.chosen_row = ""

    def _rules_page(self) -> Node:
        kids = self._rule_list() if self.editor is None else self._editor_nodes(self.editor)
        return group(Node("AXWebArea", description="Inbox Rules", children=tuple(kids)))

    def _rule_list(self) -> list[Node]:
        blocks = [self._rule_block(index, rule) for index, rule in enumerate(self.rules)]
        menu = [] if self.more_open is None else self._more_menu(self.more_open)
        return [web("AXButton", "Add rule", self._open_editor), *blocks, *menu]

    def _rule_block(self, index: int, rule: FakeRule) -> Node:
        flip = "Disable rule" if rule.enabled else "Enable rule"
        head = group(
            web("AXCheckBox", flip, lambda: self._flip(rule), "1" if rule.enabled else "0"),
            text(rule.name),
            title=f"List item {rule.name}, {index + 1} of {len(self.rules)}",
        )
        body = [group(text(rule.sentence))] if rule.expanded else []
        expand = [] if rule.expanded else [web("AXButton", "Expand rule", lambda: self._open(rule))]
        return group(
            head,
            *expand,
            web(
                "AXButton",
                f"Move rule up: {rule.name}",
                lambda: self._place(index, index - 1),
                on=index > 0,
            ),
            web(
                "AXButton",
                f"Move rule down: {rule.name}",
                lambda: self._place(index, index + 1),
                on=index < len(self.rules) - 1,
            ),
            web("AXPopUpButton", "More actions", self._set("more_open", index)),
            *body,
        )

    def _more_menu(self, index: int) -> list[Node]:
        last = len(self.rules) - 1
        return [
            web("AXMenuItem", "Move to top", lambda: self._place(index, 0)),
            web("AXMenuItem", "Move to bottom", lambda: self._place(index, last)),
        ]

    def _open(self, rule: FakeRule) -> None:
        rule.expanded = True

    def _flip(self, rule: FakeRule) -> None:
        if not self.stuck:
            rule.enabled = not rule.enabled

    def _place(self, index: int, wanted: int) -> None:
        self.more_open = None
        self.rules.insert(wanted, self.rules.pop(index))

    def _open_editor(self) -> None:
        self.editor = EditorState()

    def _close_editor(self) -> None:
        self.editor = None

    def _save(self) -> None:
        editor = self.editor
        assert editor is not None
        self.saves += 1
        if self.stays_after_save:
            return
        self.editor = None
        if not self.loses_save:
            sentence = editor.sentence().replace("and stop", f"{self.saves_extra}and stop")
            self.rules.insert(0, FakeRule(editor.name, sentence))

    def _editor_nodes(self, editor: EditorState) -> list[Node]:
        if editor.dialog:
            return [self._folder_dialog(editor)]
        offered = [
            Node("AXStaticText", title=option, dom_id=f"{OPTION_IDS}-{number}", handle=pick)
            for number, option in enumerate(editor.offered)
            for pick in [self._picker(editor, option)]
        ]
        return [
            Node(
                "AXTextField",
                value=editor.name,
                handle=Typed(lambda value: setattr(editor, "name", value), "Name your rule"),
            ),
            *self._slots(editor, editor.conditions, "Select a conditional", CONDITIONS),
            web("AXButton", "Add another condition", lambda: editor.conditions.append(Slot())),
            *self._slots(editor, editor.actions, "Select a action", ACTIONS),
            *(self._folder_button(editor) if editor.actions[0].option == MOVE else ()),
            web("AXButton", "Add another action", lambda: editor.actions.append(Slot())),
            self._box(editor, "Stop processing more rules", "stop"),
            *([self._box(editor, "Run rule now", "run_now")] if editor.complete() else []),
            web("AXButton", "Discard", self._close_editor),
            web("AXButton", "Save", self._save, on=editor.complete()),
            *offered,
        ]

    def _box(self, editor: EditorState, title: str, name: str) -> Node:
        on = bool(getattr(editor, name))
        return web(
            "AXCheckBox", title, lambda: setattr(editor, name, not on), value="1" if on else "0"
        )

    def _slots(
        self, editor: EditorState, slots: Sequence[Slot], label: str, options: tuple[str, ...]
    ) -> list[Node]:
        found: list[Node] = []
        for slot in slots:
            found.append(
                web("AXComboBox", label, self._offer(editor, slot, options), slot.option or "Pick")
            )
            if label.endswith("conditional") and slot.option and slot.option != "Has attachment":
                found.append(self._words_box(editor, slot))
                if slot.words and editor.actions[0].option:
                    found.append(web("AXButton", f"Remove {slot.words}"))
        return found

    @staticmethod
    def _words_box(editor: EditorState, slot: Slot) -> Node:
        shown = "" if editor.actions[0].option else slot.words
        return Node(
            "AXTextField",
            value=shown,
            handle=Typed(lambda value: setattr(slot, "words", value), "Enter words"),
        )

    @staticmethod
    def _offer(editor: EditorState, slot: Slot, options: tuple[str, ...]) -> Act:
        def act() -> None:
            editor.choosing, editor.offered = slot, options

        return act

    @staticmethod
    def _picker(editor: EditorState, option: str) -> Act:
        def act() -> None:
            assert editor.choosing is not None
            editor.choosing.option, editor.offered = option, ()

        return act

    @staticmethod
    def _folder_button(editor: EditorState) -> list[Node]:
        button = web(
            "AXPopUpButton",
            editor.folder or "Select a folder",
            lambda: setattr(editor, "folder_menu", True),
        )
        item = web(
            "AXMenuItem", "Select a different folder", lambda: setattr(editor, "dialog", True)
        )
        return [button, item] if editor.folder_menu else [button]

    def _folder_dialog(self, editor: EditorState) -> Node:
        def leave() -> None:
            editor.dialog = editor.folder_menu = False

        rows = [
            Node(
                "AXRow",
                description=name,
                handle=lambda chosen=name: setattr(editor, "folder", chosen),
            )
            for name in self.folders
        ]
        return group(
            Node("AXOutline", children=tuple(rows)),
            web("AXButton", "Move", leave, on=bool(editor.folder)),
            web("AXButton", "Cancel", leave),
            title="Move items",
        )


CONDITIONS = (
    "Sender address includes",
    SUBJECT,
    "Message body includes",
    "Subject or body includes",
    "Has attachment",
)
ACTIONS = (MOVE, "Mark as read", "Forward to", "Delete")


def settings_desk(fake: FakeSettings) -> SettingsDesk:
    return SettingsDesk(fake, recording_factory()[0])
