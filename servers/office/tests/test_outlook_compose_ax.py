from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass

import pytest
from fakes.ax_backend import FakeElement, element
from fakes.events import RecordingEvents
from fakes.outlook_panes import HeaderSpec, PaneElements, message_pane
from fakes.pasteboard import FakePasteboard
from fakes.trees import AppRig, app_rig, menu_bar, menu_item, outlook_main_window, window

from office_mcp.features.outlook.ax import AxOutlook
from office_mcp.features.outlook.compose.ax import AxCompose
from office_mcp.features.outlook.compose.gateway import (
    ComposeSurface,
    RecipientField,
    RecipientToken,
    ReplyKind,
)
from office_mcp.features.outlook.compose.labels import LabelError
from office_mcp.features.outlook.compose.matching import names_mail
from office_mcp.features.outlook.compose.session import ComposeSession
from office_mcp.features.outlook.conversation import LatestMessage
from office_mcp.features.outlook.models import Person
from office_mcp.shared.errors import (
    AxActionError,
    ComposeBusyError,
    ComposeError,
    ElementNotFoundError,
    TextEntryError,
)
from office_mcp.shared.events import Key, Shortcut
from office_mcp.shared.menus import MenuBar, PopupMenus
from office_mcp.shared.node import Node
from office_mcp.shared.text_input import PASTE, TextWriter
from office_mcp.shared.windows import WindowLocator

SIGNATURE = "\nJane Doe"
LABEL_SHOWN: dict[str, str] = {}
AX_FAILURE = -25200


@dataclass
class ComposeApp:
    rig: AppRig
    compose: AxCompose
    windows: list[FakeElement]
    events: RecordingEvents
    pasteboard: FakePasteboard


def recipient_box(label: str) -> tuple[FakeElement, FakeElement]:
    field = element("AXTextField", AXDescription=label, AXValue="")
    box = element("AXScrollArea", field)

    def tokenize(value: object) -> None:
        text = str(value).rstrip(";")
        box.add(element("AXButton", AXDescription=f"Bob Sample, {text}"))

    field.on_set["AXSelectedText"] = tokenize
    return field, box


def compose_window(app: ComposeApp) -> FakeElement:
    area = element("AXTextArea", AXValue=SIGNATURE)

    def insert(value: object) -> None:
        area.attributes["AXValue"] = f"{value}{area.attributes['AXValue']}"

    area.on_set["AXSelectedText"] = insert
    _, to_box = recipient_box("To Recipients")
    show_cc = element("AXButton", AXDescription="Show Cc")
    discard = element("AXButton", AXDescription="Discard", AXHelp="Discard this draft")
    send = element("AXButton", AXDescription="Send", AXHelp="Send the message")
    sensitivity = element(
        "AXButton", AXDescription="Sensitivity", AXHelp="Set the sensitivity level of this message"
    )
    toolbar = element("AXToolbar", send, discard, sensitivity)
    editor = element("AXGroup", element("AXScrollArea", element("AXWebArea", area)))
    editor.attributes["AXDescription"] = "Editor"
    compose = window(
        "Untitled • jane@example.com",
        toolbar,
        to_box,
        show_cc,
        element("AXTextField", AXDescription="Subject", AXValue=""),
        editor,
        AXSubrole="AXStandardWindow",
    )

    def reveal_cc() -> int:
        compose.add(recipient_box("Cc Recipients")[1])
        return 0

    show_cc.actions["AXPress"] = reveal_cc

    def ask_to_discard() -> int:
        confirm = element("AXButton", AXTitle="Discard")
        confirm.actions["AXPress"] = lambda: close(app, compose)
        compose.add(
            element(
                "AXSheet",
                element("AXStaticText", AXValue="Discard draft message?"),
                element("AXButton", AXTitle="Continue Editing"),
                confirm,
            )
        )
        return 0

    discard.actions["AXPress"] = ask_to_discard
    send.action_codes["AXPress"] = AX_FAILURE
    sensitivity.actions["AXPress"] = lambda: open_labels(compose, sensitivity)
    return compose


def open_labels(compose: FakeElement, button: FakeElement) -> int:
    general = menu_item("General")
    internal = menu_item("Internal")
    menu = element("AXMenu", general, menu_item("Confidential", internal))

    def pick(label: str) -> int:
        menu.remove()
        if label:
            compose.add(element("AXStaticText", AXValue=label, AXHelp="Label policy"))
        return 0

    menu.actions["AXCancel"] = lambda: pick("")
    general.actions["AXPress"] = lambda: pick(LABEL_SHOWN.get("General", "General"))
    internal.actions["AXPress"] = lambda: pick(
        LABEL_SHOWN.get("Internal", "Confidential\\Internal")
    )
    button.add(menu)
    return 0


def close(app: ComposeApp, compose: FakeElement) -> int:
    app.windows.remove(compose)
    compose.remove()
    app.rig.root.attributes["AXWindows"] = list(app.windows)
    return 0


def build() -> ComposeApp:
    main = outlook_main_window()
    new_mail = menu_item("Mail", char="N", modifiers=0)
    other_mail = menu_item("Mail", char="N", modifiers=2)
    bar = menu_bar(
        ("File", [menu_item("New", new_mail, other_mail)]),
        (
            "Draft",
            [
                menu_item(
                    "Sensitivity",
                    menu_item("General"),
                    menu_item("Confidential", menu_item("Internal"), menu_item("Partners")),
                )
            ],
        ),
        ("Edit", [menu_item("Undo Send", enabled=False, virtual_key=36, modifiers=1)]),
    )
    rig = app_rig(main, menu_bar=bar)
    events = RecordingEvents()
    waiter = rig.app.waiter
    windows = WindowLocator(rig.app)
    outlook = AxOutlook(rig.app, windows, PopupMenus(rig.app, events, waiter), events)
    pasteboard = FakePasteboard()
    text = TextWriter(rig.app, events, pasteboard, waiter)
    popups = PopupMenus(rig.app, events, waiter)
    compose = AxCompose(rig.app, windows, MenuBar(rig.app), popups, text, outlook, waiter)
    app = ComposeApp(rig, compose, [main], events, pasteboard)

    def open_compose() -> int:
        created = compose_window(app)
        rig.root.add(created)
        app.windows.append(created)
        rig.root.attributes["AXWindows"] = list(app.windows)
        return 0

    def wrong_item() -> int:
        pytest.fail("pressed the wrong Mail item")

    new_mail.actions["AXPress"] = open_compose
    other_mail.actions["AXPress"] = wrong_item
    return app


def opened() -> tuple[ComposeApp, ComposeSurface]:
    app = build()
    return app, app.compose.open_new()


def test_open_new_uses_the_command_n_item_and_finds_the_window() -> None:
    app, surface = opened()

    assert surface.inline is False
    assert surface.handle is app.windows[-1]
    assert app.compose.is_open(surface)
    assert len(app.compose.surfaces()) == 1


def test_recipient_is_typed_with_a_separator_and_read_back_as_a_token() -> None:
    app, surface = opened()

    app.compose.add_recipient(surface, RecipientField.TO, "bob@example.com")
    read = app.compose.recipients(surface, RecipientField.TO)

    assert [token.address for token in read.tokens] == ["bob@example.com"]
    assert read.pending == ""
    assert "bob@example.com;" in app.rig.backend.sets_of("AXSelectedText")
    assert app.compose.recipients(surface, RecipientField.BCC).tokens == ()


def test_cc_field_is_revealed_before_typing() -> None:
    app, surface = opened()

    app.compose.add_recipient(surface, RecipientField.CC, "alex@example.com")

    read = app.compose.recipients(surface, RecipientField.CC)
    assert [token.address for token in read.tokens] == ["alex@example.com"]


def paste_into(app: ComposeApp, area: FakeElement) -> None:
    def paste(_pid: int, shortcut: Shortcut) -> None:
        if shortcut != PASTE:
            return
        chosen = app.rig.backend.sets_of("AXSelectedTextRange")[-1]
        assert isinstance(chosen, tuple)
        start, length = chosen
        value = str(area.attributes["AXValue"])
        text = app.pasteboard.text() or ""
        area.attributes["AXValue"] = value[:start] + text + value[start + length :]

    app.events.on_press = paste


def body_area(app: ComposeApp) -> FakeElement:
    return next(
        node for node in walk(app.windows[-1]) if node.attributes.get("AXRole") == "AXTextArea"
    )


def test_a_single_line_body_is_pasted_because_the_web_editor_ignores_selected_text() -> None:
    app, surface = opened()
    area = body_area(app)
    area.on_set.pop("AXSelectedText")
    paste_into(app, area)

    app.compose.insert_body(surface, "Hello")

    assert app.compose.body(surface) == "Hello" + SIGNATURE
    assert app.rig.backend.sets_of("AXSelectedText") == []
    assert app.pasteboard.restores == 1
    assert (0, 0) in app.rig.backend.sets_of("AXSelectedTextRange")


def test_send_press_tolerates_the_misleading_error_code() -> None:
    app, surface = opened()

    button = app.compose.send_button(surface)
    app.compose.press_send(button)

    assert len(app.rig.backend.actions_of("AXPress")) >= 2


def test_discard_confirms_the_alert_and_waits_for_the_window_to_close() -> None:
    app, surface = opened()

    assert app.compose.discard(surface) is True

    assert not app.compose.is_open(surface)
    assert app.compose.surfaces() == []


def test_undo_send_reports_a_disabled_item() -> None:
    app = build()

    assert app.compose.undo_send_enabled() is False


def test_two_send_buttons_are_refused() -> None:
    app, surface = opened()
    app.windows[-1].add(element("AXButton", AXTitle="Send"))

    with pytest.raises(ElementNotFoundError, match="found 2"):
        app.compose.send_button(surface)


def inline_build() -> tuple[ComposeApp, FakeElement]:
    app = build()
    main = app.windows[0]
    pane = element("AXGroup", AXDescription="Reading Pane")
    main.add(pane)

    def open_inline() -> int:
        parts = list(compose_window(app).children)
        pane.add(element("AXGroup", *parts))
        return 0

    menu = app.rig.root.attributes["AXMenuBar"]
    assert isinstance(menu, FakeElement)
    new_mail = next(
        node
        for node in walk(menu)
        if node.attributes.get("AXTitle") == "Mail"
        and node.attributes.get("AXMenuItemCmdModifiers") == 0
    )
    new_mail.actions["AXPress"] = open_inline
    return app, main


def walk(node: FakeElement) -> list[FakeElement]:
    return [node, *(found for child in node.children for found in walk(child))]


def test_open_new_finds_a_new_mail_opened_inline_in_the_main_window() -> None:
    app, main = inline_build()

    surface = app.compose.open_new()

    assert surface.inline is True
    assert surface.window is main
    assert app.compose.is_open(surface)


def test_open_new_refuses_while_an_inline_draft_is_open() -> None:
    app, _ = inline_build()
    app.compose.open_new()

    with pytest.raises(ComposeBusyError, match="reading pane"):
        app.compose.open_new()


def original(sent: str = "Yesterday at 14:35") -> LatestMessage:
    return LatestMessage(
        key="aaaaaaaaaaaa",
        subject="Re: Project Atlas budget",
        sender=Person("Alice Example", "alice@example.com"),
        to=(Person("Jane Doe", "jane@example.com"),),
        cc=(),
        hidden_recipients=0,
        body_top="Numbers attached.",
        sent=sent,
        folder="Inbox",
    )


def reply_screen(spec: HeaderSpec) -> tuple[ComposeApp, PaneElements, FakeElement]:
    app = build()
    row = element(
        "AXRow", element("AXCell", AXDescription="  Alice Example, Project Atlas budget,  9:15,  ")
    )
    parts = message_pane(spec)
    table = element("AXTable", row, AXDescription="Message List", AXRows=[row])
    app.windows[0].add(element("AXSplitGroup", element("AXScrollArea", table), parts.pane))
    for button in parts.buttons.values():
        button.actions["AXPress"] = lambda: open_reply_window(app)
    return app, parts, row


def open_reply_window(app: ComposeApp) -> int:
    created = compose_window(app)
    app.rig.root.add(created)
    app.windows.append(created)
    app.rig.root.attributes["AXWindows"] = list(app.windows)
    return 0


@pytest.mark.parametrize("kind", list(ReplyKind))
def test_reply_buttons_are_pressed_only_on_the_message_that_was_read(kind: ReplyKind) -> None:
    app, parts, row = reply_screen(HeaderSpec())

    surface = app.compose.open_reply(Node(role="AXRow", handle=row), kind, original())

    assert surface.handle is app.windows[-1]
    assert app.rig.backend.actions_of("AXPress") == [parts.buttons[kind.value]]


def test_no_reply_is_opened_when_the_pane_shows_another_message_of_the_thread() -> None:
    app, _, row = reply_screen(HeaderSpec(sent="Today at 8:05"))

    with pytest.raises(ElementNotFoundError, match="no Reply all was opened"):
        app.compose.open_reply(Node(role="AXRow", handle=row), ReplyKind.REPLY_ALL, original())

    assert app.rig.backend.actions_of("AXPress") == []


def test_a_recipient_typed_as_text_becomes_a_static_token_after_tab() -> None:
    app, surface = opened()
    compose = app.windows[-1]
    field = next(
        node for node in walk(compose) if node.attributes.get("AXDescription") == "To Recipients"
    )
    box = field.parent
    assert box is not None

    def type_text(value: object) -> None:
        field.attributes["AXValue"] = f"{field.attributes.get('AXValue', '')}{value}"

    def commit(_pid: int, shortcut: Shortcut) -> None:
        if shortcut.key is Key.TAB:
            field.attributes["AXValue"] = "\ufffc"
            box.add(element("AXStaticText", AXValue="bob@example.com, Available"))

    field.on_set["AXSelectedText"] = type_text
    app.events.on_press = commit

    app.compose.add_recipient(surface, RecipientField.TO, "bob@example.com")

    read = app.compose.recipients(surface, RecipientField.TO)
    assert [token.address for token in read.tokens] == ["bob@example.com"]
    assert read.pending == ""
    assert Shortcut(Key.TAB) in app.events.shortcuts()


def test_sensitivity_label_is_picked_from_the_menu_and_read_back() -> None:
    app, surface = opened()

    app.compose.set_sensitivity(surface, ("General",))

    assert "General" in app.compose.shown_texts(surface)


def test_nested_sensitivity_label_opens_its_submenu() -> None:
    app, surface = opened()

    app.compose.set_sensitivity(surface, ("Confidential", "Internal"))

    assert "Confidential\\Internal" in app.compose.shown_texts(surface)


def test_unknown_sensitivity_label_closes_the_menu_and_fails() -> None:
    app, surface = opened()

    with pytest.raises(ElementNotFoundError, match="Secret"):
        app.compose.set_sensitivity(surface, ("Secret",))

    roles = [node.attributes.get("AXRole") for node in walk(app.windows[-1])]
    assert "AXMenu" not in roles


def test_sensitivity_label_that_does_not_show_is_refused(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setitem(LABEL_SHOWN, "General", "")
    app, surface = opened()

    with pytest.raises(TextEntryError, match="General"):
        app.compose.set_sensitivity(surface, ("General",))


def test_compose_without_a_sensitivity_button_says_so() -> None:
    app, surface = opened()
    button = next(
        node
        for node in walk(app.windows[-1])
        if node.attributes.get("AXDescription") == "Sensitivity"
    )
    button.remove()

    with pytest.raises(ElementNotFoundError, match="no Sensitivity button"):
        app.compose.set_sensitivity(surface, ("General",))


QUESTION = "Your organization requires justification to change this label."


def ask_for_a_reason(compose: FakeElement, sensitivity: FakeElement) -> int:
    general = menu_item("General")
    menu = element("AXMenu", general)
    cancel = element("AXButton", AXTitle="Cancel")
    sheet = element(
        "AXSheet",
        element("AXStaticText", AXValue=QUESTION),
        element("AXRadioButton", AXTitle="Previous label was incorrect"),
        cancel,
        element("AXButton", AXTitle="Change", AXEnabled=False),
    )

    def pick() -> int:
        menu.remove()
        compose.add(sheet)
        return 0

    def leave() -> int:
        sheet.remove()
        return 0

    general.actions["AXPress"] = pick
    cancel.actions["AXPress"] = leave
    sensitivity.add(menu)
    return 0


def named(root: FakeElement, description: str) -> FakeElement:
    return next(node for node in walk(root) if node.attributes.get("AXDescription") == description)


def test_a_label_change_that_needs_a_reason_is_cancelled_and_refused() -> None:
    app, surface = opened()
    compose = app.windows[-1]
    compose.add(element("AXStaticText", AXValue="General", AXHelp="Label policy"))
    sensitivity = named(compose, "Sensitivity")
    sensitivity.actions["AXPress"] = lambda: ask_for_a_reason(compose, sensitivity)

    with pytest.raises(LabelError, match="justification"):
        app.compose.set_sensitivity(surface, ("General",))

    assert app.compose.alerts(surface.window) == []
    pressed = [node.attributes.get("AXTitle") for node in app.rig.backend.actions_of("AXPress")]
    assert "Change" not in pressed


def test_discard_closes_a_label_question_that_is_in_the_way() -> None:
    app, surface = opened()
    compose = app.windows[-1]
    sensitivity = named(compose, "Sensitivity")
    ask_for_a_reason(compose, sensitivity)
    general = next(node for node in walk(sensitivity) if node.attributes.get("AXTitle"))
    general.actions["AXPress"]()

    assert app.compose.discard(surface) is True

    assert not app.compose.is_open(surface)


def test_a_label_inside_the_quoted_mail_is_not_the_label_of_the_compose() -> None:
    app, surface = opened()
    area = next(
        node for node in walk(app.windows[-1]) if node.attributes.get("AXRole") == "AXTextArea"
    )
    area.add(element("AXGroup", element("AXStaticText", AXValue="Internal")))

    assert app.compose.shown_texts(surface) == []


def draft_menu(app: ComposeApp) -> FakeElement:
    bar = app.rig.root.attributes["AXMenuBar"]
    assert isinstance(bar, FakeElement)
    return next(node for node in bar.children if node.attributes.get("AXTitle") == "Draft")


def sensitivity_item(app: ComposeApp) -> FakeElement:
    return next(
        node for node in walk(draft_menu(app)) if node.attributes.get("AXTitle") == "Sensitivity"
    )


def test_offered_labels_are_the_pickable_menu_paths() -> None:
    app, surface = opened()

    assert app.compose.offered_labels(surface) == (
        ("General",),
        ("Confidential", "Internal"),
        ("Confidential", "Partners"),
    )


def test_labels_are_unknown_while_no_draft_menu_shows() -> None:
    app, surface = opened()
    draft_menu(app).remove()

    assert app.compose.offered_labels(surface) is None


def test_labels_are_unknown_while_the_sensitivity_menu_is_empty() -> None:
    app, surface = opened()
    for submenu in list(sensitivity_item(app).children):
        submenu.remove()

    assert app.compose.offered_labels(surface) is None


def test_labels_are_unknown_while_the_mail_still_shows_its_sensitivity_button() -> None:
    app, surface = opened()
    sensitivity_item(app).remove()

    assert app.compose.offered_labels(surface) is None


def test_an_outlook_without_any_sensitivity_control_offers_no_labels() -> None:
    app, surface = opened()
    sensitivity_item(app).remove()
    named(app.windows[-1], "Sensitivity").remove()
    draft_menu(app).children[0].add(menu_item("Encrypt"))

    assert app.compose.offered_labels(surface) == ()


def test_only_the_text_with_a_tooltip_is_taken_for_a_label() -> None:
    app, surface = opened()
    compose = app.windows[-1]
    compose.add(element("AXStaticText", AXValue="Draft saved just now"))
    compose.add(element("AXStaticText", AXValue="From:"))
    compose.add(element("AXStaticText", AXValue="Board only", AXHelp="Board members"))
    compose.add(
        element("AXStaticText", AXValue="plan.pdf", AXHelp="plan.pdf", AXIdentifier="_NS:78")
    )

    assert app.compose.label_texts(surface) == ["Board only"]


def inline_draft(app: ComposeApp) -> FakeElement:
    main = app.windows[0]
    created = compose_window(app)
    draft = element("AXGroup", *list(created.children))
    main.add(draft)
    return draft


def test_a_draft_that_a_remembered_selection_opens_is_left_before_a_new_mail() -> None:
    app = build()
    row = element("AXRow", element("AXCell", AXDescription="  Alice Example, Re: Atlas,  9:15,  "))
    table = element("AXTable", row, AXDescription="Message List", AXRows=[row])
    table.attributes["AXSelectedRows"] = [row]
    app.windows[0].add(element("AXScrollArea", table))
    draft = inline_draft(app)

    def deselect(value: object) -> None:
        if value is False:
            table.attributes["AXSelectedRows"] = []
            draft.remove()

    row.on_set["AXSelected"] = deselect

    surface = app.compose.open_new()

    assert surface.inline is False
    assert app.rig.backend.sets_of("AXSelected") == [False]


def test_a_draft_that_stays_open_blocks_a_new_mail() -> None:
    app = build()
    inline_draft(app)

    with pytest.raises(ComposeBusyError, match="already open"):
        app.compose.open_new()


def test_a_thread_with_an_unfinished_draft_says_so() -> None:
    app, parts, row = reply_screen(HeaderSpec())

    def show_draft(_value: object) -> None:
        parts.pane.remove()
        inline_draft(app)

    row.on_set["AXSelected"] = show_draft

    with pytest.raises(ComposeBusyError, match="unfinished draft"):
        app.compose.open_reply(Node(role="AXRow", handle=row), ReplyKind.REPLY, original())


def test_a_draft_that_shows_after_a_discard_is_never_touched() -> None:
    app = build()
    main = app.windows[0]
    toolbar = element(
        "AXGroup",
        element("AXButton", AXDescription="Send", AXHelp="Send the message"),
        element("AXButton", AXDescription="Discard", AXHelp="Discard this draft"),
    )
    editor = element("AXGroup", element("AXTextArea", AXValue=""), AXDescription="Editor")
    other = element("AXGroup", element("AXTextArea", AXValue="Mine"), AXDescription="Editor")
    main.add(toolbar, editor)
    [surface] = app.compose.surfaces()

    editor.remove()
    main.add(other)

    assert surface.handle is main
    assert app.compose.is_open(surface) is False
    assert len(app.compose.stray_surfaces([surface])) == 1
    assert app.compose.discard(surface) is False
    assert app.rig.backend.actions_of("AXPress") == []


def test_only_the_old_text_is_replaced_in_a_draft() -> None:
    app, surface = opened()
    area = body_area(app)
    area.attributes["AXValue"] = f"Old text{SIGNATURE}"
    paste_into(app, area)

    app.compose.replace_text(surface, "Old text", "New text")

    assert app.compose.body(surface) == f"New text{SIGNATURE}"


def test_a_draft_whose_text_moved_is_not_typed_into() -> None:
    app, surface = opened()

    with pytest.raises(ComposeError, match="changed while it was open"):
        app.compose.replace_text(surface, "Old text", "New text")

    assert app.events.presses == []


class DraftList:
    def __init__(self, *subjects: str) -> None:
        self.app = build()
        self.rows = [self._row(subject) for subject in subjects]
        self.table = element(
            "AXTable", *self.rows, AXDescription="Message List", AXRows=list(self.rows)
        )
        self.app.windows[0].add(element("AXScrollArea", self.table))
        self.editor: FakeElement | None = None
        for row, subject in zip(self.rows, subjects, strict=True):
            row.on_set["AXSelected"] = self._chooser(row, subject)

    def _row(self, subject: str) -> FakeElement:
        return element("AXRow", element("AXCell", AXDescription=label_of(subject)))

    def _chooser(self, row: FakeElement, subject: str) -> Callable[[object], None]:
        def choose(value: object) -> None:
            self.table.attributes["AXSelectedRows"] = [row] if value is True else []
            self.show(subject if value is True else "")

        return choose

    def show(self, subject: str) -> None:
        if self.editor is not None:
            self.editor.remove()
            self.editor = None
        if subject:
            self.editor = inline_draft(self.app)
            named(self.editor, "Subject").attributes["AXValue"] = subject
            area = next(n for n in walk(self.editor) if n.attributes.get("AXRole") == "AXTextArea")
            area.attributes["AXValue"] = f"Hello{SIGNATURE}"

    def node(self, index: int, subject: str) -> Node:
        return Node(role="AXRow", description=label_of(subject), handle=self.rows[index])


def label_of(subject: str) -> str:
    return f"  Jane Doe, {subject},     9:15,        Hello Jane Doe"


def test_opening_a_draft_selects_it_and_leaving_it_never_presses_discard() -> None:
    drafts = DraftList("Office check")

    surface = drafts.app.compose.open_draft(drafts.node(0, "Office check"))
    left = drafts.app.compose.leave(surface)

    assert surface.inline is True
    assert left is True
    assert drafts.app.rig.backend.sets_of("AXSelected") == [True, False]
    assert drafts.app.rig.backend.actions_of("AXPress") == []


def test_the_draft_a_folder_remembers_is_not_taken_for_the_chosen_one() -> None:
    drafts = DraftList("First", "Second")
    drafts.show("First")
    drafts.rows[1].on_set["AXSelected"] = lambda _value: None

    with pytest.raises(ComposeError, match="did not open the draft"):
        drafts.app.compose.open_draft(drafts.node(1, "Second"))


def test_a_draft_that_was_left_open_without_a_selection_makes_way_for_the_chosen_one() -> None:
    drafts = DraftList("First", "Second")
    drafts.show("First")

    surface = drafts.app.compose.open_draft(drafts.node(1, "Second"))

    assert drafts.app.compose.subject(surface) == "Second"


def test_a_row_is_shown_only_when_its_own_mail_is_on_screen() -> None:
    drafts = DraftList("First", "Second")
    drafts.show("First")
    drafts.rows[1].on_set["AXSelected"] = lambda _value: None

    with pytest.raises(ElementNotFoundError, match="chosen row"):
        drafts.app.compose.show_row(drafts.node(1, "Second"))


def test_a_recipient_field_is_emptied_before_it_is_written_again() -> None:
    app, surface = opened()
    app.compose.add_recipient(surface, RecipientField.TO, "bob@example.com")
    field = named(app.windows[-1], "To Recipients")
    box = field.parent
    assert isinstance(box, FakeElement)

    def clear(value: object) -> None:
        for token in [kid for kid in box.children if kid is not field]:
            token.remove()

    field.on_set["AXValue"] = clear

    app.compose.clear_recipients(surface, RecipientField.TO)

    assert app.compose.recipients(surface, RecipientField.TO).tokens == ()


def test_the_subject_is_typed_into_the_focused_field_because_outlook_ignores_a_set_value() -> None:
    app, surface = opened()
    field = named(app.windows[-1], "Subject")
    field.attributes["AXValue"] = "Old subject"
    field.on_set["AXSelectedText"] = lambda value: field.attributes.update(AXValue=value)

    app.compose.set_subject(surface, "New subject")

    assert app.compose.subject(surface) == "New subject"
    assert app.rig.backend.sets_of("AXValue") == []
    assert app.rig.backend.sets_of("AXSelectedTextRange") == [(0, len("Old subject"))]


def test_a_selected_row_with_an_empty_pane_is_selected_again() -> None:
    drafts = DraftList("First")
    row = drafts.rows[0]
    choose = row.on_set["AXSelected"]
    drafts.table.attributes["AXSelectedRows"] = [row]

    def only_after_a_change(value: object) -> None:
        if value is True and drafts.table.attributes["AXSelectedRows"] == [row]:
            return
        choose(value)

    row.on_set["AXSelected"] = only_after_a_change

    drafts.app.compose.show_row(drafts.node(0, "First"))

    assert drafts.app.rig.backend.sets_of("AXSelected") == [False, True]


def row_of(subject: str, preview: str) -> Node:
    return Node(role="AXRow", description=f"  Jane Doe, {subject},     9:15,        {preview}")


@pytest.mark.parametrize(
    ("subject", "body", "same"),
    [
        ("Plan", "Hi Bob,\n\nFirst text.\n\u200bJane\xa0Doe", True),
        ("Plan", "", False),
        ("", "Hi Bob,\n\nFirst text.", True),
        ("Plan", "Hi Bob,\n\nSecond text.", False),
        ("Pla", "Hi Bob,\n\nFirst text.", False),
        ("Plan", "Hi Bob,\n\nFirst text. Jane Doe wrote more than the row", False),
        ("", "", False),
    ],
)
def test_a_draft_is_matched_by_its_whole_subject_and_the_start_of_its_text(
    subject: str, body: str, same: bool
) -> None:
    assert names_mail(row_of("Plan", "Hi Bob, First text. Jane Doe"), subject, body) is same


def on_new_mail(app: ComposeApp, act: Callable[[], object]) -> None:
    bar = app.rig.root.attributes["AXMenuBar"]
    assert isinstance(bar, FakeElement)
    item = next(
        node
        for node in walk(bar)
        if node.attributes.get("AXTitle") == "Mail"
        and node.attributes.get("AXMenuItemCmdModifiers") == 0
    )
    opened_before = item.actions["AXPress"]

    def press() -> int:
        act()
        opened_before()
        return 0

    item.actions["AXPress"] = press


def owner_draft(app: ComposeApp, subject: str = "Mine") -> FakeElement:
    draft = inline_draft(app)
    named(draft, "Subject").attributes["AXValue"] = subject
    return draft


def test_a_remembered_draft_that_loads_late_is_never_taken_for_the_new_mail() -> None:
    app = build()
    on_new_mail(app, lambda: owner_draft(app))

    surface = app.compose.open_new()

    assert surface.inline is False
    assert surface.handle is app.windows[-1]


@pytest.mark.parametrize("subject", ["Mine", ""])
def test_a_late_draft_without_a_new_mail_is_left_alone(subject: str) -> None:
    app = build()
    row = element("AXRow", element("AXCell", AXDescription=label_of("Mine")))
    table = element("AXTable", row, AXDescription="Message List", AXRows=[row])
    app.windows[0].add(element("AXScrollArea", table))

    def load() -> int:
        owner_draft(app, subject)
        table.attributes["AXSelectedRows"] = [row]
        return 0

    bar = app.rig.root.attributes["AXMenuBar"]
    assert isinstance(bar, FakeElement)
    for node in walk(bar):
        if node.attributes.get("AXTitle") == "Mail":
            node.actions["AXPress"] = load

    with (
        pytest.raises(ComposeBusyError, match="already open"),
        ComposeSession(app.compose, app.compose.open_new, app.rig.app.waiter) as session,
    ):
        session.require_empty_body()

    pressed = [node.attributes.get("AXDescription") for node in pressed_buttons(app)]
    assert "Discard" not in pressed


def pressed_buttons(app: ComposeApp) -> list[FakeElement]:
    return [
        node
        for node in app.rig.backend.actions_of("AXPress")
        if isinstance(node, FakeElement) and node.attributes.get("AXRole") == "AXButton"
    ]


def scheduled_pane(subject: str, body: str = "Hello Jane Doe") -> FakeElement:
    return message_pane(HeaderSpec(subject=subject, body=(body,), sent="Today at 9:15")).pane


@pytest.mark.parametrize(
    ("shown", "row_subject", "preview"),
    [
        ("Update", "Update 2", "Hello Jane Doe"),
        ("Update", "Other", "Hello, Update, Jane Doe"),
        ("Update", "Update", "Another text"),
        ("2", "Update 2", "Hello Jane Doe"),
    ],
)
def test_a_pane_that_keeps_another_mail_is_not_the_chosen_row(
    shown: str, row_subject: str, preview: str
) -> None:
    app = build()
    row = element("AXRow")
    app.windows[0].add(element("AXSplitGroup", scheduled_pane(shown)))
    node = Node(
        role="AXRow",
        description=f"  Jane Doe, {row_subject},     9:15,        {preview}",
        handle=row,
    )

    with pytest.raises(ElementNotFoundError, match="chosen row"):
        app.compose.show_row(node)


def test_the_mail_of_the_chosen_row_is_accepted_with_its_time() -> None:
    app = build()
    app.windows[0].add(element("AXSplitGroup", scheduled_pane("Update")))

    app.compose.show_row(
        Node(role="AXRow", description=label_of("Update"), handle=element("AXRow"))
    )

    assert app.compose.shown_clock() == "9:15"


def test_an_editor_that_stays_from_an_earlier_draft_is_not_the_chosen_draft() -> None:
    drafts = DraftList("Same", "Same")
    drafts.show("Same")
    drafts.rows[1].on_set["AXSelected"] = lambda _value: None

    with pytest.raises(ComposeError, match="recipients do not prove"):
        drafts.app.compose.open_draft(drafts.node(1, "Same"))


@pytest.mark.parametrize(
    ("head", "people", "same"),
    [
        ("Bob Sample", [RecipientToken("Bob Sample, bob@example.com", "bob@example.com")], True),
        ("Bob Sample", [RecipientToken("bob@example.com, Away", "bob@example.com")], True),
        ("Alice", [RecipientToken("Bob Sample, bob@example.com", "bob@example.com")], False),
        ("(no recipient)", [RecipientToken("bob@example.com", "bob@example.com")], False),
        ("(no recipient)", [], True),
    ],
)
def test_the_people_of_a_row_must_not_contradict_the_mail(
    head: str, people: list[RecipientToken], same: bool
) -> None:
    row = Node(role="AXRow", description=f"  {head}, Plan,     9:15,        Hello")

    assert names_mail(row, "Plan", "Hello", people) is same


def test_labels_are_read_only_after_the_own_window_has_the_menus() -> None:
    app, surface = opened()
    app.windows[-1].attributes["AXMain"] = False

    app.compose.offered_labels(surface)

    assert app.windows[-1].attributes["AXMain"] is True


@pytest.mark.parametrize(
    ("subject", "body", "same"),
    [
        ("Re: Plan", "Restricted - internal\n\nHi Bob, the plan is attached", True),
        ("Plan", "Restricted - internal\n\nHi Bob, the plan is attached", True),
        ("Plan 2", "Hi Bob, the plan is attached", False),
        ("Re: Plan", "Hi Bob, the budget is attached", False),
        ("Plan", "Restricted - internal\n\nHi", False),
    ],
)
def test_a_label_line_and_a_reply_prefix_do_not_hide_the_mail(
    subject: str, body: str, same: bool
) -> None:
    row = Node(
        role="AXRow", description="  Bob, Plan,     9:15,        Hi Bob, the plan is attached"
    )

    assert names_mail(row, subject, body) is same


def test_a_row_that_the_list_rebuilt_is_selected_again() -> None:
    drafts = DraftList("Office check")
    old = Node(role="AXRow", description=label_of("Office check"), handle=element("AXRow"))
    handle = old.handle
    assert isinstance(handle, FakeElement)

    def gone(_value: object) -> None:
        raise AxActionError("setting AXSelected failed (error -25202)")

    handle.on_set["AXSelected"] = gone

    assert drafts.app.compose.open_draft(old).inline


def test_a_draft_with_files_may_take_some_seconds_to_load() -> None:
    drafts = DraftList("Office check")
    clock = drafts.app.rig.clock

    def load(value: object) -> None:
        drafts.table.attributes["AXSelectedRows"] = [drafts.rows[0]] if value is True else []
        drafts.show("")
        clock.alarms = [(clock.now + 6.0, lambda: drafts.show("Office check"))] if value else []

    drafts.rows[0].on_set["AXSelected"] = load

    assert drafts.app.compose.open_draft(drafts.node(0, "Office check")).inline


@pytest.mark.parametrize(
    ("sent", "twin", "shown"),
    [
        ("Today at 9:15", False, True),
        ("Today at 9:20", False, False),
        ("Today at 9:15", True, False),
    ],
)
def test_a_mail_without_readable_text_is_known_by_its_own_time(
    sent: str, twin: bool, shown: bool
) -> None:
    app = build()
    pane = message_pane(HeaderSpec(subject="Update", body=None, sent=sent)).pane
    rows = [
        element("AXRow", element("AXCell", AXDescription=label_of("Update")))
        for _ in range(2 if twin else 1)
    ]
    table = element("AXTable", *rows, AXDescription="Message List", AXRows=rows)
    app.windows[0].add(element("AXScrollArea", table), element("AXSplitGroup", pane))

    node = Node(role="AXRow", description=label_of("Update"), handle=rows[0])

    assert app.compose.shows_row(node) is shown


def test_a_draft_that_outlook_keeps_open_is_accepted_when_it_has_no_twin() -> None:
    drafts = DraftList("Office check", "Other")
    drafts.show("Office check")
    drafts.rows[0].on_set["AXSelected"] = lambda _value: None

    assert drafts.app.compose.open_draft(drafts.node(0, "Office check")).inline


def token(name: str, address: str) -> RecipientToken:
    return RecipientToken(f"{name}, {address}" if name else f"{address}, Available", address)


ALICE = token("Alice Smith", "alice@example.com")
BOB = token("Bob Ray", "bob@example.com")
CAROL = token("Carol Reed", "carol@example.com")


@pytest.mark.parametrize(
    ("head", "people", "same"),
    [
        ("Alice Jones", [ALICE], False),
        ("Bob Ray", [ALICE], False),
        ("bob@example.com", [ALICE], False),
        ("alice@example.com", [ALICE], True),
        ("Smith, Alice", [ALICE], True),
        ("Smith, Alice, Ray, Bob", [BOB, ALICE], True),
        ("Alice Smith, Bob Ray", [ALICE, BOB], True),
        ("Alice Smith, Zed Moss", [ALICE, BOB], False),
        ("Alice, Bob", [ALICE, BOB], True),
        ("Alice Smith, +2", [ALICE, BOB, CAROL], True),
        ("Zed Moss, +2", [ALICE, BOB, CAROL], False),
        ("Alice Smith", [token("", "alice@example.com")], True),
    ],
)
def test_a_row_belongs_to_a_mail_only_with_the_whole_names_or_the_address(
    head: str, people: list[RecipientToken], same: bool
) -> None:
    row = Node(role="AXRow", description=f"  {head}, Plan,     9:15,        Hello")

    assert names_mail(row, "Plan", "Hello", people) is same


class PeopleRows:
    def __init__(self, *heads: str) -> None:
        self.app = build()
        self.rows = [
            element("AXRow", element("AXCell", AXDescription=people_label(head))) for head in heads
        ]
        self.table = element(
            "AXTable", *self.rows, AXDescription="Message List", AXRows=list(self.rows)
        )
        self.app.windows[0].add(element("AXScrollArea", self.table))

    def node(self, index: int) -> Node:
        handle = self.rows[index]
        description = handle.children[0].attributes["AXDescription"]
        return Node(role="AXRow", description=str(description), handle=handle)

    def show_draft_to(self, *people: str) -> None:
        editor = inline_draft(self.app)
        named(editor, "Subject").attributes["AXValue"] = "Plan"
        area = next(n for n in walk(editor) if n.attributes.get("AXRole") == "AXTextArea")
        area.attributes["AXValue"] = f"Hello{SIGNATURE}"
        box = named(editor, "To Recipients").parent
        assert isinstance(box, FakeElement)
        for person in people:
            box.add(element("AXButton", AXDescription=person))

    def show_mail_to(self, *people: str) -> None:
        spec = HeaderSpec(subject="Plan", body=("Hello Jane Doe",), sent="Today at 9:15", to=people)
        self.app.windows[0].add(element("AXSplitGroup", message_pane(spec).pane))


def people_label(head: str) -> str:
    return f"  {head}, Plan,     9:15,        Hello Jane Doe"


@pytest.mark.parametrize("other", ["bob@example.com", "Alice Jones", "Bob Ray"])
def test_a_draft_to_somebody_else_that_stays_on_screen_is_not_opened(other: str) -> None:
    screen = PeopleRows("Alice Smith", other)
    screen.show_draft_to("Alice Smith, alice@example.com")

    with pytest.raises(ComposeError, match="did not open the draft"):
        screen.app.compose.open_draft(screen.node(1))


@pytest.mark.parametrize("other", ["bob@example.com", "Alice Jones", "Bob Ray"])
def test_a_scheduled_mail_to_somebody_else_that_stays_on_screen_is_not_shown(other: str) -> None:
    screen = PeopleRows("Alice Smith", other)
    screen.show_mail_to("Alice Smith, alice@example.com, Away")

    with pytest.raises(ElementNotFoundError, match="chosen row"):
        screen.app.compose.show_row(screen.node(1))


def test_a_shortened_row_with_a_double_is_refused_with_the_reason() -> None:
    screen = PeopleRows("Alice Smith, +2", "Alice Smith, +2")
    screen.show_mail_to(
        "Alice Smith, alice@example.com", "Bob Ray, bob@example.com", "Dan Fox, dan@example.com"
    )

    with pytest.raises(ElementNotFoundError, match="recipients do not prove"):
        screen.app.compose.show_row(screen.node(1))


@pytest.mark.parametrize("head", ["Jane Doe", "Jane Doe, +2"])
def test_a_row_without_a_double_is_proven_by_the_list(head: str) -> None:
    screen = PeopleRows(head)
    screen.show_mail_to("jane@example.com, Available")

    screen.app.compose.show_row(screen.node(0))


def test_a_mail_that_loads_into_an_empty_pane_is_the_chosen_one() -> None:
    screen = PeopleRows("Jane Doe", "Jane Doe")
    screen.rows[1].on_set["AXSelected"] = lambda value: (
        screen.show_mail_to("jane@example.com, Available") if value is True else None
    )

    screen.app.compose.show_row(screen.node(1))


def test_a_name_with_the_last_name_first_is_read_from_the_pane() -> None:
    screen = PeopleRows("Smith, Alice", "Smith, Alan")
    screen.show_mail_to("Smith, Alice, alice@example.com, Away")

    screen.app.compose.show_row(screen.node(0))
    with pytest.raises(ElementNotFoundError):
        screen.app.compose.show_row(screen.node(1))


def owner_window(app: ComposeApp) -> FakeElement:
    created = compose_window(app)
    named(created, "Subject").attributes["AXValue"] = "Mine"
    app.windows.append(created)
    app.rig.root.attributes["AXWindows"] = list(app.windows)
    return created


def test_a_window_of_the_owner_is_never_taken_for_the_new_mail() -> None:
    app = build()
    own: list[FakeElement] = []
    on_new_mail(app, lambda: own.append(owner_window(app)))

    surface = app.compose.open_new()

    assert surface.handle is app.windows[-1]
    assert surface.handle is not own[0]


def test_a_lone_window_of_the_owner_is_left_alone() -> None:
    app = build()
    bar = app.rig.root.attributes["AXMenuBar"]
    assert isinstance(bar, FakeElement)
    for node in walk(bar):
        if node.attributes.get("AXTitle") == "Mail":
            node.actions["AXPress"] = lambda: 0 if owner_window(app) else 1

    with (
        pytest.raises(ComposeBusyError, match="left alone"),
        ComposeSession(app.compose, app.compose.open_new, app.rig.app.waiter),
    ):
        pytest.fail("the body must not run")

    assert pressed_buttons(app) == []


@pytest.mark.parametrize("delay", [0.0, 1.3, 3.0])
def test_a_new_window_is_taken_before_and_after_its_card_arrives(delay: float) -> None:
    app = build()
    clock = app.rig.clock

    def card_later() -> None:
        area = body_area(app)
        area.attributes["AXValue"] = "\n"
        clock.alarms = [(clock.now + delay, lambda: area.attributes.update(AXValue=SIGNATURE))]

    bar = app.rig.root.attributes["AXMenuBar"]
    assert isinstance(bar, FakeElement)
    item = next(
        node
        for node in walk(bar)
        if node.attributes.get("AXTitle") == "Mail"
        and node.attributes.get("AXMenuItemCmdModifiers") == 0
    )
    opened_before = item.actions["AXPress"]

    def press() -> int:
        opened_before()
        card_later()
        return 0

    item.actions["AXPress"] = press

    assert app.compose.open_new().handle is app.windows[-1]


def test_the_sender_is_read_from_the_account_picker() -> None:
    app, surface = opened()
    app.windows[-1].add(
        element(
            "AXPopUpButton",
            AXIdentifier="accountPicker",
            AXValue="Jane Doe (jane@example.com)",
        )
    )

    assert app.compose.sender(surface) == "Jane Doe"
