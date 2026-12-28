from __future__ import annotations

from dataclasses import dataclass

import pytest
from fakes.ax_backend import FakeElement, element
from fakes.events import RecordingEvents
from fakes.outlook_panes import HeaderSpec, invitation_parts, message_pane
from fakes.trees import AppRig, app_rig, menu_bar, menu_item, outlook_main_window, window

from office_mcp.features.outlook.ax import AxOutlook
from office_mcp.features.outlook.reading import parse_email, parse_header
from office_mcp.features.outlook.window import OutlookMode, OutlookModule
from office_mcp.shared.errors import ActionNotVerifiedError
from office_mcp.shared.menus import PopupMenus
from office_mcp.shared.node import Node
from office_mcp.shared.windows import WindowLocator

ROW = "  Alice Example, Atlas part {n},     Yesterday,        Numbers attached"
LOAD_MORE = "Load more conversations"
BANNER = "jane@example.com: Something went wrong. Please sign in again for this account."


@dataclass
class PaneScreen:
    rig: AppRig
    outlook: AxOutlook
    main: FakeElement
    table: FakeElement
    events: RecordingEvents


def message_row(description: str) -> FakeElement:
    return element("AXRow", element("AXCell", element("AXGroup"), AXDescription=description))


def pane_screen(count: int, *kids: FakeElement, tail: tuple[str, ...] = ()) -> PaneScreen:
    rows = [message_row(ROW.format(n=n)) for n in range(count)]
    rows += [message_row(description) for description in tail]
    table = element("AXTable", *rows, AXDescription="Message List", AXRows=rows, AXSelectedRows=[])
    field = element("AXTextField", AXDescription="Search", AXValue="")
    main = outlook_main_window(
        element("AXGroup", field), element("AXSplitGroup", element("AXScrollArea", table), *kids)
    )
    rig = app_rig(main)
    events = RecordingEvents()
    outlook = AxOutlook(
        rig.app, WindowLocator(rig.app), PopupMenus(rig.app, events, rig.app.waiter), events
    )
    return PaneScreen(rig, outlook, main, table, events)


def cost(screen: PaneScreen, work: object) -> int:
    assert callable(work)
    before = screen.rig.backend.copies
    work()
    return screen.rig.backend.copies - before


@pytest.mark.parametrize("name", ["reading_pane", "dismiss_known_popovers", "status_labels"])
def test_lookups_never_walk_the_message_rows(name: str) -> None:
    short = pane_screen(2, message_pane(HeaderSpec()).pane)
    long = pane_screen(400, message_pane(HeaderSpec()).pane)
    short.outlook.mode()
    long.outlook.mode()

    assert cost(long, getattr(long.outlook, name)) == cost(short, getattr(short.outlook, name))


def test_the_open_message_is_read_with_its_time_stamp_and_people() -> None:
    screen = pane_screen(3, message_pane(HeaderSpec()).pane)

    pane = screen.outlook.reading_pane()
    email = parse_email(pane) if pane is not None else None

    assert email is not None
    assert email.subject == "Re: Project Atlas budget"
    assert email.sent == "Yesterday at 14:35"
    assert email.sender is not None and email.sender.email == "alice@example.com"
    assert email.body == "Hi Jane\nNumbers attached."


def test_the_header_can_be_read_without_the_body() -> None:
    screen = pane_screen(3, message_pane(HeaderSpec()).pane)

    pane = screen.outlook.reading_pane(with_body=False)

    assert pane is not None
    assert pane.find(lambda node: node.role == "AXWebArea") is None
    assert pane.find(lambda node: node.title == "Reply all") is not None


def test_an_open_invitation_is_read_with_its_sent_time_and_not_its_meeting_time() -> None:
    screen = pane_screen(3, *invitation_parts())

    pane = screen.outlook.reading_pane()
    email = parse_email(pane) if pane is not None else None

    assert email is not None
    assert email.subject == "RE: Project Atlas review"
    assert email.sent == "Monday, 19 October 2026 at 12:21"
    assert email.sender is not None and email.sender.email == "alice@example.com"
    assert [person.email for person in email.recipients["required"]] == [
        "jane@example.com",
        "sam@example.com",
    ]
    assert [person.email for person in email.recipients["optional"]] == ["dan@example.com"]
    assert email.hidden_recipients == {"optional": 7}
    assert email.body == "Dear all,\nAgenda below."


def test_the_meeting_time_is_never_taken_for_the_sent_time() -> None:
    when = "Tuesday, 27 October 2026 at 14:00 - 14:30."
    header = Node(
        role="AXScrollArea",
        children=(
            Node(role="AXUnknown", title=f"When: {when}", value=when),
            Node(role="AXStaticText", value="Monday, 19 October 2026 at 12:21"),
        ),
    )

    assert parse_header(header)[3] == "Monday, 19 October 2026 at 12:21"


def test_the_header_of_an_open_invitation_can_be_read_without_the_body() -> None:
    screen = pane_screen(3, *invitation_parts())

    pane = screen.outlook.reading_pane(with_body=False)

    assert pane is not None
    assert pane.find(lambda node: node.role == "AXWebArea" and bool(node.children)) is None


def test_hidden_recipients_are_shown_through_the_link_next_to_the_count() -> None:
    spec = HeaderSpec(
        hidden_to=("Omar Haddad, omar@example.com",),
        cc=("Bob Sample, bob@example.com", "Alex Example, alex@example.com"),
    )
    parts = message_pane(spec)
    screen = pane_screen(3, parts.pane)
    folded = screen.outlook.reading_pane()
    assert folded is not None
    before = parse_email(folded)

    assert screen.outlook.show_all_recipients() is True
    unfolded = screen.outlook.reading_pane()
    assert unfolded is not None
    after = parse_email(unfolded)

    assert before is not None and before.hidden_recipients == {"to": 3}
    assert screen.rig.backend.actions_of("AXPress") == [parts.link]
    assert after is not None and after.hidden_recipients == {}
    assert [person.email for person in after.recipients["to"]] == [
        "jane@example.com",
        "omar@example.com",
    ]
    assert [person.email for person in after.recipients["cc"]] == [
        "bob@example.com",
        "alex@example.com",
    ]


def test_nothing_is_pressed_when_every_recipient_is_already_shown() -> None:
    screen = pane_screen(3, message_pane(HeaderSpec()).pane)

    assert screen.outlook.show_all_recipients() is False
    assert screen.rig.backend.performed == []


def test_rows_are_read_in_chunks_until_there_are_enough() -> None:
    screen = pane_screen(500)
    sizes: list[int] = []

    def enough(nodes: list[Node]) -> bool:
        sizes.append(len(nodes))
        return len(nodes) > 50

    rows = screen.outlook.message_rows(enough)

    assert sizes == [30, 60]
    assert len(rows) == 60
    assert screen.outlook.message_count() == 500


def test_selection_is_read_from_the_list_and_not_row_by_row() -> None:
    screen = pane_screen(40)
    chosen = screen.table.children[7]
    screen.table.attributes["AXSelectedRows"] = [chosen]

    (selected,) = screen.outlook.selected_rows()

    assert selected.handle is chosen
    assert [node.selected for node in screen.outlook.message_rows()].index(True) == 7


def test_the_load_more_row_is_looked_for_only_at_the_end() -> None:
    plain = pane_screen(20)
    paged = pane_screen(20, tail=(LOAD_MORE,))

    assert plain.outlook.load_more_row() is None
    more = paged.outlook.load_more_row()
    assert more is not None and more.handle is paged.table.children[-1]


def test_no_key_is_pressed_when_the_message_list_does_not_take_the_keyboard() -> None:
    screen = pane_screen(3)
    screen.table.on_set["AXFocused"] = lambda _value: None

    with pytest.raises(ActionNotVerifiedError, match="no key was pressed"):
        screen.outlook.collapse_selected()

    assert screen.events.shortcuts() == []


def only_a_contact_window() -> tuple[AppRig, AxOutlook, FakeElement]:
    contact = window("Alice Example", AXSubrole="AXStandardWindow")
    main_item = menu_item("Main Window")
    bar = menu_bar(("File", [menu_item("New", menu_item("Mail"), main_item)]))
    rig = app_rig(contact, menu_bar=bar)
    events = RecordingEvents()
    outlook = AxOutlook(
        rig.app, WindowLocator(rig.app), PopupMenus(rig.app, events, rig.app.waiter), events
    )
    return rig, outlook, main_item


def test_a_main_window_is_opened_from_the_menu_when_only_a_contact_window_is_open() -> None:
    rig, outlook, main_item = only_a_contact_window()
    created = outlook_main_window()

    def open_main() -> None:
        rig.root.add(created)
        rig.root.attributes["AXWindows"] = [created]

    main_item.actions["AXPress"] = open_main

    assert outlook.window_title() == "Inbox • jane@example.com"
    assert rig.backend.actions_of("AXPress") == [main_item]
    assert rig.processes.launched == []


def test_the_account_is_remembered_while_another_module_hides_it() -> None:
    screen = pane_screen(1)

    assert screen.outlook.window_title() == "Inbox • jane@example.com"
    screen.main.attributes["AXTitle"] = "Org Explorer"

    assert screen.outlook.account() == "jane@example.com"


def test_leaving_org_explorer_waits_until_mail_is_really_shown() -> None:
    screen = pane_screen(1)
    screen.table.attributes["AXDescription"] = "People"
    screen.main.attributes["AXTitle"] = "Org Explorer"
    switcher = screen.main.children[0].children[0]

    def show_mail() -> None:
        screen.main.attributes["AXTitle"] = "Inbox • jane@example.com"
        screen.table.attributes["AXDescription"] = "Message List"

    switcher.actions["AXPress"] = show_mail
    assert screen.outlook.mode() is OutlookMode.OTHER

    screen.outlook.show_module(OutlookModule.MAIL)

    assert screen.outlook.mode() is OutlookMode.MAIL


def redrawn_banner(screen: PaneScreen, redraws: int, monkeypatch: pytest.MonkeyPatch) -> None:
    title_bar = screen.main.children[0]
    shown = [element("AXStaticText", AXValue=BANNER)]
    title_bar.add(shown[0], element("AXButton", AXDescription="Go Online"))
    copy = screen.rig.backend.copy
    reads: list[object] = []

    def redraw_after_the_first_look(target: object, name: str) -> tuple[int, object]:
        answer = copy(target, name)
        if target is shown[0] and name == "AXRole" and len(reads) < redraws:
            reads.append(target)
            shown[0].remove()
            shown[0].alive = False
            shown[0] = element("AXStaticText", AXValue=BANNER)
            title_bar.add(shown[0])
        return answer

    monkeypatch.setattr(screen.rig.backend, "copy", redraw_after_the_first_look)


@pytest.mark.parametrize("redraws", [1, 50])
def test_status_labels_survive_a_status_bar_that_is_redrawn_while_it_is_read(
    redraws: int, monkeypatch: pytest.MonkeyPatch
) -> None:
    screen = pane_screen(2)
    screen.outlook.mode()
    redrawn_banner(screen, redraws, monkeypatch)

    labels = screen.outlook.status_labels()

    assert "Go Online" in labels
    assert (BANNER in labels) is (redraws == 1)


def contacts_window() -> FakeElement:
    mail, people = (element("AXButton", AXHelp=name) for name in ("Mail", "People"))
    people.attributes["AXSelected"] = True
    contacts = element("AXTable", AXDescription="Contact List")
    listing = element("AXGroup", element("AXScrollArea", contacts), AXDescription="Contact List")
    screen = window(
        "Contacts • jane@example.com",
        element("AXGroup", mail, element("AXButton", AXHelp="Calendar"), people),
        element("AXSplitGroup", element("AXSplitGroup", element("AXSplitGroup", listing))),
        AXSubrole="AXStandardWindow",
    )

    def show_mail() -> None:
        screen.attributes["AXTitle"] = "Inbox • jane@example.com"
        listing.attributes["AXDescription"] = "Message List"

    mail.actions["AXPress"] = show_mail
    return screen


def test_the_people_window_is_not_taken_for_mail_and_mail_can_be_shown_from_it() -> None:
    rig = app_rig(contacts_window())
    events = RecordingEvents()
    outlook = AxOutlook(
        rig.app, WindowLocator(rig.app), PopupMenus(rig.app, events, rig.app.waiter), events
    )

    assert outlook.mode() is OutlookMode.OTHER
    assert outlook.shown_module() is OutlookModule.PEOPLE

    outlook.show_module(OutlookModule.MAIL)

    assert outlook.mode() is OutlookMode.MAIL


def test_an_empty_text_area_beside_the_message_is_skipped() -> None:
    shown = message_pane(HeaderSpec()).pane
    web = next(child for child in shown.children if child.attributes["AXRole"] == "AXWebArea")
    empty = element("AXWebArea", AXDescription="Reading Pane")
    empty.parent = shown
    shown.children.insert(shown.children.index(web), empty)
    screen = pane_screen(3, shown)

    pane = screen.outlook.reading_pane()
    email = parse_email(pane) if pane is not None else None

    assert email is not None and email.body == "Hi Jane\nNumbers attached."
