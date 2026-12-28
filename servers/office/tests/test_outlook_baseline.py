from __future__ import annotations

import pytest
from fakes.drivers import outlook_rig
from fakes.outlook_gateway import FakeOutlookGateway
from fakes.trees import folder_row, outlook_rows
from fakes.workspace import FakeWorkspace

from office_mcp.features.outlook.baseline import reach_mail_baseline
from office_mcp.features.outlook.rows import FolderLocator, SearchScope, SearchState
from office_mcp.features.outlook.window import FocusedTab, OutlookMode, OutlookModule
from office_mcp.shared.errors import CleanupError
from office_mcp.shared.scope import ScopeOptions

ROW = "  Alice Example, Project Atlas budget,     9:15 AM,        Numbers attached"
ARCHIVED_ROW = "  Dan Demo, Atlas minutes,     Yesterday,        Minutes attached"
OTHER_ROW = "  Bob Sample, Atlas newsletter,     Yesterday,        This week in Atlas"
FOLDERS = [folder_row("Inbox; 2 unread messages", handle="inbox"), folder_row("Archive")]
OWNER_APP = 100
READ = ScopeOptions(foreground=False)


def searching(front: bool, focused: bool) -> FakeOutlookGateway:
    gateway = FakeOutlookGateway(rows=outlook_rows(ROW), folders=FOLDERS)
    gateway.search = SearchState("lunch", SearchScope.MAILBOX)
    gateway.mode_value = OutlookMode.SEARCH
    gateway.front = front
    gateway.field_focused = focused
    return gateway


@pytest.mark.parametrize(("front", "focused"), [(False, False), (False, True), (True, False)])
def test_a_search_nobody_is_typing_in_is_left(front: bool, focused: bool) -> None:
    gateway = searching(front, focused)

    assert reach_mail_baseline(gateway) == ()

    assert gateway.visible_calls() == ["cancel_search"]
    assert gateway.mode_value is OutlookMode.MAIL


def test_a_search_the_owner_is_typing_in_is_not_touched() -> None:
    gateway = searching(front=True, focused=True)
    gateway.suggestions = 1

    assert reach_mail_baseline(gateway) == ()

    assert gateway.visible_calls() == []
    assert gateway.suggestions == 1


def test_text_the_owner_has_typed_without_searching_yet_is_not_touched() -> None:
    gateway = FakeOutlookGateway()
    gateway.typed = "quarterly"
    gateway.front = gateway.field_focused = True

    reach_mail_baseline(gateway)

    assert gateway.typed == "quarterly"


def test_an_empty_search_field_with_focus_is_not_an_owner_search() -> None:
    gateway = FakeOutlookGateway()
    gateway.front = gateway.field_focused = True
    gateway.suggestions = 1

    reach_mail_baseline(gateway)

    assert gateway.visible_calls() == ["close_suggestions"]


def test_leftover_popovers_suggestions_and_typed_text_are_cleared() -> None:
    gateway = FakeOutlookGateway()
    gateway.popovers = 1
    gateway.suggestions = 1
    gateway.typed = "alice"

    assert reach_mail_baseline(gateway) == ()

    assert gateway.visible_calls() == ["dismiss_popovers:1", "close_suggestions", "type_query:"]


def test_org_explorer_is_left_for_mail_but_the_calendar_is_not() -> None:
    explorer, calendar = FakeOutlookGateway(), FakeOutlookGateway()
    explorer.mode_value = OutlookMode.OTHER
    calendar.mode_value = OutlookMode.CALENDAR

    reach_mail_baseline(explorer)
    reach_mail_baseline(calendar)

    assert explorer.mode_value is OutlookMode.MAIL
    assert calendar.visible_calls() == []


def test_the_people_module_is_left_for_the_call_and_shown_again_afterwards() -> None:
    gateway = FakeOutlookGateway(rows=outlook_rows(ROW), folders=FOLDERS)
    gateway.mode_value = OutlookMode.OTHER
    gateway.module = OutlookModule.PEOPLE
    rig = outlook_rig(gateway, workspace=FakeWorkspace(frontmost=OWNER_APP))

    with rig.driver.scope(READ) as scope:
        assert gateway.mode() is OutlookMode.MAIL

    assert gateway.shown_module() is OutlookModule.PEOPLE
    assert scope.view_notes[-1] == "back to People"
    assert rig.driver.notices.take() == ()


class StuckSuggestions(FakeOutlookGateway):
    def close_search_suggestions(self) -> int:
        raise CleanupError("the Outlook search suggestions list stayed open")


def test_a_baseline_step_that_fails_is_a_warning_and_the_read_still_runs() -> None:
    gateway = StuckSuggestions(rows=outlook_rows(ROW), folders=FOLDERS)
    rig = outlook_rig(gateway, workspace=FakeWorkspace(frontmost=OWNER_APP))

    with rig.driver.scope(READ):
        rows = rig.driver.rows.rows(FolderLocator("Inbox"))

    assert len(rows) == 1
    warnings = rig.driver.notices.take()
    assert "not tidied up before this call" in warnings[0]
    assert "could not put the Outlook view back" in warnings[1]


def test_a_failed_read_still_raises_its_own_error() -> None:
    gateway = StuckSuggestions(rows=outlook_rows(ROW), folders=FOLDERS)
    rig = outlook_rig(gateway, workspace=FakeWorkspace(frontmost=OWNER_APP))

    with pytest.raises(ValueError, match="the read failed"), rig.driver.scope(READ):
        raise ValueError("the read failed")


def tabbed_gateway(tab: FocusedTab) -> FakeOutlookGateway:
    gateway = FakeOutlookGateway(rows=outlook_rows(ROW), folders=FOLDERS, tab=tab)
    gateway.tab_in_title = True
    gateway.tab_rows = {
        FocusedTab.FOCUSED: outlook_rows(ROW),
        FocusedTab.OTHER: outlook_rows(OTHER_ROW),
    }
    gateway.folder_rows_by_name = {"Archive": outlook_rows(ARCHIVED_ROW)}
    return gateway


def test_the_other_tab_of_the_inbox_is_put_back_with_its_folder_and_in_front() -> None:
    gateway = tabbed_gateway(FocusedTab.OTHER)
    desk = FakeWorkspace(frontmost=OWNER_APP)
    rig = outlook_rig(gateway, workspace=desk)
    assert gateway.window_title() == "Other Inbox • jane@example.com"

    with rig.driver.scope(READ):
        rig.driver.rows.rows(FolderLocator("Archive"))
        gateway.tab = FocusedTab.FOCUSED

    assert gateway.window_title() == "Other Inbox • jane@example.com"
    assert gateway.visible_calls()[-2:] == ["select:inbox", "switch_tab:other"]
    assert desk.activations[0] == rig.app.app.require_pid()
    assert desk.frontmost == OWNER_APP
    assert rig.driver.notices.take() == ()


def test_opening_the_inbox_from_its_other_tab_presses_nothing() -> None:
    gateway = tabbed_gateway(FocusedTab.OTHER)
    rig = outlook_rig(gateway)

    rows = rig.driver.rows.rows(FolderLocator("Inbox"))

    assert gateway.visible_calls() == []
    assert [row.summary.folder for row in rows] == ["Inbox"]
    assert [row.summary.view for row in rows] == ["other"]
