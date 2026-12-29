from __future__ import annotations

from dataclasses import replace
from pathlib import Path

import pytest
from fakes.ax_backend import FakeBackend, FakeProcesses
from fakes.clock import FakeClock
from fakes.drivers import fake_runtime
from fakes.lock import MemoryUiLock
from fakes.p1_mail import MailGateway, MailRig, PaneSpec, mail_rig, mail_row, reading_pane
from fakes.trees import folder_row, load_more_row, outlook_rows
from mcp.server.mcpserver.exceptions import ToolError

from office_mcp.features.outlook.driver import build_outlook_driver
from office_mcp.features.outlook.health import sign_in_problem
from office_mcp.features.outlook.mail.factory import build_mail
from office_mcp.features.outlook.mail.records import RESULT_CHARS, rendered_size
from office_mcp.features.outlook.mail.service import MailService
from office_mcp.features.outlook.mail.tools import MailTools
from office_mcp.features.outlook.rows import RefRegistry
from office_mcp.features.outlook.window import FocusedTab
from office_mcp.shared.errors import ToolDisabledError
from office_mcp.shared.node import Node
from office_mcp.shared.owner import Owner
from office_mcp.shared.registry import (
    EXPERIMENTAL_PREFIX,
    Effect,
    Stability,
    ToolGroup,
    annotations_for,
)
from office_mcp.shared.runner import Lazy, Runner
from office_mcp.shared.settings import Settings

ROW = mail_row("Alice Example", "Project Atlas budget", "9:15 AM", "Numbers attached")
READ_TOOLS = [
    "outlook_folders",
    "outlook_conversations",
    "outlook_read",
    "outlook_search",
    "outlook_people",
    "outlook_needs_reply",
    "outlook_follow_ups",
]


def settings(download_dir: Path | None = None) -> Settings:
    base = Settings.from_env({"OFFICE_MCP_TIMEZONE": "UTC"})
    return replace(base, download_dir=download_dir)


def tools_for(rig: MailRig, current: Settings | None = None) -> MailTools:
    runner = Runner(MemoryUiLock(), FakeClock(), 20, 10)
    mail: Lazy[MailService] = Lazy(lambda: rig.mail)
    return MailTools(runner, mail, Owner("Jane Doe"), current or settings())


def rig_with_mail() -> MailRig:
    gateway = MailGateway(
        rows=outlook_rows(ROW),
        folders=[
            folder_row("jane@example.com", level=0),
            folder_row("Inbox; 1 unread message", handle="inbox"),
            folder_row("Sent Items", handle="sent"),
        ],
    )
    gateway.panes["row0"] = reading_pane(PaneSpec(subject="Project Atlas budget"))
    gateway.tab_rows = {FocusedTab.FOCUSED: outlook_rows(ROW), FocusedTab.OTHER: []}
    gateway.folder_rows_by_name = {"Inbox": outlook_rows(ROW), "Sent Items": []}
    return mail_rig(gateway)


NEW_TOOLS = ["outlook_contact_save", "outlook_react"]


def test_default_specs_are_the_seven_read_tools() -> None:
    specs = [spec for spec in tools_for(rig_with_mail()).specs() if spec.name not in NEW_TOOLS]

    assert [spec.name for spec in specs] == READ_TOOLS
    assert {spec.group for spec in specs} == {ToolGroup.READ}
    assert {spec.stability for spec in specs} == {Stability.STABLE}
    effects = {spec.name: spec.effect for spec in specs}
    assert effects["outlook_read"] is Effect.MARKS_READ
    assert {effect for name, effect in effects.items() if name != "outlook_read"} == {Effect.READS}
    assert all(spec.function.__name__ == spec.name for spec in specs)


def test_save_attachment_appears_only_with_a_download_dir(tmp_path: Path) -> None:
    specs = tools_for(rig_with_mail(), settings(tmp_path)).specs()

    extra = specs[len(READ_TOOLS)]
    assert [spec.name for spec in specs] == [*READ_TOOLS, "outlook_save_attachment", *NEW_TOOLS]
    assert extra.group is ToolGroup.ORGANIZE
    assert extra.effect is Effect.WRITES_LOCAL
    assert extra.stability is Stability.STABLE
    assert not extra.description.startswith(EXPERIMENTAL_PREFIX)
    assert annotations_for(extra.effect).read_only_hint is False


def test_contacts_and_reactions_are_experimental_and_grouped_by_what_they_do() -> None:
    contact, react = tools_for(rig_with_mail()).specs()[-2:]

    assert (contact.name, react.name) == tuple(NEW_TOOLS)
    assert (contact.group, contact.effect) == (ToolGroup.ORGANIZE, Effect.WRITES_LOCAL)
    assert (react.group, react.effect) == (ToolGroup.SEND, Effect.SENDS)
    for spec in (contact, react):
        assert spec.stability is Stability.EXPERIMENTAL
        assert spec.description.startswith(EXPERIMENTAL_PREFIX)


def test_descriptions_have_no_long_dashes() -> None:
    for spec in tools_for(rig_with_mail(), settings(Path("/tmp/x"))).specs():
        assert chr(0x2013) not in spec.description
        assert chr(0x2014) not in spec.description


def test_tools_return_documented_records() -> None:
    rig = rig_with_mail()
    tools = tools_for(rig)

    folders = tools.outlook_folders()
    conversations = tools.outlook_conversations(view="both")
    email = tools.outlook_read(conversations["results"][0]["key"])
    needs = tools.outlook_needs_reply()
    follow = tools.outlook_follow_ups()
    found = tools.outlook_search("atlas")
    people = tools.outlook_people("al")

    assert folders["results"][1:] == [
        {
            "name": "Inbox",
            "path": "jane@example.com/Inbox",
            "level": 1,
            "unread": 1,
            "total": None,
            "unseen": None,
            "favorite": False,
        },
        {
            "name": "Sent Items",
            "path": "jane@example.com/Sent Items",
            "level": 1,
            "unread": 0,
            "total": None,
            "unseen": None,
            "favorite": False,
        },
    ]
    assert {"key", "folder", "view", "flagged", "replied", "forwarded"} <= set(
        conversations["results"][0]
    )
    assert {"messages", "attachments", "conversation", "body", "warnings"} <= set(email)
    assert needs["results"][0]["reason"] == "read, no reply yet"
    assert follow["results"] == []
    assert people["results"] == [
        {"name": "Alice Example", "email": "alice@example.com", "source": "recent_recipient"}
    ]
    envelope = {"count", "offset", "truncated", "next_offset", "warnings", "results", "source"}
    assert (conversations.pop("filter"), conversations.pop("category")) == (None, None)
    for page in (folders, conversations, needs, follow, people):
        assert set(page) == envelope
        assert page["count"] == len(page["results"])
        assert page["truncated"] is False and page["next_offset"] is None
    assert set(found) == {"query", "scope", "applied", "searched", *envelope}


def many_rows(count: int, preview: str = "Numbers attached") -> list[Node]:
    return outlook_rows(
        *(mail_row("Alice Example", f"Atlas part {n}", "9:15 AM", preview) for n in range(count))
    )


def test_a_cut_list_says_so_and_the_next_offset_continues_it() -> None:
    gateway = MailGateway(rows=many_rows(12))
    tools = tools_for(mail_rig(gateway))

    first = tools.outlook_conversations(limit=5)
    second = tools.outlook_conversations(limit=5, offset=first["next_offset"])
    third = tools.outlook_conversations(limit=5, offset=second["next_offset"])

    pages = [first, second, third]
    assert [page["truncated"] for page in pages] == [True, True, False]
    titles = [item["title"] for page in pages for item in page["results"]]
    assert titles == [f"Alice Example, Atlas part {n}" for n in range(12)]
    assert third["next_offset"] is None


def test_a_limited_list_reads_only_the_rows_it_needs() -> None:
    gateway = MailGateway(rows=many_rows(200))

    tools_for(mail_rig(gateway)).outlook_conversations(limit=5)

    assert gateway.rows_read == 10


def test_a_huge_list_is_cut_to_the_size_a_client_accepts() -> None:
    gateway = MailGateway(rows=many_rows(300, preview="Numbers attached " * 20))
    tools = tools_for(mail_rig(gateway))

    page = tools.outlook_conversations(limit=0)

    assert rendered_size(page) <= RESULT_CHARS
    assert page["truncated"] is True
    assert page["next_offset"] == page["count"] > 0
    rest = tools.outlook_conversations(limit=0, offset=page["next_offset"])
    assert rest["results"][0]["title"] == f"Alice Example, Atlas part {page['count']}"


def test_an_empty_page_with_older_mail_unloaded_never_sends_the_client_in_a_circle() -> None:
    gateway = MailGateway(rows=[*many_rows(3), load_more_row()])

    page = tools_for(mail_rig(gateway)).outlook_conversations(unread_only=True)

    assert (page["count"], page["truncated"], page["next_offset"]) == (0, True, None)
    assert "load_more" in page["warnings"][0]


def test_a_long_mail_is_paged_and_one_message_can_be_read_in_full() -> None:
    gateway = MailGateway(rows=outlook_rows(ROW))
    long_text = "numbers " * 4000
    gateway.panes["row0"] = reading_pane(
        PaneSpec(
            subject="Project Atlas budget",
            body=(
                "Numbers attached.",
                "From: Omar Haddad <omar@example.com>",
                "Sent: Monday, October 19, 2026 4:10 PM",
                "To: Alice Example <alice@example.com>",
                "Subject: Atlas review",
                long_text.strip(),
            ),
        )
    )
    tools = tools_for(mail_rig(gateway))

    whole_mail = tools.outlook_read("budget", max_body=100000)
    assert rendered_size(whole_mail) <= RESULT_CHARS
    assert whole_mail["truncated"] is True
    rest = tools.outlook_read("budget", body_offset=whole_mail["next_body_offset"])
    assert rest["truncated"] is False
    assert len(whole_mail["body"]) + len(rest["body"]) == whole_mail["body_length"]

    listed = tools.outlook_read("budget", max_body=100)
    assert [part["number"] for part in listed["messages"]] == [1, 2]
    second = tools.outlook_read("budget", message=2, max_body=1000)
    assert second["message"]["from"] == "Omar Haddad <omar@example.com>"
    assert second["body"].startswith("numbers numbers")
    assert second["truncated"] is True
    assert second["body_length"] >= len(long_text.strip())
    assert rendered_size(second) < 5000


def test_asking_for_a_message_the_thread_does_not_have_is_an_error() -> None:
    with pytest.raises(ToolError, match="no message number 7"):
        tools_for(rig_with_mail()).outlook_read("budget", message=7)


def test_every_read_carries_the_sign_in_warning_once() -> None:
    rig = rig_with_mail()
    warning = sign_in_problem("jane@example.com")
    object.__setattr__(rig.rig.driver, "health", lambda: (warning,))
    tools = tools_for(rig)

    results = [
        tools.outlook_folders(),
        tools.outlook_conversations(),
        tools.outlook_read("budget"),
        tools.outlook_search("atlas"),
        tools.outlook_people("al"),
        tools.outlook_needs_reply(),
        tools.outlook_follow_ups(),
    ]

    assert [result["warnings"] for result in results] == [[warning]] * len(results)


def test_a_failed_restore_is_a_warning_on_a_successful_read() -> None:
    rig = rig_with_mail()
    rig.gateway.fail_switch = FocusedTab.FOCUSED

    page = tools_for(rig).outlook_conversations(view="other")

    assert page["count"] == 0
    (warning,) = page["warnings"]
    assert "could not put the Outlook view back" in warning


def test_save_attachment_without_a_service_is_a_tool_error(tmp_path: Path) -> None:
    tools = tools_for(rig_with_mail(), settings(tmp_path))

    with pytest.raises(ToolError, match="OFFICE_MCP_DOWNLOAD_DIR"):
        tools.outlook_save_attachment("0123456789ab", "budget.xlsx")


def test_build_mail_wires_attachments_only_with_a_download_dir(tmp_path: Path) -> None:
    runtime = fake_runtime(FakeBackend(), FakeProcesses())
    driver = build_outlook_driver(runtime, RefRegistry())
    with_dir = replace(runtime, settings=replace(runtime.settings, download_dir=tmp_path))

    without = build_mail(runtime, driver)
    configured = build_mail(with_dir, driver)

    assert isinstance(without, MailService)
    assert isinstance(configured, MailService)
    with pytest.raises(ToolDisabledError, match="OFFICE_MCP_DOWNLOAD_DIR"):
        without.save_attachment("0123456789ab", "a.txt", None, True)


@pytest.mark.parametrize(("wait", "noted"), [(0.0, False), (55.0, True)])
def test_time_spent_waiting_for_another_action_is_told(wait: float, noted: bool) -> None:
    clock = FakeClock()
    rig = rig_with_mail()
    runner = Runner(MemoryUiLock(clock, wait), clock, 20, 10)
    tools = MailTools(runner, Lazy(lambda: rig.mail), Owner("Jane Doe"), settings(), clock)

    warnings = tools.outlook_conversations()["warnings"]

    assert (
        warnings == [f"this call waited {wait:.0f} s in line behind another office action"]
    ) is (noted)


def test_a_day_that_does_not_exist_is_explained() -> None:
    tools = tools_for(rig_with_mail())

    with pytest.raises(ToolError, match="since must be a real day"):
        tools.outlook_search("atlas", since="2026-02-30")
