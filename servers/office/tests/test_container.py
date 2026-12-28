from __future__ import annotations

from collections.abc import Callable
from dataclasses import replace
from datetime import date

import pytest
from fakes.ax_backend import FakeBackend, FakeProcesses
from fakes.drivers import fake_runtime
from fakes.p1_mail import mail_row
from fakes.trees import TEST_PID, app_rig, outlook_main_window, outlook_row

from office_mcp import container as container_module
from office_mcp.container import Container, build_container
from office_mcp.features.calendar.forms import refuse_typed_work
from office_mcp.features.outlook.ax import OUTLOOK_BUNDLE
from office_mcp.features.outlook.drafts.models import DraftPage
from office_mcp.features.outlook.drafts.reader import DraftReader
from office_mcp.features.outlook.listing import parse_rows
from office_mcp.features.outlook.service import OutlookService
from office_mcp.shared.errors import RecipientNotAllowedError
from office_mcp.shared.recipients import RecipientGuard
from office_mcp.shared.runtime import Runtime
from office_mcp.shared.settings import Settings
from office_mcp.tools import office_status

DRAFT_ROW = parse_rows(
    [outlook_row(mail_row("Jane Doe", "Atlas", "14/10/2026", "Draft text"))], date(2026, 10, 15)
)[0]


@pytest.fixture
def processes() -> FakeProcesses:
    return FakeProcesses({OUTLOOK_BUNDLE: TEST_PID})


@pytest.fixture
def container_for(
    monkeypatch: pytest.MonkeyPatch, processes: FakeProcesses
) -> Callable[..., Container]:
    backend = FakeBackend()
    backend.register(TEST_PID, app_rig(outlook_main_window()).root)

    def runtime(settings: Settings) -> Runtime:
        guard = RecipientGuard(settings.send_only_to, settings.self_chat_thread)
        return replace(fake_runtime(backend, processes), settings=settings, recipients=guard)

    def build(**environ: str) -> Container:
        return build_container(Settings.from_env({"OFFICE_MCP_TIMEZONE": "UTC", **environ}))

    monkeypatch.setattr(container_module, "build_runtime", runtime)
    return build


def test_the_own_address_is_allowed_before_any_outlook_tool_was_used(
    container_for: Callable[..., Container], processes: FakeProcesses
) -> None:
    guard = container_for(OFFICE_MCP_SEND_ONLY_TO="outlook:self").runtime.get().recipients

    guard.require_emails(["jane@example.com"])
    with pytest.raises(RecipientNotAllowedError):
        guard.require_emails(["bob@example.com"])

    processes.pids.clear()
    with pytest.raises(RecipientNotAllowedError, match="could not be read"):
        guard.require_emails(["jane@example.com"])
    assert processes.launched == []


def test_a_configured_address_is_allowed_while_outlook_is_closed(
    container_for: Callable[..., Container], processes: FakeProcesses
) -> None:
    processes.pids.clear()
    container = container_for(
        OFFICE_MCP_SEND_ONLY_TO="outlook:self", OFFICE_MCP_OWNER_EMAIL="alex@example.com"
    )

    container.runtime.get().recipients.require_emails(["alex@example.com"])

    assert processes.launched == []


def test_teams_tools_check_for_a_typed_event_form(
    container_for: Callable[..., Container],
) -> None:
    assert container_for().teams.get().refuse_unfinished is refuse_typed_work


def test_status_does_not_know_the_undo_delay_before_the_setting_was_read(
    container_for: Callable[..., Container],
) -> None:
    assert office_status(container_for())["outlook_undo_delay_seconds"] is None


def test_the_mail_service_can_open_drafts(
    container_for: Callable[..., Container], monkeypatch: pytest.MonkeyPatch
) -> None:
    container = container_for()
    asked: list[object] = []
    page = DraftPage((), (), (), "Atlas", "", (), "", "0123456789ab")

    def read(_reader: DraftReader, row: object) -> DraftPage:
        asked.append(row)
        return page

    monkeypatch.setattr(DraftReader, "read", read)
    monkeypatch.setattr(OutlookService, "locate", lambda *_args: DRAFT_ROW)

    draft = container.mail.get().read_draft("0123456789ab", "Drafts")

    assert draft.content is page
    assert asked == [DRAFT_ROW]


def test_every_lazy_part_can_be_built(container_for: Callable[..., Container]) -> None:
    container = container_for()

    for part in (
        container.mail,
        container.actions,
        container.compose,
        container.drafts,
        container.outlook_settings,
        container.people,
        container.calendar,
        container.teams_reading,
        container.teams_writing,
    ):
        assert part.get() is not None
