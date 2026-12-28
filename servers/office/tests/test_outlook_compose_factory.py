from __future__ import annotations

from fakes.drivers import fake_runtime, outlook_rig
from fakes.guard import RecordingGuard
from fakes.p3_compose import FakeReader, inbox_key, latest_message

from office_mcp.features.outlook.compose.factory import build_compose
from office_mcp.features.outlook.compose.service import ComposeService


def test_build_compose_wires_a_service() -> None:
    rig = outlook_rig()
    reader = FakeReader(latest_message(inbox_key()))

    service = build_compose(fake_runtime(), rig.driver, reader, RecordingGuard())

    assert isinstance(service, ComposeService)
