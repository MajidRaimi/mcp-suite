from __future__ import annotations

from collections.abc import Callable
from datetime import UTC
from typing import Any

import anyio
import pytest
from mcp.server.mcpserver import MCPServer
from mcp.types import CallToolResult, TextContent

from office_mcp.features.calendar.compose.availability import (
    Availability,
    availability_query,
)
from office_mcp.features.calendar.compose.models import Attendee
from office_mcp.features.calendar.compose.presence import Presence, SlotReading
from office_mcp.features.outlook.mail.records import Page, page_record
from office_mcp.features.teams.paging import cut_field, fill_page

LIMIT = 48_000
TEXT = 'Atlas numbers\nwith a second line, "quotes" and \u0645\u0631\u062d\u0628\u0627 '
FIELDS = {f"field_{number}": "short" for number in range(12)}


def records(count: int) -> list[dict[str, Any]]:
    return [{**FIELDS, "text": TEXT * 8, "number": number} for number in range(count)]


def outlook_page() -> dict[str, Any]:
    return page_record(Page(tuple(records(200))), ("Sign in again",))


def teams_page() -> dict[str, Any]:
    page = fill_page(records(200), cut_field("text"))
    return {"messages": list(page.records), "truncated": page.truncated}


def availability() -> dict[str, Any]:
    people = [f"person.number{number:02d}@example.com" for number in range(20)]
    query = availability_query(UTC, people, "2026-11-16T08:00", "2026-11-20T20:00", 30)
    slots = tuple(
        SlotReading(span, Presence.FREE, tuple((person, Presence.FREE) for person in people))
        for span in query.slots
    )
    attendees = tuple(Attendee(f"Person Number {person[13:15]}", person) for person in people)
    return Availability(query, attendees, slots).to_record()


@pytest.mark.parametrize("build", [outlook_page, teams_page, availability])
def test_a_full_page_stays_under_the_limit_as_the_server_prints_it(
    build: Callable[[], dict[str, Any]],
) -> None:
    server = MCPServer("size")
    server.tool(name="page")(build)

    result = anyio.run(server.call_tool, "page", {})

    assert isinstance(result, CallToolResult)
    first = result.content[0]
    assert isinstance(first, TextContent)
    assert LIMIT * 0.5 < len(first.text) <= LIMIT


def test_availability_that_is_too_long_says_where_it_stopped() -> None:
    record = availability()

    assert record["truncated"] is True
    assert 0 < len(record["slots"]) < 120
    assert record["everyone_free"][-1] == record["slots"][-1]["start"]
