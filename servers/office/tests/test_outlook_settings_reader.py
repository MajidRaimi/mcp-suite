from __future__ import annotations

import pytest
from fakes.p12_settings import FakeRule, FakeSettings, settings_desk

from office_mcp.features.outlook.settings.errors import (
    PageNotLoadedError,
    SettingsWindowOpenError,
)
from office_mcp.features.outlook.settings.pages import Control, Kind, Page, Section
from office_mcp.features.outlook.settings.rules import sentence_problem
from office_mcp.features.outlook.settings.service import SettingsReader
from office_mcp.features.outlook.settings.values import read_control
from office_mcp.shared.node import Node


def read(fake: FakeSettings, section: Section) -> dict[str, object]:
    return SettingsReader(settings_desk(fake)).read(section).to_record()


def test_rules_are_read_in_order_with_their_full_sentence() -> None:
    fake = FakeSettings()

    record = read(fake, Section.RULES)

    items = record["items"]
    assert isinstance(items, list)
    assert [(item["position"], item["name"], item["enabled"]) for item in items] == [
        (1, "Reports", True),
        (2, "Copies", False),
        (3, "Quiet", False),
    ]
    assert [item["can_enable"] for item in items] == [True, False, True]
    assert items[0]["sentence"].startswith("If the message was received from")
    assert fake.closed == 1


def test_an_empty_page_is_an_error_and_never_an_empty_list() -> None:
    fake = FakeSettings(rules=[])

    with pytest.raises(PageNotLoadedError, match="Rules"):
        read(fake, Section.RULES)
    assert fake.closed == 1


def test_a_sender_list_that_did_not_load_is_an_error() -> None:
    with pytest.raises(PageNotLoadedError, match="Junk"):
        read(FakeSettings(tab_loads=False), Section.JUNK)


def test_an_open_settings_window_is_left_alone() -> None:
    fake = FakeSettings(owner_opened=True)

    with pytest.raises(SettingsWindowOpenError):
        read(fake, Section.JUNK)
    assert (fake.opened, fake.closed) == ([], 0)


def test_junk_lists_both_kinds_without_the_example_row() -> None:
    assert read(FakeSettings(), Section.JUNK)["values"] == {
        "blocked": ["spam@example.net"],
        "safe": ["alice@example.com"],
    }


def test_automatic_replies_tell_the_switch_and_what_is_not_read() -> None:
    on = read(FakeSettings(replies=True), Section.AUTOMATIC_REPLIES)
    off = read(FakeSettings(replies=False), Section.AUTOMATIC_REPLIES)

    assert on["values"] == {"enabled": True}
    assert "only the switch" in str(on["notes"])
    assert (off["values"], off["notes"]) == ({"enabled": False}, [])


def test_categories_and_storage() -> None:
    assert read(FakeSettings(), Section.CATEGORIES)["items"] == [
        {"name": "Planning", "colour": "Blue"},
        {"name": "Travel", "colour": "Green"},
    ]
    storage = read(FakeSettings(), Section.STORAGE)
    assert storage["values"] == {"used": "1 GB", "available": "99 GB"}
    assert storage["items"] == [{"name": "Inbox", "mails": "12", "size": "3 MB"}]


def test_a_control_that_is_not_shown_is_named_in_a_note() -> None:
    record = read(FakeSettings(), Section.VIEWING)

    assert record["values"] == {"Default reminder time": "15 Minutes"}
    assert "Time Scale" in str(record["notes"])


def test_the_undo_delay_is_unknown_until_the_composing_page_was_read() -> None:
    reader = SettingsReader(settings_desk(FakeSettings()))
    reader.read(Section.JUNK)
    assert reader.undo_delay is None

    reader.read(Section.COMPOSING)

    assert reader.undo_delay == 0


@pytest.mark.parametrize(
    "sentence",
    [
        "If the message is read, forward the message to 'bob@example.com'.",
        "If the message is read, delete the message.",
        "If the message is read, move the message to folder 'Junk Email'.",
        "If the message is read, play a sound.",
        "",
    ],
)
def test_a_harmful_or_unknown_rule_is_a_problem(sentence: str) -> None:
    assert sentence_problem(sentence)


def test_a_rule_name_does_not_make_a_rule_harmful() -> None:
    fake = FakeSettings(
        rules=[FakeRule("Delete later", "If the message is read, mark the message as read.")]
    )

    items = read(fake, Section.RULES)["items"]

    assert isinstance(items, list)
    assert items[0]["can_enable"] is True


def test_picked_and_stepper_controls() -> None:
    page = Node(
        "AXGroup",
        children=(
            Node("AXButton", description="Hide"),
            Node("AXButton", description="On the right, selected"),
            Node("AXStaticText", value="Wait to send"),
            Node("AXStaticText", value="10"),
        ),
    )

    assert (
        read_control(page, Control("Layout", Kind.PICKED, ("On the right", "Hide")))
        == "On the right"
    )
    assert read_control(page, Control("Wait to send", Kind.STEPPER)) == 10
    assert read_control(page, Control("Missing", Kind.STEPPER)) is None


def test_every_section_has_a_page() -> None:
    assert {section.page for section in Section} == set(Page)
