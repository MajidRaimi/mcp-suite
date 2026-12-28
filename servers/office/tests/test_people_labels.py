from __future__ import annotations

import pytest

from office_mcp.features.people.labels import CardLabel, parse_card_label, split_by_department


@pytest.mark.parametrize(
    ("label", "expected"),
    [
        (
            "Nadia Ridge, VP, Research & Logistics, Research & Logistics, 27 reports, "
            "Reports to Oscar Al-Peak, currently: Offline",
            CardLabel(
                "Nadia Ridge, VP, Research & Logistics, Research & Logistics",
                reports=27,
                reports_to="Oscar Al-Peak",
                presence="Offline",
            ),
        ),
        (
            "Rania Summit, Managing Partner, Board Office, 1,204 reports, currently: Offline",
            CardLabel(
                "Rania Summit, Managing Partner, Board Office", reports=1204, presence="Offline"
            ),
        ),
        (
            "Nadia Ridge, VP, Research & Logistics, Research & Logistics, Reports to Oscar "
            "Al-Peak, 27 reports, 4 direct, currently: Offline View profile of Nadia Ridge",
            CardLabel(
                "Nadia Ridge, VP, Research & Logistics, Research & Logistics",
                reports=27,
                direct_reports=4,
                reports_to="Oscar Al-Peak",
                presence="Offline",
            ),
        ),
        ("Carol Example, 1 report", CardLabel("Carol Example", reports=1)),
        ("Carol Example", CardLabel("Carol Example")),
        (
            "Dave Example, Engineer, Reports to Doe, Jane, currently: In a meeting",
            CardLabel("Dave Example, Engineer", reports_to="Doe, Jane", presence="In a meeting"),
        ),
        (
            "Sam Stone, Manager, 24 Hour Desk, currently: Away",
            CardLabel("Sam Stone, Manager, 24 Hour Desk", presence="Away"),
        ),
    ],
)
def test_suffixes_are_cut_from_the_right(label: str, expected: CardLabel) -> None:
    assert parse_card_label(label) == expected


def test_presence_is_never_part_of_the_title() -> None:
    label = parse_card_label("Bob Example, Director, Field Systems, currently: Away")

    assert label.details("Bob Example") == "Director, Field Systems"
    assert label.presence == "Away"


def test_a_title_with_commas_is_split_only_by_a_known_department() -> None:
    known = {"Research & Logistics", "Logistics"}
    details = "VP, Research & Logistics, Research & Logistics"

    assert split_by_department(details, known) == (
        "VP, Research & Logistics",
        "Research & Logistics",
    )
    assert split_by_department("President, Harbor Unit, Contoso Harbor", known) is None
    assert split_by_department("Research & Logistics", known) is None
