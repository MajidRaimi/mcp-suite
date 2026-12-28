from __future__ import annotations

import pytest

from office_mcp.features.people.matching import fits, parse_hit, pick, resolve
from office_mcp.features.people.models import DirectoryHit
from office_mcp.shared.errors import AmbiguousTargetError, TargetNotFoundError

STONE = DirectoryHit("Sam Stone", "Sam.Stone@example.com")
SNOW = DirectoryHit("Sam Snow", "sam.snow@example.com")
SAMIR = DirectoryHit("Samir Reed", "samir@example.com")
PEAK = DirectoryHit("Oscar Al-Peak", "oscar@example.com")
ANALYST = DirectoryHit("Kim Lee", "kim@example.com")


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        (
            "Search Suggestion people suggestion 1 of 1 highlighted. Sam Stone "
            "Sam.Stone@example.com",
            STONE,
        ),
        ("Best Match people suggestion 2 of 3 highlighted. Sam Snow sam.snow@example.com", SNOW),
        (
            "Best Match people suggestion 1 of 3 highlighted. team@example.com",
            DirectoryHit("team@example.com", "team@example.com"),
        ),
        ("Best Match mail suggestion 1 of 4 highlighted. Notes, From: Sam Snow", None),
        ("Best Match file suggestion 2 of 5 highlighted. Sam.pdf, Sent 1 month ago", None),
        ("Search Suggestion people suggestion 1 of 1 highlighted. Sam Stone", None),
    ],
)
def test_only_people_rows_with_an_exact_address_count(
    text: str, expected: DirectoryHit | None
) -> None:
    assert parse_hit(text) == expected


def test_an_address_must_match_exactly() -> None:
    assert pick("SAM.STONE@example.com", [STONE]) == STONE
    with pytest.raises(TargetNotFoundError, match=r"do not show the address sam@example\.com"):
        pick("sam@example.com", [STONE, SNOW])


def test_a_full_name_wins_over_longer_names() -> None:
    assert pick("sam stone", [STONE, SNOW, SAMIR]) == STONE


def test_a_full_name_from_a_full_list_is_returned_with_a_warning() -> None:
    sure = resolve("sam stone", [STONE, SNOW])
    unsure = resolve("sam stone", [STONE, SNOW, SAMIR])
    by_address = resolve("sam.stone@example.com", [STONE, SNOW, SAMIR])

    assert (sure.hit, sure.notes) == (STONE, ())
    assert (by_address.hit, by_address.notes) == (STONE, ())
    assert unsure.hit == STONE
    assert "someone else with the same name may exist" in unsure.notes[0]
    assert "Sam.Stone@example.com" in unsure.notes[0]


def test_a_shared_first_name_lists_only_the_people_who_fit() -> None:
    with pytest.raises(AmbiguousTargetError) as raised:
        pick("Sam", [STONE, SNOW, ANALYST])

    assert raised.value.candidates == (
        "Sam Stone <Sam.Stone@example.com>",
        "Sam Snow <sam.snow@example.com>",
    )
    assert "at most 3" in str(raised.value)


def test_two_people_with_the_same_name_are_ambiguous() -> None:
    twin = DirectoryHit("Sam Stone", "sstone2@example.com")

    with pytest.raises(AmbiguousTargetError) as raised:
        pick("Sam Stone", [STONE, twin])

    assert len(raised.value.candidates) == 2


def test_a_lone_partial_match_is_accepted_only_when_the_list_is_not_full() -> None:
    assert pick("Peak", [PEAK]) == PEAK
    with pytest.raises(AmbiguousTargetError):
        pick("Peak", [PEAK, ANALYST, STONE])


def test_a_title_match_is_not_taken_as_the_person() -> None:
    with pytest.raises(TargetNotFoundError, match="It suggested instead: Kim Lee"):
        pick("Analyst", [ANALYST])


def test_parts_of_a_word_do_not_fit() -> None:
    malin = DirectoryHit("Malin Example", "malin@example.com")

    assert not fits(malin, "ali")
    assert fits(malin, "exa mal")
