from __future__ import annotations

import pytest
from fakes.trees import static

from office_mcp.features.teams.writing.paragraphs import with_blank_lines
from office_mcp.shared.node import Node


def paragraph(*parts: Node) -> Node:
    return Node(role="AXGroup", children=parts)


def box(*parts: Node) -> Node:
    return Node(role="AXTextArea", children=parts)


def test_an_empty_paragraph_is_a_blank_line() -> None:
    shown = box(
        paragraph(static("Line one"), static("Line two")), paragraph(), paragraph(static("Four"))
    )

    assert with_blank_lines(shown, "Line one\nLine two\nFour") == "Line one\nLine two\n\nFour"


def test_a_link_inside_a_line_does_not_split_it() -> None:
    link = Node(role="AXLink", children=(static("https://example.com"),))
    shown = box(
        paragraph(static("See "), link, static(" now")), paragraph(), paragraph(static("B"))
    )

    assert with_blank_lines(shown, "See https://example.com now\nB") == (
        "See https://example.com now\n\nB"
    )


@pytest.mark.parametrize(
    "shown",
    [
        box(),
        box(static("Line one"), static("Line two")),
        box(paragraph(static("Something else")), paragraph()),
        box(paragraph(static("Line one"))),
    ],
)
def test_a_tree_that_does_not_match_the_value_changes_nothing(shown: Node) -> None:
    assert with_blank_lines(shown, "Line one\nLine two") == "Line one\nLine two"
