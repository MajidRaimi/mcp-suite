from __future__ import annotations

import pytest

from office_mcp.shared.html_text import html_text


@pytest.mark.parametrize(
    ("html", "expected"),
    [
        ("<p>One</p><p>Two</p>", "One\nTwo"),
        ("One<br>Two<br/>Three", "One\nTwo\nThree"),
        ("<p>Dear <b>Jane</b>,\r\n welcome&nbsp;back</p>", "Dear Jane, welcome back"),
        ("<head><title>x</title></head><style>p{}</style><p>Body</p>", "Body"),
        ("<div style='display:none'>hidden<div>inner</div></div><p>Shown</p>", "Shown"),
        ("<table><tr><td>Name</td><td>Omar</td></tr></table>", "Name\nOmar"),
        ("<p>5 &lt; 6 &amp; 7</p>", "5 < 6 & 7"),
        ("<p>مرحبا</p>", "مرحبا"),
        ("", ""),
        ("<style>unclosed", ""),
    ],
)
def test_html_becomes_plain_lines(html: str, expected: str) -> None:
    assert html_text(html) == expected
