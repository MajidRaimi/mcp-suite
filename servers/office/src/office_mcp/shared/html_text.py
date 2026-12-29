from __future__ import annotations

import re
from html.parser import HTMLParser

SPACES = re.compile(r"[ \t\r\n\f\u00a0\u200b\u202f]+")
HIDDEN = re.compile(r"display\s*:\s*none", re.IGNORECASE)
SILENT = frozenset({"head", "script", "style", "title", "template", "noscript"})
VOID = frozenset(
    {"area", "base", "br", "col", "embed", "hr", "img", "input", "link", "meta", "source", "wbr"}
)
BREAKING = frozenset(
    {
        "address",
        "article",
        "blockquote",
        "br",
        "dd",
        "div",
        "dl",
        "dt",
        "footer",
        "h1",
        "h2",
        "h3",
        "h4",
        "h5",
        "h6",
        "header",
        "hr",
        "li",
        "ol",
        "p",
        "pre",
        "section",
        "table",
        "td",
        "th",
        "tr",
        "ul",
    }
)


class TextReader(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self._lines: list[str] = []
        self._line: list[str] = []
        self._hidden: list[str] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag in BREAKING:
            self._end_line()
        if tag in VOID:
            return
        if self._hidden:
            if tag == self._hidden[0]:
                self._hidden.append(tag)
            return
        style = next((value or "" for name, value in attrs if name == "style"), "")
        if tag in SILENT or HIDDEN.search(style):
            self._hidden = [tag]

    def handle_startendtag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag in BREAKING:
            self._end_line()

    def handle_endtag(self, tag: str) -> None:
        if self._hidden and tag == self._hidden[0]:
            self._hidden.pop()
        if tag in BREAKING:
            self._end_line()

    def handle_data(self, data: str) -> None:
        if not self._hidden:
            self._line.append(data)

    def text(self) -> str:
        self.close()
        self._end_line()
        return "\n".join(self._lines)

    def _end_line(self) -> None:
        line = SPACES.sub(" ", "".join(self._line)).strip()
        self._line.clear()
        if line:
            self._lines.append(line)


def html_text(html: str) -> str:
    reader = TextReader()
    reader.feed(html)
    return reader.text()
