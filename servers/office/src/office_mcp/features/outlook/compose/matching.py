from __future__ import annotations

import re
from collections.abc import Sequence
from datetime import date

from office_mcp.features.outlook.compose.gateway import RecipientToken, ShownMail
from office_mcp.features.outlook.compose.people_fit import WORDS, Fit, people_fit
from office_mcp.features.outlook.compose.verify import base_subject
from office_mcp.features.outlook.listing import parse_summary
from office_mcp.features.outlook.models import Row, Summary
from office_mcp.shared.node import Node
from office_mcp.shared.text import normalize

CLOCK = re.compile(r"\b(\d{1,2}):(\d{2})\b")
TEXT_START = 60
CERTAIN_TEXT = 12
LABEL_LINES = 2
NEUTRAL_DAY = date(2000, 1, 1)
NO_SUBJECT = "no subject"


def spoken_words(text: str) -> str:
    return " ".join(WORDS.findall(normalize(text)))


def spoken_start(text: str) -> str:
    return spoken_words(text)[:TEXT_START]


def spaced(text: str) -> str:
    return normalize(", ".join(part.strip() for part in text.split(",") if part.strip()))


def listed(row: Node) -> Summary | None:
    return parse_summary(row.description, 0, "", NEUTRAL_DAY)


def row_head(title: str, subject: str) -> str | None:
    shown = spaced(title)
    for wanted in (spaced(subject), spaced(base_subject(subject))):
        if wanted and shown == wanted:
            return ""
        if wanted and shown.endswith(f", {wanted}"):
            return shown.removesuffix(f", {wanted}")
    return None


def names_subject(title: str, subject: str) -> bool:
    return row_head(title, subject) is not None


def starts_alike(preview: str, body: str) -> bool:
    shown, start = spoken_start(preview), spoken_start(body)
    return shown.startswith(start) if start else not shown


def shows_text(preview: str, body: str) -> bool:
    if starts_alike(preview, body):
        return True
    lines = [line for line in body.splitlines() if spoken_words(line)]
    rests = ["\n".join(lines[skip:]) for skip in range(1, LABEL_LINES + 1)]
    return any(
        len(spoken_words(rest)) >= CERTAIN_TEXT and starts_alike(preview, rest) for rest in rests
    )


def mail_fit(summary: Summary, mail: ShownMail) -> Fit:
    subject = mail.subject.strip()
    if not (subject or spoken_start(mail.body)):
        return Fit.OTHER
    head = row_head(summary.title, subject or NO_SUBJECT)
    if (subject and head is None) or not shows_text(summary.preview, mail.body):
        return Fit.OTHER
    return people_fit(head or "", mail.people)


def names_mail(row: Node, subject: str, body: str, people: Sequence[RecipientToken] = ()) -> bool:
    return node_fit(row, ShownMail(subject, body, tuple(people))) is not Fit.OTHER


def node_fit(row: Node, mail: ShownMail) -> Fit:
    summary = listed(row)
    return mail_fit(summary, mail) if summary is not None else Fit.OTHER


def candidates(rows: Sequence[Node], mail: ShownMail) -> list[Node]:
    return [row for row in rows if node_fit(row, mail) is not Fit.OTHER]


def is_only_candidate(row: Node, rows: Sequence[Node], mail: ShownMail) -> bool:
    return [found.description for found in candidates(rows, mail)] == [row.description]


def names_mail_by_time(
    row: Node, rows: Sequence[Node], subject: str, clock: str, people: Sequence[RecipientToken]
) -> bool:
    summary = listed(row)
    if summary is None or not clock:
        return False
    if people_fit(row_head(summary.title, subject) or "", people) is Fit.OTHER:
        return False
    same = [
        other
        for other in map(listed, rows)
        if other is not None
        and names_subject(other.title, subject)
        and clock_of(other.time_label) == clock
    ]
    return same == [summary]


def look_alikes(row: Row, rows: Sequence[Row]) -> list[Row]:
    wanted = appearance(row.summary)
    return [
        other
        for other in rows
        if other.summary.key != row.summary.key and appearance(other.summary) == wanted
    ]


def appearance(summary: Summary) -> tuple[str, str]:
    subject_end = summary.title.rsplit(", ", maxsplit=1)[-1]
    return spaced(base_subject(subject_end)), spoken_start(summary.preview)


def clock_of(text: str) -> str:
    found = CLOCK.search(text)
    return f"{int(found[1])}:{found[2]}" if found is not None else ""
