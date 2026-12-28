from __future__ import annotations

import re
from collections.abc import Iterable
from dataclasses import dataclass

CURRENTLY = ", currently: "
REPORTS_TO = ", Reports to "
PART_SEPARATOR = ", "
PROFILE_SUFFIX = re.compile(r"\s*View profile of .+$")
REPORT_COUNT = re.compile(r",\s*(\d{1,3}(?:,\d{3})+|\d+) reports?$")
DIRECT_COUNT = re.compile(r",\s*(\d{1,3}(?:,\d{3})+|\d+) direct$")
LONE_REPORT_COUNT = re.compile(r"^(\d{1,3}(?:,\d{3})+|\d+) reports?$")
LONE_DIRECT_COUNT = re.compile(r"^(\d{1,3}(?:,\d{3})+|\d+) direct$")


@dataclass(frozen=True)
class CardLabel:
    body: str
    reports: int | None = None
    direct_reports: int | None = None
    reports_to: str | None = None
    presence: str | None = None

    def details(self, name: str) -> str:
        if not self.body.startswith(name):
            return self.body
        return self.body[len(name) :].removeprefix(PART_SEPARATOR).strip()

    @property
    def leading_name(self) -> str:
        return self.body.partition(PART_SEPARATOR)[0].strip()


def tidy(text: str) -> str:
    return " ".join(text.split())


def parse_card_label(label: str) -> CardLabel:
    text = PROFILE_SUFFIX.sub("", tidy(label))
    text, presence = cut_tail(text, CURRENTLY)
    reports: int | None = None
    direct: int | None = None
    boss: str | None = None
    while True:
        text, count = cut_count(text, REPORT_COUNT)
        text, direct_count = cut_count(text, DIRECT_COUNT)
        if count is None and direct_count is None:
            if boss is not None:
                break
            text, boss = cut_tail(text, REPORTS_TO)
            if boss is None:
                break
            continue
        reports = count if count is not None else reports
        direct = direct_count if direct_count is not None else direct
    return CardLabel(text.strip(), reports, direct, boss, presence)


def cut_tail(text: str, mark: str) -> tuple[str, str | None]:
    before, found, after = text.rpartition(mark)
    return (before, after.strip() or None) if found else (text, None)


def cut_count(text: str, pattern: re.Pattern[str]) -> tuple[str, int | None]:
    match = pattern.search(text)
    if match is None:
        return text, None
    return text[: match.start()], to_count(match[1])


def lone_count(texts: Iterable[str], pattern: re.Pattern[str]) -> int | None:
    found = (pattern.fullmatch(tidy(text)) for text in texts)
    return next((to_count(match[1]) for match in found if match), None)


def to_count(digits: str) -> int:
    return int(digits.replace(",", ""))


def split_by_department(details: str, departments: Iterable[str]) -> tuple[str, str] | None:
    for department in sorted(set(departments), key=len, reverse=True):
        title = details.removesuffix(PART_SEPARATOR + department)
        if title and title != details:
            return title, department
    return None
