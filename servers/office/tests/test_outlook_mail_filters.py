from __future__ import annotations

from datetime import date

import pytest
from fakes.drivers import FAKE_TODAY
from fakes.p1_mail import MailGateway, mail_rig, mail_row
from fakes.trees import folder_row, outlook_rows

from office_mcp.features.outlook.mail.filters import WORDS_ONLY, SearchFilters, filter_day
from office_mcp.features.outlook.mail.search import SearchArea, SearchResult
from office_mcp.features.outlook.rows import SearchLocator, SearchScope
from office_mcp.shared.errors import TargetError

FILED = mail_row("Alice Example", "Atlas plan", "9:15 AM", "See the file", flags="Has files,")
PLAIN = mail_row("Alice Example", "Atlas notes", "Yesterday", "No file here")
OLD = mail_row("Alice Example", "Atlas start", "1/2/2026", "Long ago")


@pytest.mark.parametrize(
    ("filters", "typed"),
    [
        (SearchFilters(sender="alice@example.com"), "budget from:alice@example.com"),
        (SearchFilters(sender="Alice Example"), 'budget from:"Alice Example"'),
        (SearchFilters(recipient="Bob"), "budget to:Bob"),
        (SearchFilters(subject='the "Atlas" plan'), 'budget subject:"the Atlas plan"'),
        (SearchFilters(has_attachments=True), "budget hasattachments:yes"),
        (SearchFilters(unread=True, flagged=False), "budget isread:no isflagged:no"),
        (SearchFilters(since=date(2026, 3, 1)), "budget received>=2026-03-01"),
        (SearchFilters(until=date(2026, 3, 31)), "budget received<2026-04-01"),
        (
            SearchFilters(since=date(2026, 3, 1), until=date(2026, 3, 9)),
            "budget received:2026-03-01..2026-03-09",
        ),
    ],
)
def test_filters_become_the_words_that_outlook_understands(
    filters: SearchFilters, typed: str
) -> None:
    assert filters.typed("budget") == typed


def test_a_search_needs_words_or_a_filter_and_dates_in_order() -> None:
    assert SearchFilters(sender="Bob").typed("") == "from:Bob"
    with pytest.raises(TargetError, match="at least one filter"):
        SearchFilters(sender=' " ').typed(" ")
    with pytest.raises(TargetError, match="after until"):
        SearchFilters(since=date(2026, 3, 2), until=date(2026, 3, 1)).typed("atlas")


def filtered(filters: SearchFilters, *rows: str) -> tuple[SearchResult, tuple[str, ...], list[str]]:
    gateway = MailGateway(
        rows=outlook_rows(mail_row("Bob Sample", "Lunch", "8:00 AM", "Noon?")),
        folders=[folder_row("Inbox", handle="inbox")],
    )
    gateway.search_rows = outlook_rows(*rows)
    rig = mail_rig(gateway)
    found = rig.mail.search("atlas", SearchArea.MAILBOX, None, 25, filters=filters)
    return found, rig.mail.warnings(), gateway.calls


def titles(found: SearchResult) -> list[str]:
    return [summary.title.rsplit(", ", 1)[-1] for summary in found.results]


def test_results_that_do_not_show_the_filter_are_left_out_and_counted() -> None:
    found, warnings, calls = filtered(SearchFilters(since=FAKE_TODAY), FILED, PLAIN, OLD)

    assert titles(found) == ["Atlas plan"]
    assert warnings == ("2 results did not show the filters that were asked for and were left out",)
    assert f"run_search:atlas received>={FAKE_TODAY.isoformat()}:Current Mailbox" in calls
    assert dict(found.applied) == {"since": "outlook, checked on every result"}


def test_a_sender_is_applied_by_outlook_and_drops_nothing() -> None:
    found, warnings, _ = filtered(SearchFilters(sender="alice@example.com"), FILED, PLAIN)

    assert titles(found) == ["Atlas plan", "Atlas notes"]
    assert warnings == ()
    assert dict(found.applied) == {"sender": "outlook"}


def test_a_subject_that_no_result_has_is_reported_as_ignored() -> None:
    fits = filtered(SearchFilters(subject="atlas plan"), FILED, PLAIN)
    ignored = filtered(SearchFilters(subject="harbor"), FILED, PLAIN)

    assert fits[1] == ()
    assert ignored[1] == (WORDS_ONLY,)


def test_the_key_of_a_filtered_result_opens_by_the_same_search() -> None:
    gateway = MailGateway(rows=outlook_rows(PLAIN), folders=[folder_row("Inbox", handle="inbox")])
    gateway.search_rows = outlook_rows(FILED)
    rig = mail_rig(gateway)
    filters = SearchFilters(sender="Bob")

    key = rig.mail.search("", SearchArea.ALL, None, 25, filters=filters).results[0].key

    assert rig.rig.driver.registry.locate(key) == SearchLocator("from:Bob", SearchScope.ALL)


def test_days_are_read_from_plain_text() -> None:
    assert filter_day("since", "2026-03-31") == date(2026, 3, 31)
    assert filter_day("since", None) is None
    with pytest.raises(TargetError, match="until must be a real day"):
        filter_day("until", "2026-02-30")
