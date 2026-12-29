from __future__ import annotations

from datetime import UTC, date, datetime
from pathlib import Path
from typing import Any

import pytest
from fakes.store_desk import TODAY, desk
from fakes.store_mail import (
    DELETED,
    DRAFTS,
    OTHER_LIST,
    PROJECTS,
    REQUEST,
    SENT,
    Mail,
    riyadh,
)

from office_mcp.features.outlook.listing import fingerprint, parse_summary
from office_mcp.features.outlook.local.service import SearchRequest
from office_mcp.features.outlook.local.words import content_words
from office_mcp.features.outlook.mail.filters import SearchFilters
from office_mcp.features.outlook.mail.search import SearchArea
from office_mcp.features.outlook.models import Source
from office_mcp.features.outlook.rows import FolderLocator, SearchLocator, SearchScope
from office_mcp.features.outlook.service import ListRequest, MailView, PanePage
from office_mcp.features.outlook.window import FocusedTab


def test_rows_have_the_key_that_the_outlook_window_gives(tmp_path: Path) -> None:
    mail = Mail(11, "Budget", riyadh(16, 14, 5), names=("Omar Example", "Sara"), unread=2, count=3)

    row = desk(tmp_path, mail).rows()[0]

    assert row.title == "Omar Example, Sara, Budget"
    assert row.key == fingerprint(row.title, "14:05", "Please see below")
    assert (row.unread, row.unread_count, row.message_count) == (True, 2, 3)
    assert (row.date, row.folder) == ("2026-11-16", "Inbox")


def test_rows_are_newest_first_and_cut_to_the_request(tmp_path: Path) -> None:
    mails = [Mail(at, f"Mail {at}", riyadh(at)) for at in range(1, 15)]
    office = desk(tmp_path, *mails)

    assert [row.title[-7:] for row in office.rows(limit=2, offset=1)] == ["Mail 13", "Mail 12"]
    assert len(office.rows(days=7)) == 6


def test_focused_and_other_are_separate_lists(tmp_path: Path) -> None:
    mails = (
        Mail(11, "Focused", riyadh(16, 9)),
        Mail(12, "Other", riyadh(16, 10), owner=OTHER_LIST),
    )
    office = desk(tmp_path, *mails, shown=FocusedTab.OTHER)

    def subjects(view: MailView) -> list[tuple[str, str | None]]:
        return [(row.title.split(", ")[1], row.view) for row in office.rows(view=view)]

    assert subjects(MailView.FOCUSED) == [("Focused", "focused")]
    assert subjects(MailView.OTHER) == [("Other", "other")]
    assert subjects(MailView.CURRENT) == [("Other", "other")]
    assert subjects(MailView.BOTH) == [("Other", "other"), ("Focused", "focused")]


def test_marks_of_a_row(tmp_path: Path) -> None:
    pinned = datetime(4500, 1, 1, tzinfo=UTC)
    mails = (
        Mail(11, "Flagged", riyadh(16, 9), flag=2, files=True, unread=1),
        Mail(12, "Pinned", riyadh(2, 9), sorted_at=pinned),
    )

    first, second = desk(tmp_path, *mails).rows()

    assert (first.pinned, first.date) == (True, "2026-11-02")
    assert (second.flagged, second.has_attachments) == (True, True)
    assert "unread" in second.flags


def test_an_invitation_row_says_when_the_meeting_is(tmp_path: Path) -> None:
    mail = Mail(11, "Sync", riyadh(16), message_class=REQUEST, invite="ABC")

    assert desk(tmp_path, mail).rows()[0].meeting == "when of ABC"


def test_sent_rows_use_the_message_in_that_folder(tmp_path: Path) -> None:
    mails = (
        Mail(11, "Question", riyadh(16, 9), conversation=77, row=False),
        Mail(
            12,
            "Answer",
            riyadh(16, 9),
            conversation=77,
            folder=SENT,
            header_message=11,
            sender="Jane Example",
            address="jane@example.com",
            body="<p>My answer</p>",
        ),
    )
    office = desk(tmp_path, *mails)

    rows = office.rows("Sent Items")

    assert [row.folder for row in rows] == ["Sent"]
    assert office.read(rows[0]).body == "My answer"


@pytest.mark.parametrize("folder", ["Drafts", "Nowhere"])
def test_drafts_and_unknown_folders_are_left_to_outlook(tmp_path: Path, folder: str) -> None:
    office = desk(
        tmp_path, Mail(11, "Draft", riyadh(16), folder=DRAFTS), Mail(12, "In", riyadh(16))
    )

    assert office.mail.listing(ListRequest(folder)) is None


def test_reading_a_mail(tmp_path: Path) -> None:
    mail = Mail(
        11,
        "Budget",
        riyadh(16, 14, 5),
        full_subject="RE: Budget",
        body="<p>Hello</p><p>Numbers below</p>",
        to=(("Jane Example", "jane@example.com"), ("Sara", "sara@example.com")),
        cc=(("", "all@example.com"),),
        attachments=(("plan.pdf", 2048, False), ("logo.png", 10, True)),
        external=True,
    )
    office = desk(tmp_path, mail)

    email = office.read(office.rows()[0])

    assert (email.subject, email.body) == ("RE: Budget", "Hello\nNumbers below")
    assert email.sender is not None and email.sender.email == "omar@example.com"
    assert [who.email for who in email.recipients["to"]] == ["jane@example.com", "sara@example.com"]
    assert [who.name for who in email.recipients["cc"]] == ["all@example.com"]
    assert [(file.name, file.size) for file in email.attachments] == [("plan.pdf", "2.0 KB")]
    assert (email.tags, email.source) == (("External",), Source.STORE)
    assert email.not_checked == ("notices", "reactions")


def test_a_body_kept_in_its_own_file_is_read(tmp_path: Path) -> None:
    mail = Mail(11, "Long", riyadh(16), body="<p>From the file</p>")
    office = desk(tmp_path, Mail(12, "Other", riyadh(15)), extra=mail)

    assert office.read(office.rows()[0]).body == "From the file"


def test_a_mail_without_its_stored_body_is_left_to_outlook(tmp_path: Path) -> None:
    office = desk(tmp_path, Mail(11, "Budget", riyadh(16), body=None))

    assert office.mail.read(office.rows()[0].key, None, PanePage()) is None


def test_a_mail_without_any_text_is_read_as_empty(tmp_path: Path) -> None:
    office = desk(tmp_path, Mail(11, "Empty", riyadh(16), body="", preview=""))

    assert office.read(office.rows()[0]).body == ""


def test_an_invitation_names_required_and_optional_people(tmp_path: Path) -> None:
    mail = Mail(11, "Sync", riyadh(16), message_class=REQUEST, cc=(("Sara", "sara@example.com"),))
    office = desk(tmp_path, mail)

    assert set(office.read(office.rows()[0]).recipients) == {"required", "optional"}


def test_other_mails_of_the_conversation_can_be_opened(tmp_path: Path) -> None:
    mails = (
        Mail(11, "Plan", riyadh(14), conversation=77, row=False, body="<p>First</p>"),
        Mail(12, "Plan", riyadh(15), conversation=77, count=3, body="<p>Second</p>"),
        Mail(13, "Plan", riyadh(16), conversation=77, folder=SENT, body="<p>Third</p>"),
        Mail(14, "Plan", riyadh(16), conversation=77, folder=DELETED, body="<p>Gone</p>"),
    )
    office = desk(tmp_path, *mails)

    email = office.read(office.rows()[0])
    opened = [office.mail.read(other.key, None, PanePage()) for other in email.other_mails]

    assert email.body == "Second"
    assert email.notes == ("newer messages in this conversation: 1",)
    assert [(other.folder, other.newer) for other in email.other_mails] == [
        ("Sent", True),
        ("Inbox", False),
    ]
    assert [found[0].body for found in opened if found is not None] == ["Third", "First"]


def test_two_mails_that_look_the_same_are_left_to_outlook(tmp_path: Path) -> None:
    mails = (
        Mail(11, "Daily", riyadh(16, 9), folder=PROJECTS),
        Mail(12, "Daily", riyadh(16, 9), folder=DELETED),
    )
    office = desk(tmp_path, *mails, Mail(13, "In", riyadh(16)))
    key = office.rows("Projects")[0].key
    office.registry.remember([], FolderLocator("Projects", None))

    assert office.mail.read(key, "Projects", PanePage()) is not None
    assert (
        desk(tmp_path / "again", *mails, Mail(13, "In", riyadh(16))).mail.read(
            key, None, PanePage()
        )
        is None
    )


def test_nothing_is_read_right_after_a_change(tmp_path: Path) -> None:
    office = desk(tmp_path, Mail(11, "Budget", riyadh(16)))

    office.settling.stamp.mark()

    assert office.mail.listing(ListRequest("Inbox")) is None


def test_search_looks_in_text_people_and_file_names(tmp_path: Path) -> None:
    mails = (
        Mail(11, "Budget", riyadh(16), body="<p>The atlas numbers</p>"),
        Mail(12, "Hello", riyadh(15), to=(("Atlas Team", "atlas@example.com"),)),
        Mail(13, "Files", riyadh(14), attachments=(("atlas.pdf", 10, False),)),
        Mail(14, "Nothing", riyadh(13)),
        Mail(15, "Atlas draft", riyadh(16), folder=DRAFTS),
    )
    office = desk(tmp_path, *mails)

    found = office.search("ATLAS")

    assert found is not None
    assert [row.title.split(", ")[1] for row in found] == ["Budget", "Hello", "Files"]


def test_search_filters(tmp_path: Path) -> None:
    mails = (
        Mail(11, "Budget", riyadh(16), files=True, unread=1),
        Mail(12, "Budget", riyadh(10), sender="Sara", address="sara@example.com"),
        Mail(13, "Budget", riyadh(12), folder=PROJECTS, flag=2),
    )
    office = desk(tmp_path, *mails)

    def dates(**asked: Any) -> list[str | None]:
        return [row.date for row in office.search("budget", **asked) or []]

    assert dates(sender="sara") == ["2026-11-10"]
    assert dates(has_attachments=True) == ["2026-11-16"]
    assert dates(unread=False) == ["2026-11-12", "2026-11-10"]
    assert dates(flagged=True) == ["2026-11-12"]
    assert dates(since=date(2026, 11, 11), until=date(2026, 11, 15)) == ["2026-11-12"]
    assert dates(area=SearchArea.FOLDER, folder="Projects") == ["2026-11-12"]


def test_search_points_at_the_older_mail_that_matched(tmp_path: Path) -> None:
    mails = (
        Mail(11, "Plan", riyadh(14), conversation=77, row=False, body="<p>The atlas</p>"),
        Mail(12, "Plan", riyadh(15), conversation=77, count=2, body="<p>Second</p>"),
    )
    office = desk(tmp_path, *mails)

    found = office.search("atlas")

    assert found is not None
    key = found[0].thread[0].rsplit("key ", 1)[1]
    opened = office.mail.read(key, None, PanePage())
    assert opened is not None and opened[0].body == "The atlas"


def test_searches_that_outlook_must_answer(tmp_path: Path) -> None:
    office = desk(tmp_path, Mail(11, "Budget", riyadh(16)))

    assert office.search("nothing like this") is None
    assert office.search("from:omar") is None
    assert office.search("budget", area=SearchArea.FOLDER) is None


def test_a_mail_far_down_the_list_is_found_through_a_search_in_outlook(tmp_path: Path) -> None:
    near = [Mail(1000 + at, f"Mail {at}", riyadh(15, 9, at % 60)) for at in range(50)]
    far = Mail(11, "Old plan", riyadh(2))
    office = desk(tmp_path, *near, far)

    rows = office.rows()

    assert office.registry.locate(rows[0].key) == FolderLocator("Inbox", None)
    assert office.registry.locate(rows[-1].key) == SearchLocator(
        'subject:"Old plan" received:2026-11-02..2026-11-02', SearchScope.MAILBOX
    )


@pytest.mark.parametrize(
    ("subject", "preview"),
    [
        ("Invoice of 10,000 SAR", "Please  see , below,"),
        ("Plan A,B and C", "Hello\u200b there"),
        ("Budget\u200b", "Total, 5,000 "),
    ],
)
def test_keys_follow_the_way_the_window_text_is_cleaned(
    tmp_path: Path, subject: str, preview: str
) -> None:
    office = desk(tmp_path, Mail(11, subject, riyadh(16, 14, 5), preview=preview))
    window = parse_summary(f"Omar Example, {subject},  14:05, {preview}", 1, "Today", TODAY)

    row = office.rows()[0]

    assert window is not None
    assert (row.key, row.title, row.preview) == (window.key, window.title, window.preview)


def test_an_older_mail_that_looks_like_the_newest_opens_its_own_text(tmp_path: Path) -> None:
    def approved(key: int, hour: int, sender: str, body: str, row: bool) -> Mail:
        return Mail(
            key,
            "RE: Plan",
            riyadh(14, hour),
            sender=sender,
            preview="Approved",
            body=body,
            conversation=77,
            row=row,
            count=2,
        )

    mails = (
        approved(11, 9, "Sara", "<p>Approved but only 10k</p>", False),
        approved(12, 10, "Omar", "<p>Approved all 50k</p>", True),
    )
    office = desk(tmp_path, *mails)

    row = office.rows()[0]
    email = office.read(row)
    older = email.other_mails[0].key
    opened = office.mail.read(older, None, PanePage())
    found = office.search("10k")

    assert email.body == "Approved all 50k"
    assert older != row.key
    assert opened is not None and opened[0].body == "Approved but only 10k"
    assert found is not None and found[0].thread[0].endswith(f"key {older}")


def test_the_folder_that_was_asked_for_wins_over_the_last_one_shown(tmp_path: Path) -> None:
    office = desk(
        tmp_path,
        Mail(11, "Daily", riyadh(15), folder=PROJECTS, body="<p>A</p>"),
        Mail(12, "Daily", riyadh(15), folder=DELETED, body="<p>B</p>"),
        Mail(13, "In", riyadh(16)),
    )
    key = office.rows("Projects")[0].key
    assert office.rows("Deleted Items")[0].key == key

    bodies = [
        found[0].body
        for folder in ("Projects", "Deleted Items", None)
        if (found := office.mail.read(key, folder, PanePage())) is not None
    ]

    assert bodies == ["A", "B", "B"]


def test_two_copies_of_a_mail_get_their_own_keys_in_a_search(tmp_path: Path) -> None:
    office = desk(
        tmp_path,
        Mail(11, "Atlas", riyadh(16), body="<p>In</p>"),
        Mail(12, "Atlas", riyadh(16), folder=SENT, body="<p>Out</p>"),
    )

    found = office.search("atlas")

    assert found is not None
    assert len({row.key for row in found}) == 2
    assert {row.folder: office.read(row).body for row in found} == {"Inbox": "In", "Sent": "Out"}
    assert [office.registry.locate(row.key) is None for row in found] == [False, True]


def test_older_pages_are_left_to_outlook_and_a_short_list_says_so(tmp_path: Path) -> None:
    office = desk(tmp_path, Mail(11, "Budget", riyadh(10)))

    listed = office.mail.listing(ListRequest("Inbox", days=300))

    assert office.mail.listing(ListRequest("Inbox", days=300, load_more=2)) is None
    assert listed is not None and "2026-11-10" in listed[1][0]
    assert office.mail.listing(ListRequest("Inbox", days=3)) is not None


def test_drafts_are_never_read_or_searched_here(tmp_path: Path) -> None:
    draft = Mail(11, "Budget", riyadh(16), folder=DRAFTS)
    office = desk(tmp_path, draft, Mail(12, "Other", riyadh(16)))
    key = fingerprint("Omar Example, Budget", "09:00", "Please see below")

    assert office.mail.read(key, "Drafts", PanePage()) is None
    assert office.search("budget", area=SearchArea.FOLDER, folder="Drafts") is None


def test_an_inbox_without_other_mail_is_not_shown_as_other(tmp_path: Path) -> None:
    office = desk(tmp_path, Mail(11, "Budget", riyadh(16)))

    assert office.mail.listing(ListRequest("Inbox", view=MailView.OTHER)) is None


def test_an_empty_quotation_is_left_to_outlook(tmp_path: Path) -> None:
    assert desk(tmp_path, Mail(11, "Budget", riyadh(16))).search('""') is None


def test_a_body_file_that_is_missing_is_not_an_empty_mail(tmp_path: Path) -> None:
    office = desk(tmp_path, extra=Mail(11, "Budget", riyadh(16), preview="", body="<p>x</p>"))
    (tmp_path / "Files" / "S0" / "1" / "body.dat").unlink()

    assert office.mail.read(office.rows()[0].key, None, PanePage()) is None


def test_silent_parts_and_unclosed_marks_of_a_mail() -> None:
    html = "<style>a{}</style><p>One<!-- no --> two</p><STYLE x>b</STYLE ><title>t</title>three"

    assert content_words(html) == "one two three"
    assert content_words("<!-- open " * 20_000 + "<" * 20_000 + "end").endswith("end")


def test_a_snoozed_mail_and_one_without_a_subject_look_like_in_the_window(tmp_path: Path) -> None:
    later = riyadh(20, 8)
    office = desk(
        tmp_path, Mail(11, "", riyadh(15)), Mail(12, "Later", riyadh(15), sorted_at=later)
    )

    assert [(row.time_label, row.date, row.title) for row in office.rows()] == [
        ("20/11/2026", "2026-11-20", "Omar Example, Later"),
        ("Yesterday", "2026-11-15", "Omar Example, No subject"),
    ]


def test_a_search_counts_the_mails_whose_text_is_not_here(tmp_path: Path) -> None:
    office = desk(
        tmp_path,
        Mail(11, "One", riyadh(16), body="<p>zebra</p>"),
        Mail(12, "Two", riyadh(15), body=None),
    )
    request = SearchRequest("zebra", SearchArea.MAILBOX, None, 25, 0, SearchFilters())

    found = office.mail.search(request)

    assert found is not None
    assert (len(found[0].results), found[0].without_text) == (1, 1)
