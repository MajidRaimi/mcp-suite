from __future__ import annotations

from datetime import datetime, timedelta

import pytest
from fakes.ax_backend import FakeElement, element
from fakes.drivers import FAKE_NOW
from fakes.outlook_gateway import FakeOutlookGateway
from fakes.p3_compose import (
    OWNER,
    SIGNATURE,
    ComposeRig,
    FakeCompose,
    FakeDraft,
    compose_rig,
    inbox_key,
)
from fakes.trees import app_rig, menu_bar, menu_item, outlook_row, window

from office_mcp.features.outlook.compose.gateway import (
    AlertSheet,
    ComposeSurface,
    RecipientToken,
    ShownMail,
)
from office_mcp.features.outlook.compose.mails import ForwardMail, NewMail
from office_mcp.features.outlook.compose.options import MailOptions
from office_mcp.features.outlook.compose.schedule import notice_time, parse_send_at
from office_mcp.features.outlook.compose.schedule_ax import AxSchedule
from office_mcp.features.outlook.rows import KEY_GONE
from office_mcp.shared.errors import (
    ActionNotVerifiedError,
    AmbiguousTargetError,
    ComposeError,
    DuplicateSendError,
    ElementNotFoundError,
    SendRefusedError,
    TargetError,
    TargetNotFoundError,
)
from office_mcp.shared.menus import MenuBar
from office_mcp.shared.node import Node
from office_mcp.shared.results import SendStatus
from office_mcp.shared.windows import WindowProbe

SUBJECT = "Office check"
TOMORROW = FAKE_NOW + timedelta(days=1)
SEND_AT = TOMORROW.replace(hour=9, minute=30, second=0, microsecond=0)


def spoken(when: datetime) -> str:
    local = when.astimezone()
    return f"This message is scheduled to be sent at {local:%d/%m/%Y}, {local:%H:%M}."


def mail(send_at: str, dry_run: bool = False) -> NewMail:
    return NewMail(
        to=("jane@example.com",),
        subject=SUBJECT,
        body="Hello",
        dry_run=dry_run,
        options=MailOptions(send_at=send_at),
    )


def scheduling_rig(notice: datetime | None = SEND_AT) -> ComposeRig:
    rig = compose_rig()

    def confirmed(_when: datetime) -> None:
        rig.compose.open.clear()
        rig.put_in_drafts(SUBJECT, "Hello")
        rig.compose.on_row = lambda: setattr(
            rig.schedule, "notice", spoken(notice) if notice is not None else ""
        )

    rig.schedule.on_confirm = confirmed
    return rig


@pytest.mark.parametrize(
    ("offset", "reason"),
    [
        (timedelta(minutes=-1), "at least 5 minutes"),
        (timedelta(minutes=4), "at least 5 minutes"),
        (timedelta(days=2), "today or tomorrow"),
    ],
)
def test_times_that_are_too_near_or_too_far_are_refused(offset: timedelta, reason: str) -> None:
    asked = (FAKE_NOW + offset).replace(second=0, microsecond=0)

    with pytest.raises(ComposeError, match=reason):
        parse_send_at(asked.isoformat(), FAKE_NOW)


@pytest.mark.parametrize("text", ["tomorrow", "09:30", "2026-13-01T09:30"])
def test_a_time_that_is_not_iso_is_refused(text: str) -> None:
    with pytest.raises(ComposeError, match="local time such as"):
        parse_send_at(text, FAKE_NOW)


def test_a_time_without_a_zone_is_local() -> None:
    assert parse_send_at(SEND_AT.replace(tzinfo=None).isoformat(), FAKE_NOW) == SEND_AT
    assert parse_send_at("", FAKE_NOW) is None


@pytest.mark.parametrize(
    ("notice", "when"),
    [
        (
            "This message is scheduled to be sent at 29/12/2026, 16:35.",
            datetime(2026, 12, 29, 16, 35),
        ),
        (
            "This message is scheduled to be sent at 29/12/2026, 4:05 PM.",
            datetime(2026, 12, 29, 16, 5),
        ),
        ("This message is scheduled to be sent at 12/29/2026, 16:35.", None),
        ("Draft saved just now", None),
    ],
)
def test_the_notice_of_a_scheduled_mail_is_parsed(notice: str, when: datetime | None) -> None:
    assert notice_time(notice) == when


def test_a_scheduled_mail_is_confirmed_in_drafts() -> None:
    rig = scheduling_rig()

    result = rig.service.send(mail(SEND_AT.isoformat()), rig.deadline(90))

    record = result.to_record()
    assert result.status is SendStatus.SCHEDULED
    assert record["scheduled_for"] == SEND_AT.isoformat(timespec="minutes")
    assert len(record["message_ref"]) == 12
    assert rig.compose.send_presses == 0
    assert rig.schedule.calls == [f"prepare:{SEND_AT.isoformat()}", "confirm"]


@pytest.mark.parametrize("notice", [None, SEND_AT + timedelta(hours=1)])
def test_a_mail_that_does_not_show_the_time_is_unconfirmed(notice: datetime | None) -> None:
    rig = scheduling_rig(notice)

    result = rig.service.send(mail(SEND_AT.isoformat()), rig.deadline(90))

    assert result.status is SendStatus.UNCONFIRMED
    assert any("may be scheduled or already sent" in note for note in result.notes)


def test_a_dialog_that_refuses_the_time_is_cancelled_and_the_mail_discarded() -> None:
    rig = scheduling_rig()
    rig.schedule.prepare_error = ComposeError("the dialog does not offer that day")

    with pytest.raises(ComposeError, match="does not offer"):
        rig.service.send(mail(SEND_AT.isoformat()), rig.deadline(90))

    assert rig.schedule.calls[-1] == "cancel"
    assert rig.compose.discards == 1


def test_a_dry_run_checks_the_time_and_schedules_nothing() -> None:
    rig = scheduling_rig()

    with pytest.raises(ComposeError, match="today or tomorrow"):
        rig.service.send(mail("2099-01-01T09:30", dry_run=True), rig.deadline())
    result = rig.service.send(mail(SEND_AT.isoformat(), dry_run=True), rig.deadline())

    assert result.status is SendStatus.DRY_RUN
    assert rig.schedule.calls == []


def cancelling_rig(scheduled: bool = True) -> tuple[ComposeRig, str]:
    rig = compose_rig()
    rig.put_in_drafts(SUBJECT, "Hello")
    drafts = rig.service.dispatcher.tracker.drafts()
    rig.compose.on_row = lambda: setattr(
        rig.schedule, "notice", spoken(SEND_AT) if scheduled else ""
    )

    def reopened() -> None:
        rig.compose.show_draft(FakeDraft(subject=SUBJECT, body=f"Hello{SIGNATURE}"))
        rig.put_in_drafts(SUBJECT, "Hello", time_label="9:29 AM", who=OWNER)

    rig.schedule.on_cancel_send = reopened
    return rig, drafts[0].summary.key


def test_a_scheduled_mail_is_taken_back_and_keeps_its_draft() -> None:
    rig, key = cancelling_rig()

    record = rig.service.cancel_scheduled(key).to_record()

    assert record["status"] == "cancelled"
    assert record["replaces"] == key
    assert record["key"] != key
    assert rig.compose.open == []
    assert rig.compose.discards == 0


def test_an_ordinary_draft_is_never_cancelled() -> None:
    rig, key = cancelling_rig(scheduled=False)

    with pytest.raises(TargetError, match="not scheduled"):
        rig.service.cancel_scheduled(key)

    assert rig.schedule.calls == []


def test_an_unknown_key_is_not_guessed() -> None:
    rig, _ = cancelling_rig()

    with pytest.raises(TargetNotFoundError, match=KEY_GONE.split(";", maxsplit=1)[0]):
        rig.service.cancel_scheduled("0123456789ab")


def shown(window: FakeElement, sheet: FakeElement) -> int:
    window.add(sheet)
    return 0


class Moment:
    def __init__(self, when: datetime) -> None:
        self.when = when

    def timeIntervalSince1970(self) -> float:
        return self.when.timestamp()


class ScreenOutlook(FakeOutlookGateway):
    def __init__(self, main: FakeElement) -> None:
        super().__init__(rows=[], folders=[])
        self.main = main

    def main_probe(self) -> WindowProbe:
        return WindowProbe(self.main, "Inbox", "AXStandardWindow", True, True, frozenset())


class DialogScreen:
    def __init__(self, day: str, offers_today: str = "") -> None:
        self.pressed: list[str] = []
        self.day = element("AXButton", AXDescription=f"Selected, {day}", AXEnabled=False)
        self.area = element("AXDateTimeArea", AXTitle="Send time", AXValue=None)
        self.sheet = element(
            "AXSheet",
            element("AXStaticText", AXValue="Set Date and Time"),
            element("AXGrid", self.day),
            self.area,
            self.button("Today", lambda: self.pick(offers_today)),
            self.button("OK", self.close),
            self.button("Cancel", self.close),
        )
        self.compose = window("Inbox • jane@example.com")
        item = menu_item("Schedule Send")
        item.actions["AXPress"] = lambda: shown(self.compose, self.sheet)
        self.rig = app_rig(self.compose, menu_bar=menu_bar(("Draft", [item])))
        outlook = ScreenOutlook(self.compose)
        self.schedule = AxSchedule(
            self.rig.app, MenuBar(self.rig.app), outlook, self.rig.app.waiter, Moment
        )
        self.surface = ComposeSurface(self.compose, self.compose, inline=False)

    def button(self, label: str, press: object) -> FakeElement:
        made = element("AXButton", AXDescription=label)

        def act() -> int:
            self.pressed.append(label)
            assert callable(press)
            press()
            return 0

        made.actions["AXPress"] = act
        return made

    def pick(self, day: str) -> None:
        self.day.attributes["AXDescription"] = f"Selected, {day}"

    def close(self) -> None:
        self.sheet.remove()


def day_name(when: datetime) -> str:
    return f"{when.astimezone():%A}, {when.astimezone().day} {when.astimezone():%B}"


def test_the_dialog_takes_the_time_only_on_the_right_day() -> None:
    screen = DialogScreen(day_name(SEND_AT))

    dialog = screen.schedule.prepare(screen.surface, SEND_AT)
    screen.schedule.confirm(dialog)

    assert screen.pressed == ["OK"]


def test_today_is_chosen_with_its_own_button() -> None:
    today = FAKE_NOW + timedelta(minutes=10)
    screen = DialogScreen(day_name(SEND_AT), offers_today=day_name(today))

    screen.schedule.prepare(screen.surface, today.replace(second=0, microsecond=0))

    assert screen.pressed == ["Today"]


def test_another_day_is_refused_and_ok_is_never_pressed() -> None:
    screen = DialogScreen("Friday, 1 January", offers_today="Friday, 1 January")

    with pytest.raises(ComposeError, match="does not offer"):
        screen.schedule.prepare(screen.surface, SEND_AT)
    screen.schedule.cancel(screen.surface)

    assert screen.pressed == ["Today", "Cancel"]


def notice_screen() -> tuple[DialogScreen, FakeElement]:
    screen = DialogScreen(day_name(SEND_AT))
    notice = element("AXStaticText", AXValue=spoken(SEND_AT))
    cancel = element("AXButton", AXDescription="Cancel Send")
    bar = element("AXGroup", notice, cancel, AXIdentifier="InfoBarContainer")
    screen.compose.add(bar)
    question = element(
        "AXSheet", element("AXStaticText", AXValue="Are you sure you want to cancel?")
    )

    def answer(label: str) -> None:
        question.remove()
        if label == "Yes":
            bar.remove()

    question.add(
        screen.button("No", lambda: answer("No")), screen.button("Yes", lambda: answer("Yes"))
    )
    cancel.actions["AXPress"] = lambda: shown(screen.compose, question)
    return screen, bar


def test_cancel_send_answers_its_own_question_with_yes() -> None:
    screen, _bar = notice_screen()

    assert notice_time(screen.schedule.scheduled_notice()) is not None
    screen.schedule.cancel_send()

    assert screen.pressed == ["Yes"]
    assert screen.schedule.scheduled_notice() == ""


def test_a_row_that_is_replaced_while_it_is_checked_is_looked_up_again(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    rig = scheduling_rig()
    show_row = rig.compose.show_row
    refused: list[Node] = []

    def replaced_once(row: Node) -> None:
        if not refused:
            refused.append(row)
            raise ElementNotFoundError("Outlook did not show the mail of the chosen row")
        show_row(row)

    monkeypatch.setattr(rig.compose, "show_row", replaced_once)

    result = rig.service.send(mail(SEND_AT.isoformat()), rig.deadline())

    assert len(refused) == 1
    assert result.status is SendStatus.SCHEDULED


@pytest.mark.parametrize("notice", [SEND_AT, None])
def test_a_mail_that_waits_for_its_time_is_not_scheduled_twice(notice: datetime | None) -> None:
    rig = scheduling_rig(notice)
    rig.service.send(mail(SEND_AT.isoformat()), rig.deadline(90))
    rig.clock.advance(3600)

    with pytest.raises(DuplicateSendError, match="outlook_undo_send"):
        rig.service.send(mail(SEND_AT.isoformat()), rig.deadline(90))

    assert rig.schedule.calls.count("confirm") == 1


@pytest.mark.parametrize("send_at", ["", SEND_AT.isoformat()])
def test_a_waiting_mail_is_found_in_drafts_after_a_restart(send_at: str) -> None:
    rig = scheduling_rig()
    rig.service.send(mail(SEND_AT.isoformat()), rig.deadline(90))
    rig.sends.release_scheduled(SUBJECT)

    with pytest.raises(DuplicateSendError, match="already waits in Drafts"):
        rig.service.send(mail(send_at), rig.deadline(90))

    assert rig.compose.send_presses == 0


def test_a_matching_draft_that_cannot_be_shown_stops_the_send() -> None:
    rig = compose_rig()
    rig.put_in_drafts(SUBJECT, "Hello")

    with pytest.raises(DuplicateSendError, match="did not show whether"):
        rig.service.send(mail(""), rig.deadline(90))


def test_a_cancelled_mail_may_be_sent_again_at_once() -> None:
    rig = scheduling_rig()
    first = rig.service.send(mail(SEND_AT.isoformat()), rig.deadline(90))

    def reopened() -> None:
        rig.compose.show_draft(FakeDraft(subject=SUBJECT, body=f"Hello{SIGNATURE}"))
        rig.put_in_drafts(SUBJECT, "Hello", time_label="9:29 AM")

    rig.schedule.on_cancel_send = reopened
    rig.service.cancel_scheduled(first.message_ref)
    rig.compose.on_row = lambda: ordinary(rig)
    rig.compose.on_send = lambda: rig.deliver_to_sent(SUBJECT)

    assert rig.service.send(mail(""), rig.deadline(90)).status is SendStatus.SENT


def ordinary(rig: ComposeRig) -> None:
    rig.compose.show_draft(FakeDraft(subject=SUBJECT, body=f"Hello{SIGNATURE}"))


def test_a_dialog_that_stays_after_ok_is_not_a_refusal() -> None:
    rig = scheduling_rig()
    sheet = AlertSheet("Set Date and Time", ("OK", "Cancel"), Node(role="AXSheet", handle="s"))

    def stays(_when: datetime) -> None:
        rig.schedule.stays_open = True
        rig.compose.sheets.append((rig.compose.open[-1].window, sheet))

    rig.schedule.on_confirm = stays

    result = rig.service.send(mail(SEND_AT.isoformat()), rig.deadline(90))

    assert result.status is SendStatus.UNCONFIRMED
    assert rig.compose.discards == 0
    assert "alert:Cancel" not in rig.compose.calls
    assert "cancel" not in rig.schedule.calls
    assert any("still open" in note for note in result.notes)
    with pytest.raises(DuplicateSendError):
        rig.service.send(mail(SEND_AT.isoformat()), rig.deadline(90))


def test_another_alert_after_ok_is_still_a_refusal() -> None:
    rig = scheduling_rig()
    sheet = AlertSheet("Label required", ("Cancel",), Node(role="AXSheet", handle="s"))
    rig.schedule.on_confirm = lambda _when: rig.compose.sheets.append(
        (rig.compose.open[-1].window, sheet)
    )

    with pytest.raises(SendRefusedError, match="Label required"):
        rig.service.send(mail(SEND_AT.isoformat()), rig.deadline(90))


def twin_rig(other_time: str) -> tuple[ComposeRig, str]:
    rig, key = cancelling_rig()
    first = rig.outlook.folder_rows_by_name["Drafts"][0]
    second = rig.put_in_drafts(SUBJECT, "Hello", time_label=other_time)
    rig.outlook.folder_rows_by_name["Drafts"] = [first, second]
    rig.outlook.rows = [first, second]
    return rig, key


def test_a_twin_with_another_time_does_not_block_the_cancel() -> None:
    rig, key = twin_rig("8:10 AM")
    rig.compose.clock_shown = "9:28"

    assert rig.service.cancel_scheduled(key).to_record()["status"] == "cancelled"


@pytest.mark.parametrize("clock", ["", "8:10"])
def test_two_waiting_mails_that_look_the_same_are_not_guessed(clock: str) -> None:
    rig, key = twin_rig("8:10 AM")
    rig.compose.clock_shown = clock

    with pytest.raises(AmbiguousTargetError, match="not certain which"):
        rig.service.cancel_scheduled(key)

    assert "cancel_send" not in rig.schedule.calls


def test_a_pane_that_moves_on_before_cancel_send_is_left_alone() -> None:
    rig, key = cancelling_rig()
    rig.compose.row_stays = False

    with pytest.raises(ElementNotFoundError, match="another mail"):
        rig.service.cancel_scheduled(key)

    assert "cancel_send" not in rig.schedule.calls


def test_undo_says_that_a_scheduled_mail_still_waits() -> None:
    rig = scheduling_rig()
    rig.service.send(mail(SEND_AT.isoformat()), rig.deadline(90))

    with pytest.raises(ActionNotVerifiedError, match="later send time"):
        rig.service.undo_send()


def test_the_dialog_is_seen_as_open_until_it_closes() -> None:
    screen = DialogScreen(day_name(SEND_AT))
    dialog = screen.schedule.prepare(screen.surface, SEND_AT)

    assert screen.schedule.is_open(screen.surface)
    screen.schedule.confirm(dialog)
    assert not screen.schedule.is_open(screen.surface)


def test_a_blank_pane_after_cancel_send_is_never_called_cancelled() -> None:
    rig, key = cancelling_rig()
    rig.schedule.on_cancel_send = None

    with pytest.raises(ActionNotVerifiedError, match="may still be scheduled"):
        rig.service.cancel_scheduled(key)


def test_an_unproven_cancel_keeps_the_duplicate_guard() -> None:
    rig = scheduling_rig()
    first = rig.service.send(mail(SEND_AT.isoformat()), rig.deadline(90))

    with pytest.raises(ActionNotVerifiedError):
        rig.service.cancel_scheduled(first.message_ref)
    with pytest.raises(DuplicateSendError):
        rig.service.send(mail(SEND_AT.isoformat()), rig.deadline(90))


def test_a_cancelled_mail_that_shows_nothing_at_first_is_opened_again() -> None:
    rig, key = cancelling_rig()

    def blank() -> None:
        rig.compose.on_row = lambda: ordinary(rig)

    rig.schedule.on_cancel_send = blank

    record = rig.service.cancel_scheduled(key).to_record()

    assert record["status"] == "cancelled"
    assert [call for call in rig.compose.calls if call.startswith("show_row")][1:]
    assert rig.compose.open == []


def test_the_editor_of_another_draft_does_not_prove_a_cancel() -> None:
    rig, key = cancelling_rig()

    def other_editor() -> None:
        rig.compose.show_draft(FakeDraft(subject="Mine"))
        rig.compose.row_stays = False
        rig.compose.on_row = lambda: setattr(rig.schedule, "notice", spoken(SEND_AT))

    rig.schedule.on_cancel_send = other_editor

    with pytest.raises(ActionNotVerifiedError, match="may still be scheduled"):
        rig.service.cancel_scheduled(key)

    assert rig.compose.discards == 0


def waiting_rig(shown: ShownMail | None, subject: str = "Hi", who: str = "Alice") -> ComposeRig:
    rig = compose_rig()
    rig.put_in_drafts(subject, "Hello", who=who)
    rig.compose.pane_mail = shown
    rig.compose.on_row = lambda: setattr(rig.schedule, "notice", spoken(SEND_AT))
    rig.compose.on_send = lambda: rig.deliver_to_sent("Hi")
    return rig


def shown_to(*addresses: str | None, subject: str = "Hi") -> ShownMail:
    people = tuple(RecipientToken(f"{address or ''}", address) for address in addresses)
    return ShownMail(subject, "Hello", people)


def to_bob() -> NewMail:
    return NewMail(to=("bob@example.com",), subject="Hi", body="Hello")


def test_the_same_text_that_waits_for_another_person_does_not_stop_a_send() -> None:
    rig = waiting_rig(shown_to("alice@example.com"))

    assert rig.service.send(to_bob(), rig.deadline(90)).status is SendStatus.SENT


@pytest.mark.parametrize(
    "shown",
    [
        shown_to("Bob@Example.com"),
        shown_to("alice@example.com", "bob@example.com"),
        shown_to("alice@example.com", None),
        shown_to(),
        None,
    ],
)
def test_a_waiting_mail_that_may_reach_the_same_person_stops_the_send(
    shown: ShownMail | None,
) -> None:
    rig = waiting_rig(shown)

    with pytest.raises(DuplicateSendError, match="already waits"):
        rig.service.send(to_bob(), rig.deadline(90))


@pytest.mark.parametrize(
    "who", ["(no recipient)", "alice@example.com", "alice@example.com, carol@example.com"]
)
def test_a_draft_whose_row_rules_the_person_out_is_not_even_opened(who: str) -> None:
    rig = waiting_rig(None, who=who)

    assert rig.service.send(to_bob(), rig.deadline(90)).status is SendStatus.SENT
    assert not any(call.startswith("show_row") for call in rig.compose.calls)


def forward_rig(row_subject: str, shown_subject: str) -> ComposeRig:
    rig = compose_rig(FakeCompose(reply_subject="FW: Project Atlas budget"))
    rig.put_in_drafts(row_subject, "Totally different text")
    rig.compose.pane_mail = shown_to("bob@example.com", subject=shown_subject)
    rig.compose.on_row = lambda: setattr(rig.schedule, "notice", spoken(SEND_AT))
    rig.compose.on_send = lambda: rig.deliver_to_sent("FW: Project Atlas budget")
    return rig


def bare_forward() -> ForwardMail:
    return ForwardMail(key=inbox_key(), to=("bob@example.com",), body="")


@pytest.mark.parametrize(
    ("row_subject", "shown_subject"),
    [
        ("RE: Project Atlas budget", "RE: Project Atlas budget"),
        ("Project Atlas budget", "RE: Project Atlas budget"),
        ("Project Atlas budget", "Project Atlas budget"),
    ],
)
def test_a_forward_without_text_is_not_stopped_by_a_waiting_reply(
    row_subject: str, shown_subject: str
) -> None:
    rig = forward_rig(row_subject, shown_subject)

    assert rig.service.forward(bare_forward(), rig.deadline(90)).status is SendStatus.SENT


@pytest.mark.parametrize("row_subject", ["FW: Project Atlas budget", "Project Atlas budget"])
def test_a_forward_without_text_is_stopped_by_the_same_waiting_forward(row_subject: str) -> None:
    rig = forward_rig(row_subject, "Fwd: Project Atlas budget")

    with pytest.raises(DuplicateSendError, match="already waits"):
        rig.service.forward(bare_forward(), rig.deadline(90))


def test_a_mail_of_the_same_minute_to_another_person_is_never_cancelled_by_order() -> None:
    rig = compose_rig()
    rows = [
        outlook_row(f"{who}, Same,     9:28 AM,        Hello there", handle=who)
        for who in ("Alice Smith", "Bob Ray")
    ]
    drafts = rig.outlook.folder_rows_by_name
    drafts["Drafts"] = rows
    key = rig.service.dispatcher.tracker.drafts()[0].summary.key
    drafts["Drafts"] = rows[::-1]
    rig.outlook.rows = rows[::-1]
    rig.compose.clock_shown = "9:28"
    rig.compose.on_row = lambda: setattr(rig.schedule, "notice", spoken(SEND_AT))

    with pytest.raises(AmbiguousTargetError, match="not certain which"):
        rig.service.cancel_scheduled(key)

    assert "cancel_send" not in rig.schedule.calls


@pytest.mark.parametrize("who", ["alice@example.com, +2", "alice@example.com, bob@example.com"])
def test_a_row_that_may_name_the_person_is_opened(who: str) -> None:
    rig = waiting_rig(None, who=who)

    with pytest.raises(DuplicateSendError, match="already waits"):
        rig.service.send(to_bob(), rig.deadline(90))
