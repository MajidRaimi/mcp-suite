from __future__ import annotations

from dataclasses import dataclass, field, replace
from functools import partial

import pytest
from fakes.ax_backend import FakeElement, element
from fakes.p1_mail import MailGateway, PaneSpec, mail_rig, mail_row, reading_pane
from fakes.trees import app_rig, outlook_main_window, outlook_rows, window

from office_mcp.features.outlook.actions.reactions import (
    ALREADY,
    INSIDE_ONLY,
    NONE_TO_REMOVE,
    NOT_ALL_READ,
    OTHER_SHOWN,
    PICKER_OPEN,
    SEVERAL_SHOWN,
    UNSURE,
    AxReactionPicker,
    MailReaction,
    ReactionService,
    everyone,
    picker_choice,
)
from office_mcp.features.outlook.models import Reaction
from office_mcp.features.outlook.reading import parse_email
from office_mcp.shared.errors import (
    ActionNotVerifiedError,
    OfficeError,
    RecipientNotAllowedError,
    TargetError,
)
from office_mcp.shared.node import Node
from office_mcp.shared.recipients import RecipientGuard, parse_allowlist

HEART = Reaction("heart", 1)
OWN = ("Jane Doe", "jane@example.com")


def with_reactions(pane: Node, reactions: tuple[Reaction, ...], enabled: bool = True) -> Node:
    top, *rest = pane.children
    react = Node(role="AXButton", description="React", dom_id="ReactionsControl", enabled=enabled)
    shown = [
        Node(role="AXButton", description=f"{item.count} {item.name.title()} reactions")
        for item in reactions
    ]
    return replace(pane, children=(replace(top, children=(*top.children, react, *shown)), *rest))


@dataclass
class FakePicker:
    gateway: MailGateway
    base: Node
    own: str = ""
    works: bool = True
    left_open: bool = False
    calls: list[str] = field(default_factory=list)

    def open(self) -> dict[str, bool]:
        self.calls.append("open")
        names = ("like", "heart", "celebrate", "laugh", "surprised", "sad")
        return {name: name == self.own for name in names}

    def choose(self, name: str) -> None:
        self.calls.append(f"choose:{name}")
        if self.works:
            self.own = "" if name == self.own else name
            shown = (Reaction(self.own, 1),) if self.own else ()
            self.gateway.panes["row0"] = with_reactions(self.base, shown)

    def is_open(self) -> bool:
        return self.left_open


def reactions(
    own: str = "", enabled: bool = True, allowed: str = ""
) -> tuple[ReactionService, FakePicker, str]:
    gateway = MailGateway(rows=outlook_rows(mail_row("Alice Example", "Plan", "9:15", "Numbers")))
    base = reading_pane(PaneSpec(subject="Plan"))
    shown = (Reaction(own, 1),) if own else ()
    gateway.panes["row0"] = with_reactions(base, shown, enabled)
    rig = mail_rig(gateway)
    picker = FakePicker(gateway, base, own)
    guard = RecipientGuard(parse_allowlist(allowed), "", lambda: OWN[1])
    service = ReactionService(rig.core, gateway, picker, guard, rig.rig.driver.waiter)
    return service, picker, rig.mail.conversations("Inbox", False, None, 0)[0].key


def test_a_reaction_is_added_read_back_and_taken_away_again() -> None:
    service, picker, key = reactions()

    added = service.react(key, MailReaction.LOVE, False, None).to_record()["results"][0]
    removed = service.react(key, MailReaction.LOVE, True, None).to_record()["results"][0]

    assert (added["verified"], added["reactions"]) == (True, [{"name": "heart", "count": 1}])
    assert (removed["verified"], removed["reactions"]) == (True, [])
    assert [call for call in picker.calls if call.startswith("choose")] == ["choose:heart"] * 2


@pytest.mark.parametrize(
    ("own", "remove", "detail"),
    [("heart", False, ALREADY), ("", True, NONE_TO_REMOVE)],
)
def test_nothing_is_pressed_when_it_is_as_asked(own: str, remove: bool, detail: str) -> None:
    service, picker, key = reactions(own=own)

    record = service.react(key, MailReaction.LOVE, remove, None).to_record()["results"][0]

    assert (record["ok"], record["detail"]) == (True, detail)
    assert not [call for call in picker.calls if call.startswith("choose")]


def test_a_reaction_that_does_not_show_is_not_verified() -> None:
    service, picker, key = reactions()
    picker.works = False

    record = service.react(key, MailReaction.LIKE, False, None).to_record()["results"][0]

    assert (record["verified"], record["detail"]) == (False, UNSURE)


def test_a_pane_with_two_messages_is_refused() -> None:
    service, picker, key = reactions()
    shown = picker.gateway.panes["row0"]
    picker.gateway.panes["row0"] = replace(shown, children=(*shown.children, *shown.children))

    with pytest.raises(TargetError, match=SEVERAL_SHOWN[:30]):
        service.react(key, MailReaction.LIKE, False, None)
    assert picker.calls == []


def test_nothing_is_chosen_when_another_mail_is_shown_meanwhile(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    service, picker, key = reactions()
    other = with_reactions(
        reading_pane(PaneSpec(subject="Plan", to=(("Bob Example", "bob@example.com"),))), ()
    )
    opening = picker.open

    def switched() -> dict[str, bool]:
        picker.gateway.panes["row0"] = other
        return opening()

    monkeypatch.setattr(picker, "open", switched)

    with pytest.raises(TargetError, match=OTHER_SHOWN[:30]):
        service.react(key, MailReaction.LIKE, False, None)
    assert picker.calls == ["open"]


def test_the_button_is_off_for_mail_from_outside() -> None:
    service, picker, key = reactions(enabled=False)

    with pytest.raises(TargetError, match=INSIDE_ONLY):
        service.react(key, MailReaction.LIKE, False, None)
    assert picker.calls == []


def test_only_mail_among_allowed_people_can_get_a_reaction() -> None:
    allowed, _, key = reactions(allowed="alice@example.com,outlook:self")
    refused, picker, other = reactions(allowed="outlook:self")

    assert allowed.react(key, MailReaction.LIKE, False, None).items[0].verified
    with pytest.raises(RecipientNotAllowedError):
        refused.react(other, MailReaction.LIKE, False, None)
    assert picker.calls == []


@pytest.mark.parametrize("kind", ["hidden", "nameless", "nobody"])
def test_a_mail_with_an_address_that_cannot_be_read_is_refused(kind: str) -> None:
    email = parse_email(reading_pane(PaneSpec(subject="Plan")))
    assert email is not None
    person = email.recipients["to"][0]
    unread = {
        "hidden": replace(email, hidden_recipients={"to": 2}),
        "nameless": replace(email, recipients={"to": [person, replace(person, email="")]}),
        "nobody": replace(email, recipients={}),
    }

    assert everyone(email) == ("alice@example.com", OWN[1])
    with pytest.raises(TargetError, match=NOT_ALL_READ[:30]):
        everyone(unread[kind])


@pytest.mark.parametrize(
    ("title", "choice"),
    [
        ("Like No Skin Tone", ("like", False)),
        ("Heart, selected", ("heart", True)),
        ("Like Medium Skin Tone, selected", ("like", True)),
    ],
)
def test_picker_titles(title: str, choice: tuple[str, bool]) -> None:
    assert picker_choice(title) == choice


def picker_rig(shown: bool) -> tuple[AxReactionPicker, list[str], list[FakeElement]]:
    log: list[str] = []
    react = element("AXButton", AXDescription="React", AXIdentifier="ReactionsControl")
    rig = app_rig(outlook_main_window(react))
    windows = rig.root.attributes["AXWindows"]
    assert isinstance(windows, list)
    titles = ("Like No Skin Tone", "Heart, selected", "More")
    buttons = [element("AXButton", AXTitle=title) for title in titles]
    picker = window("", element("AXGroup", *buttons), AXSubrole="AXUnknown")

    def toggle() -> None:
        log.append("react")
        if picker in windows:
            windows.remove(picker)
        else:
            windows.append(picker)

    react.actions["AXPress"] = toggle
    buttons[1].actions["AXPress"] = lambda: log.append("heart")
    if shown:
        windows.append(picker)
    gateway = MailGateway()
    gateway.rows = outlook_rows("  Alice Example, Plan,   9:15,      Numbers")
    gateway.panes["row0"] = Node(
        role="AXGroup",
        children=(
            Node(role="AXButton", description="React", dom_id="ReactionsControl", handle=react),
        ),
    )
    gateway.selected = {"row0"}
    return AxReactionPicker(rig.app, gateway, rig.app.waiter), log, windows


def test_the_picker_is_opened_read_and_pressed() -> None:
    picker, log, _ = picker_rig(False)

    assert not picker.is_open()
    assert picker.open() == {"like": False, "heart": True}
    picker.choose("heart")

    assert picker.is_open()
    assert log == ["react", "heart"]


def test_a_picker_that_was_open_before_is_not_used() -> None:
    service, picker, key = reactions()
    picker.left_open = True

    with pytest.raises(ActionNotVerifiedError, match=PICKER_OPEN[:40]):
        service.react(key, MailReaction.LIKE, False, None)
    assert picker.calls == []


def test_a_reaction_that_is_not_in_the_picker_is_not_guessed() -> None:
    picker, log, _ = picker_rig(True)

    with pytest.raises(OfficeError, match="no 'sad'"):
        picker.choose("sad")
    assert log == []


def test_a_like_is_pressed_again_on_the_tone_without_color() -> None:
    picker, log, windows = picker_rig(True)
    first = windows[-1].children[0].children[0]
    tones = [
        element("AXButton", AXTitle=f"Like {tone} Skin Tone") for tone in ("No", "Light", "Dark")
    ]
    for tone in tones:
        tone.actions["AXPress"] = partial(log.append, str(tone.attributes["AXTitle"]))

    def show_tones() -> None:
        windows[-1] = window("", *tones, AXSubrole="AXUnknown")

    first.actions["AXPress"] = show_tones
    picker.choose("like")

    assert log == ["Like No Skin Tone"]
