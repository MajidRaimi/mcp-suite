from __future__ import annotations

import pytest
from fakes.guard import RecordingGuard
from fakes.p5_rig import ALICE, OWN_ADDRESS, SELF_THREAD, WritingRig, standard_chats, writing_rig
from fakes.p5_world import (
    NEW_MESSAGE_HANDLE,
    FakeChat,
    FakePerson,
    TeamsWorld,
    WorldOptions,
    direct_thread,
    other,
    own,
)

from office_mcp.features.teams.writing.newchat import draft_thread_id, one_to_one_thread
from office_mcp.features.teams.writing.send import SendRequest
from office_mcp.shared.errors import (
    AmbiguousTargetError,
    ComposeBusyError,
    DuplicateSendError,
    ForbiddenActionError,
    OfficeError,
    PersonaViolationError,
    RecipientNotAllowedError,
    TargetError,
    TargetNotFoundError,
)
from office_mcp.shared.node import Node

HELLO = "Thanks, I will check it today."
CAROL = FakePerson("carol@example.com", "Carol Sample", "11111111-0000-4000-8000-000000000003")
DAN = FakePerson("dan@example.com", "Dan Example", "bbbbbbbb-0000-4000-8000-000000000004")
CAROL_THREAD = direct_thread(CAROL.guid)
DAN_THREAD = direct_thread(DAN.guid)
GUEST_THREAD = direct_thread("cccccccc-0000-4000-8000-000000000005")
OTHER_THREAD = direct_thread("dddddddd-0000-4000-8000-000000000006")
GROUP_THREAD = "19:guestgroup@thread.v2"
CARD_TRAPS = {"card-chat", "card-send", "card-message", "call"}


def world(
    *people: FakePerson,
    options: WorldOptions | None = None,
    carol_listed: bool = True,
) -> TeamsWorld:
    carol = FakeChat(
        CAROL_THREAD,
        CAROL.name,
        participants=[CAROL.name],
        messages=[other(1790000005000, CAROL.name, "Is the plan ready?")],
        listed=carol_listed,
    )
    dan = FakeChat(DAN_THREAD, DAN.name, participants=[DAN.name], listed=False)
    return TeamsWorld(
        [*standard_chats(), carol, dan],
        open_thread=ALICE,
        options=options,
        people=list(people or (CAROL, DAN)),
    )


def send(rig: WritingRig, chat: str, dry_run: bool = False, text: str = HELLO) -> dict[str, object]:
    request = SendRequest(chat=chat, text=text, dry_run=dry_run)
    return rig.service.send(request, rig.deadline(90)).to_record()


def refused(rig: WritingRig, chat: str, error: type[OfficeError], match: str) -> None:
    with pytest.raises(error, match=match):
        send(rig, chat)
    assert rig.world.commits == 0
    assert rig.world.pasteboard.writes == []
    assert not CARD_TRAPS.intersection(str(handle) for handle in rig.world.pressed)


def test_an_existing_chat_with_that_person_is_reused() -> None:
    rig = writing_rig(world())

    record = send(rig, "  Carol@Example.com ")

    assert record["status"] == "sent"
    assert record["targets"] == [CAROL_THREAD]
    assert record["recipient"] == "carol@example.com"
    assert record["new_message"] is False
    assert rig.world.chat(CAROL_THREAD).messages[-1].text == HELLO
    assert CAROL_THREAD in rig.world.pressed
    assert rig.world.form is None
    assert rig.world.open_thread == ALICE
    assert not CARD_TRAPS.intersection(str(handle) for handle in rig.world.pressed)


def test_a_person_without_a_chat_gets_a_new_one_from_the_new_message_form() -> None:
    rig = writing_rig(world())

    record = send(rig, "dan@example.com")

    assert record["status"] == "sent" and record["verified"] is True
    assert record["targets"] == [DAN_THREAD]
    assert record["new_message"] is True
    assert [item.text for item in rig.world.chat(DAN_THREAD).messages] == [HELLO]
    assert rig.world.commits == 1
    assert rig.world.open_thread == ALICE


def test_an_older_chat_the_list_hides_is_continued_with_its_history_in_view() -> None:
    rig = writing_rig(world(carol_listed=False))

    record = send(rig, "carol@example.com")

    assert record["new_message"] is True
    assert rig.guard.reviewed[-1].context == "Is the plan ready?"
    assert [item.text for item in rig.world.chat(CAROL_THREAD).messages][-1] == HELLO


def test_repeated_text_is_refused_in_a_hidden_older_chat() -> None:
    hidden = world(carol_listed=False)
    hidden.chat(CAROL_THREAD).messages.append(own(1790000006000, HELLO))

    refused(writing_rig(hidden), "carol@example.com", DuplicateSendError, "already says the same")


def test_dry_run_types_nothing_and_leaves_no_recipient_behind() -> None:
    rig = writing_rig(world())

    record = send(rig, "dan@example.com", dry_run=True)

    assert record["status"] == "dry_run"
    assert record["targets"] == [DAN_THREAD]
    assert rig.world.commits == 0 and rig.world.pasteboard.writes == []
    assert rig.world.form is None
    assert ("chip", 0) in rig.world.pressed
    assert rig.world.open_thread == ALICE


def test_the_address_on_the_card_must_match_exactly() -> None:
    lookalike = FakePerson(
        "carol@example.com", "Carol Sample", CAROL.guid, card_address="carol.s@example.com"
    )

    refused(writing_rig(world(lookalike)), "carol@example.com", TargetError, "carol.s@example.com")


def test_a_card_without_an_address_is_refused() -> None:
    silent = FakePerson("carol@example.com", "Carol Sample", CAROL.guid, card_address="")

    refused(writing_rig(world(silent)), "carol@example.com", TargetError, "did not show an email")


def test_an_unknown_address_is_refused_without_picking_the_no_match_line() -> None:
    rig = writing_rig(world())

    refused(rig, "nobody@example.com", TargetNotFoundError, "found nobody")

    assert not any(handle == ("option", 0) for handle in rig.world.pressed)


def test_several_matches_are_refused() -> None:
    twin = FakePerson("carol@example.com", "Carol Other", DAN.guid)

    refused(writing_rig(world(CAROL, twin)), "carol@example.com", AmbiguousTargetError, "several")


@pytest.mark.parametrize(
    "chip",
    [
        "recipient-line-entry-19:atlasteam@thread.v2",
        "recipient-line-entry-8:live:carol",
        "recipient-line-entry-28:bot",
    ],
)
def test_groups_bots_and_outsiders_are_refused(chip: str) -> None:
    group = FakePerson("team@example.com", "Atlas team", "", chip=chip)

    refused(writing_rig(world(group)), "team@example.com", ForbiddenActionError, "one person")


def test_the_allowlist_is_checked_before_any_ui() -> None:
    rig = writing_rig(world(), allowlist="alice@example.com")

    refused(rig, "carol@example.com", RecipientNotAllowedError, "carol@example.com")

    assert rig.world.snapshots == 0


def test_the_allowlist_is_checked_again_on_the_resolved_chat() -> None:
    rig = writing_rig(world(), allowlist="carol@example.com")

    refused(rig, "carol@example.com", RecipientNotAllowedError, f"teams:{CAROL_THREAD}")

    assert CAROL_THREAD not in rig.world.pressed
    assert rig.world.open_thread == ALICE


def test_an_allowlist_with_the_address_and_its_chat_lets_the_message_through() -> None:
    rig = writing_rig(world(), allowlist=f"dan@example.com,teams:{DAN_THREAD}")

    assert send(rig, "dan@example.com")["status"] == "sent"


def test_the_owners_own_address_opens_the_notes_chat_without_the_picker() -> None:
    rig = writing_rig(world(), allowlist=f"{OWN_ADDRESS},teams:self")

    record = send(rig, OWN_ADDRESS)

    assert NEW_MESSAGE_HANDLE not in rig.world.pressed

    assert record["targets"] == [SELF_THREAD]
    assert rig.world.chat(SELF_THREAD).messages[-1].text == HELLO


def world_with_a_chat_named(name: str, *threads: str) -> TeamsWorld:
    named = [FakeChat(thread, name, participants=[name]) for thread in threads]
    return TeamsWorld([*standard_chats(), *named], open_thread=ALICE, people=[CAROL, DAN])


def test_a_chat_that_shows_an_address_as_its_name_is_used_without_the_picker() -> None:
    rig = writing_rig(world_with_a_chat_named("Guest@Example.org", GUEST_THREAD))

    record = send(rig, "guest@example.org")

    assert record["status"] == "sent"
    assert record["targets"] == [GUEST_THREAD]
    assert record["new_message"] is False
    assert NEW_MESSAGE_HANDLE not in rig.world.pressed
    assert rig.world.open_thread == ALICE


def test_a_chat_named_like_an_address_still_needs_its_thread_on_the_allowlist() -> None:
    rig = writing_rig(
        world_with_a_chat_named("guest@example.org", GUEST_THREAD), allowlist="guest@example.org"
    )

    refused(rig, "guest@example.org", RecipientNotAllowedError, f"teams:{GUEST_THREAD}")


@pytest.mark.parametrize("threads", [(GROUP_THREAD,), (GUEST_THREAD, OTHER_THREAD)])
def test_a_group_or_two_chats_named_like_an_address_do_not_stand_in_for_the_person(
    threads: tuple[str, ...],
) -> None:
    rig = writing_rig(world_with_a_chat_named("guest@example.org", *threads))

    refused(rig, "guest@example.org", TargetNotFoundError, "found nobody")


def test_an_unfinished_new_message_is_left_untouched() -> None:
    busy = world()
    rig = writing_rig(busy)
    busy.press(node_with(busy, NEW_MESSAGE_HANDLE))
    assert busy.form is not None
    busy.form.picked.append(DAN)

    refused(rig, "carol@example.com", ComposeBusyError, "finish or close it first")

    assert busy.form is not None and busy.form.picked == [DAN]


def test_the_persona_rules_still_run_first() -> None:
    rig = writing_rig(world(), guard=RecordingGuard([PersonaViolationError([])]))

    with pytest.raises(PersonaViolationError):
        send(rig, "carol@example.com")

    assert rig.world.snapshots == 0


def test_thread_ids_of_one_to_one_chats_are_ordered() -> None:
    low = "11111111-0000-4000-8000-000000000003"
    high = "ffffffff-0000-4000-8000-000000000003"

    assert one_to_one_thread(high, low) == f"19:{low}_{high}@unq.gbl.spaces"
    assert one_to_one_thread(low, high) == f"19:{low}_{high}@unq.gbl.spaces"
    assert one_to_one_thread(low, low) == "48:notes"


def test_the_form_counts_as_a_chat_only_with_exactly_one_person() -> None:
    shown = world()
    shown.press(node_with(shown, NEW_MESSAGE_HANDLE))
    assert draft_thread_id(shown.snapshot()) is None
    assert shown.form is not None
    shown.form.picked.append(DAN)
    assert draft_thread_id(shown.snapshot()) == DAN_THREAD
    shown.form.picked.append(CAROL)
    assert draft_thread_id(shown.snapshot()) is None


def node_with(shown: TeamsWorld, handle: object) -> Node:
    found = shown.snapshot().find(lambda node: node.handle == handle)
    assert found is not None
    return found
