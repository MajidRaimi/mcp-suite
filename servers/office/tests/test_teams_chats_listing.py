from __future__ import annotations

from datetime import date

import pytest
from fakes.clock import FakeClock, fake_waiter
from fakes.teams_gateway import FakeTeamsGateway
from fakes.trees import chat_row, static, teams_window

from office_mcp.features.teams.chats.listing import (
    MAX_LOADS,
    OUT_OF_TIME,
    STOPPED,
    ChatLister,
    ChatQuery,
)
from office_mcp.features.teams.chats.recency import ChatOrder, label_minutes
from office_mcp.features.teams.chats.sections import more_row, owner_id, section_rows
from office_mcp.features.teams.chats.service import ChatService
from office_mcp.shared.cleanup import CleanupStack
from office_mcp.shared.node import Node
from office_mcp.shared.runner import Deadline

TODAY = date(2026, 12, 28)
TENANT = "cccccccc-0000-4000-8000-000000000009"
OWNER = "aaaaaaaa-0000-4000-8000-000000000001"
FAVORITES = f"{TENANT}~{OWNER}~Favorites"
RECENT = f"{TENANT}~{OWNER}~RecentChats"
CUSTOM = "bbbbbbbb-0000-4000-8000-000000000002"
BATCH = 3


def section(name: str, dom_id: str, rows: list[Node]) -> Node:
    marker = Node(
        role="AXGroup", dom_id=dom_id, children=(Node(role="AXGroup", children=(static(name),)),)
    )
    group = Node(role="AXGroup", subrole="AXApplicationGroup", children=tuple(rows))
    return Node(
        role="AXRow", subrole="AXOutlineRow", title=name, handle=dom_id, children=(marker, group)
    )


def plain_row(title: str, dom_id: str = "") -> Node:
    children = (Node(role="AXGroup", dom_id=dom_id),) if dom_id else ()
    return Node(role="AXRow", subrole="AXOutlineRow", title=title, handle=title, children=children)


def see_more() -> Node:
    badge = Node(
        role="AXGroup",
        dom_id=f"badge-count-indicator-load-next-page-button-{RECENT}",
        children=(static("2"),),
    )
    return Node(
        role="AXRow",
        subrole="AXOutlineRow",
        title="See more 2 Badged chats",
        handle="see-more",
        children=(badge,),
    )


class ChatListDesk:
    def __init__(self, older: int = 0, loads: bool = True) -> None:
        self.gateway = FakeTeamsGateway([])
        self.gateway.open_state = {FAVORITES: True, CUSTOM: False, RECENT: True, "Copilot": False}
        self.gateway.on_press = self.press
        self.older = older
        self.shown = 0
        self.loads = loads
        self.gateway.show(self.render())

    def press(self, node: Node) -> None:
        if node.handle == "see-more" and self.loads:
            self.shown = min(self.shown + BATCH, self.older)
        elif node.handle in self.gateway.open_state:
            self.gateway.open_state[node.handle] = not self.gateway.open_state[node.handle]
        self.gateway.show(self.render())

    def render(self) -> Node:
        hidden = [chat_row("19:team", "Atlas crew", "Erin: hi", "12/27", kind="Group chat")]
        recent = [
            chat_row("19:late", "Omar Haddad", "one question", "4:09 PM"),
            chat_row("19:early", "Jane Doe", "thanks", "9:30 AM"),
            chat_row("19:old", "Bob Sample", "done", "11/29"),
        ]
        recent += [
            chat_row(f"19:o{index}", f"Old chat {index}", "x", "10/1")
            for index in range(self.shown)
        ]
        rows = [
            plain_row("Copilot"),
            section("Favorites", FAVORITES, [chat_row("19:fav", "Alice Example", "ok", "12/27")]),
            section("Atlas", CUSTOM, hidden if self.gateway.open_state[CUSTOM] else []),
            section("Chats", RECENT, recent),
        ]
        if self.shown < self.older or not self.loads:
            rows.append(see_more())
        return teams_window("Chat | Omar Haddad", rows, [])


def lister(desk: ChatListDesk) -> ChatLister:
    waiter = fake_waiter()
    chats = ChatService(desk.gateway, lambda: TODAY, waiter)
    return ChatLister(desk.gateway, chats, waiter)


def test_sections_are_told_apart_from_other_rows_by_their_ids() -> None:
    root = ChatListDesk(older=9).render()

    assert [row.name for row in section_rows(root)] == ["Favorites", "Atlas", "Chats"]
    assert owner_id(root) == OWNER
    found = more_row(root)
    assert found is not None and found.handle == "see-more"


@pytest.mark.parametrize(
    ("label", "minutes"),
    [
        ("4:09 PM", 969),
        ("12:05 AM", 5),
        ("12:30 PM", 750),
        ("16:09", 969),
        ("12/27", None),
        ("", None),
    ],
)
def test_clock_labels_become_minutes(label: str, minutes: int | None) -> None:
    assert label_minutes(label) == minutes


def test_section_order_is_the_order_of_the_list() -> None:
    desk = ChatListDesk(older=9)

    listing = lister(desk).read(CleanupStack(), ChatQuery())

    assert [chat.thread_id for chat in listing.chats] == [
        "19:fav",
        "19:late",
        "19:early",
        "19:old",
    ]
    assert listing.collapsed == ("Atlas",)
    assert listing.more_available is True
    assert desk.gateway.pressed == []


def test_recent_order_puts_the_newest_first_across_sections() -> None:
    query = ChatQuery(order=ChatOrder.RECENT)

    listing = lister(ChatListDesk()).read(CleanupStack(), query)

    assert [(chat.name, chat.time_label) for chat in listing.chats] == [
        ("Omar Haddad", "4:09 PM"),
        ("Jane Doe", "9:30 AM"),
        ("Alice Example", "12/27"),
        ("Bob Sample", "11/29"),
    ]


def test_expand_opens_sections_loads_older_chats_and_closes_the_sections_again() -> None:
    desk = ChatListDesk(older=9)
    cleanup = CleanupStack()
    query = ChatQuery(order=ChatOrder.RECENT, limit=8, expand=True)

    with cleanup:
        listing = lister(desk).read(cleanup, query)
        assert desk.gateway.open_state[CUSTOM] is True

    assert len(listing.chats) == 8
    assert "Atlas crew" in [chat.name for chat in listing.chats]
    assert desk.gateway.pressed == [CUSTOM, "see-more", CUSTOM]
    assert desk.gateway.open_state[CUSTOM] is False
    assert listing.collapsed == ()


def test_expand_stops_with_a_note_when_see_more_loads_nothing() -> None:
    desk = ChatListDesk(older=9, loads=False)

    listing = lister(desk).read(CleanupStack(), ChatQuery(expand=True))

    assert desk.gateway.pressed.count("see-more") == 1
    assert listing.notes == (STOPPED,)


def test_expand_is_bounded() -> None:
    desk = ChatListDesk(older=1000)

    listing = lister(desk).read(CleanupStack(), ChatQuery(expand=True))

    assert desk.gateway.pressed.count("see-more") == MAX_LOADS
    assert listing.more_available is True


def test_expand_leaves_time_for_putting_the_view_back() -> None:
    desk = ChatListDesk(older=9)

    listing = lister(desk).read(
        CleanupStack(), ChatQuery(expand=True), Deadline.after(FakeClock(), 5.0)
    )

    assert "see-more" not in desk.gateway.pressed
    assert listing.notes == (OUT_OF_TIME,)


def test_offset_and_limit_page_through_the_filtered_chats() -> None:
    listing = lister(ChatListDesk(older=0)).read(CleanupStack(), ChatQuery(limit=2, offset=2))

    assert [chat.thread_id for chat in listing.chats] == ["19:early", "19:old"]
    assert (listing.offset, listing.total) == (2, 4)
