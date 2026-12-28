from __future__ import annotations

from collections.abc import Callable

from office_mcp.features.people.card import parse_contact_card
from office_mcp.features.people.gateway import PeopleGateway
from office_mcp.features.people.matching import fits, parse_hit, resolve
from office_mcp.features.people.models import ContactCard, DirectoryHit, Resolved
from office_mcp.shared.errors import (
    ElementNotFoundError,
    TargetError,
    UiTimeoutError,
)
from office_mcp.shared.waiting import Waiter

IDLE_SECONDS = 1.0
ANSWER_SECONDS = 5.0
POLL_SECONDS = 0.3
SURE_ROUNDS = 2
UNSURE_ROUNDS = 4
CARD_SECONDS = 10.0
DETAIL_SECONDS = 5.0
GLANCE_SECONDS = 2.5


class PeopleFinder:
    def __init__(self, gateway: PeopleGateway, waiter: Waiter) -> None:
        self._gateway = gateway
        self._waiter = waiter

    def search(self, query: str) -> tuple[DirectoryHit, ...]:
        self._gateway.focus_search()
        self._waiter.until(lambda: self._gateway.suggestions() or None, IDLE_SECONDS)
        idle = self._gateway.suggestions()
        self._gateway.type_query(query)
        rows, answered = self._settled(query, idle)
        hits = unique_hits(rows)
        return hits if answered else tuple(hit for hit in hits if fits(hit, query))

    def resolve(self, query: str) -> Resolved:
        return resolve(query, self.search(query))

    def open_card(self, hit: DirectoryHit) -> ContactCard:
        try:
            self._gateway.open_card(hit)
        except ElementNotFoundError:
            self.search(hit.email)
            self._gateway.open_card(hit)
        return self.read_card(hit.address, lambda card: card.looks_like_a_person, GLANCE_SECONDS)

    def read_card(
        self,
        address: str | None,
        complete: Callable[[ContactCard], bool],
        patience: float = DETAIL_SECONDS,
    ) -> ContactCard:
        card = self._waiter.require(
            self._card_with_email,
            lambda: UiTimeoutError("Outlook did not show the contact window in time"),
            CARD_SECONDS,
        )
        require_address(card, address)
        finished = self._waiter.until(lambda: self._complete_card(complete), patience)
        final = finished or self._card_with_email() or card
        require_address(final, address)
        return final

    def _complete_card(self, complete: Callable[[ContactCard], bool]) -> ContactCard | None:
        card = self._card_with_email()
        return card if card is not None and complete(card) else None

    def _card_with_email(self) -> ContactCard | None:
        window = self._gateway.card()
        card = parse_contact_card(window) if window is not None else None
        return card if card is not None and card.email else None

    def _settled(self, query: str, idle: tuple[str, ...]) -> tuple[tuple[str, ...], bool]:
        deadline = self._waiter.clock() + ANSWER_SECONDS
        previous: tuple[str, ...] = ()
        rounds = 0
        while self._waiter.clock() < deadline:
            rows = self._gateway.suggestions()
            rounds = rounds + 1 if rows == previous else 1
            previous = rows
            if rows and rows != idle and rounds >= rounds_needed(rows, query):
                return rows, True
            self._waiter.sleep(POLL_SECONDS)
        return previous, bool(previous) and previous != idle


def rounds_needed(rows: tuple[str, ...], query: str) -> int:
    hits = [parse_hit(row) for row in rows]
    sure = all(hit is not None and fits(hit, query) for hit in hits)
    return SURE_ROUNDS if sure else UNSURE_ROUNDS


def unique_hits(rows: tuple[str, ...]) -> tuple[DirectoryHit, ...]:
    found: dict[str, DirectoryHit] = {}
    for row in rows:
        hit = parse_hit(row)
        if hit is not None:
            found.setdefault(hit.address, hit)
    return tuple(found.values())


def require_address(card: ContactCard, address: str | None) -> None:
    if address is not None and (card.email or "").casefold() != address.casefold():
        raise TargetError(
            f"Outlook opened the contact card of {card.email} instead of {address}, so it was "
            "not used."
        )
