from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

from office_mcp.features.outlook.actions.watch import Target
from office_mcp.shared.results import ItemResult


@dataclass(frozen=True)
class DetailedItem(ItemResult):
    facts: tuple[tuple[str, object], ...] = field(default=())

    def to_record(self) -> dict[str, Any]:
        return {**super().to_record(), **dict(self.facts)}


def detailed(item: ItemResult, **facts: object) -> DetailedItem:
    return DetailedItem(
        ref=item.ref,
        ok=item.ok,
        label=item.label,
        location=item.location,
        verified=item.verified,
        detail=item.detail,
        facts=tuple(facts.items()),
    )


def in_place(target: Target, ok: bool, verified: bool, details: list[str]) -> ItemResult:
    return ItemResult(
        ref=target.key,
        ok=ok,
        label=target.label,
        location=target.folder,
        verified=verified,
        detail="; ".join(details),
    )
