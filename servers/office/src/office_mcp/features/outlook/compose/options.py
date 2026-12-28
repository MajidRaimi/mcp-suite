from __future__ import annotations

from collections.abc import Sequence
from dataclasses import dataclass
from enum import StrEnum
from typing import Protocol

from office_mcp.features.outlook.compose.gateway import ComposeSurface
from office_mcp.shared.errors import ComposeError

MAX_SIGNATURE_NAME = 120


class Importance(StrEnum):
    HIGH = "high"
    LOW = "low"


class Receipt(StrEnum):
    DELIVERY = "delivery"
    READ = "read"


class Protection(StrEnum):
    ENCRYPT_ONLY = "encrypt_only"
    DO_NOT_FORWARD = "do_not_forward"


@dataclass(frozen=True)
class MailOptions:
    attachments: tuple[str, ...] = ()
    importance: Importance | None = None
    receipts: tuple[Receipt, ...] = ()
    protection: Protection | None = None
    signature: str = ""
    send_at: str = ""

    def to_record(self) -> dict[str, object]:
        shown: dict[str, object] = {}
        if self.importance is not None:
            shown["importance"] = self.importance.value
        if self.receipts:
            shown["receipts"] = [receipt.value for receipt in self.receipts]
        if self.protection is not None:
            shown["protection"] = self.protection.value
        if self.signature:
            shown["signature"] = self.signature
        return shown


NO_OPTIONS = MailOptions()


class OptionsGateway(Protocol):
    def importance(self, surface: ComposeSurface) -> Importance | None: ...

    def set_importance(self, surface: ComposeSurface, wanted: Importance) -> None: ...

    def receipts(self, surface: ComposeSurface) -> frozenset[Receipt]: ...

    def request_receipt(self, surface: ComposeSurface, wanted: Receipt) -> None: ...

    def protection(self, surface: ComposeSurface) -> Protection | None: ...

    def protect(self, surface: ComposeSurface, wanted: Protection) -> None: ...

    def signatures(self, surface: ComposeSurface) -> tuple[str, ...]: ...

    def choose_signature(self, surface: ComposeSurface, name: str) -> None: ...


def validate_options(options: MailOptions) -> MailOptions:
    if len(set(options.receipts)) != len(options.receipts):
        raise ComposeError("each receipt may be named once")
    if len(options.signature) > MAX_SIGNATURE_NAME or "\n" in options.signature:
        raise ComposeError(f"signature takes one name of at most {MAX_SIGNATURE_NAME} characters")
    return options


def apply_options(gateway: OptionsGateway, surface: ComposeSurface, options: MailOptions) -> None:
    if options.protection is not None and gateway.protection(surface) is not options.protection:
        gateway.protect(surface, options.protection)
    if options.importance is not None and gateway.importance(surface) is not options.importance:
        gateway.set_importance(surface, options.importance)
    requested = gateway.receipts(surface) if options.receipts else frozenset()
    for receipt in options.receipts:
        if receipt not in requested:
            gateway.request_receipt(surface, receipt)
    require_options(gateway, surface, options)


def require_options(gateway: OptionsGateway, surface: ComposeSurface, options: MailOptions) -> None:
    failed = missing_options(gateway, surface, options)
    if failed:
        raise ComposeError(
            f"the compose does not show the wanted {', '.join(failed)}, so nothing was sent"
        )


def missing_options(
    gateway: OptionsGateway, surface: ComposeSurface, options: MailOptions
) -> Sequence[str]:
    failed: list[str] = []
    if options.protection is not None and gateway.protection(surface) is not options.protection:
        failed.append(f"protection {options.protection.value}")
    if options.importance is not None and gateway.importance(surface) is not options.importance:
        failed.append(f"{options.importance.value} importance")
    if options.receipts:
        requested = gateway.receipts(surface)
        failed.extend(
            f"{receipt.value} receipt" for receipt in options.receipts if receipt not in requested
        )
    return failed
