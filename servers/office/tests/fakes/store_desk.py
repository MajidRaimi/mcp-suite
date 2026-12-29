from __future__ import annotations

from collections.abc import Sequence
from dataclasses import dataclass, replace
from datetime import date
from pathlib import Path
from typing import Any
from zoneinfo import ZoneInfo

from fakes.store import Obj
from fakes.store_calendar import Booking, calendar_store
from fakes.store_mail import (
    Mail,
    body_file_object,
    mail_store,
)
from office_mcp.features.calendar.local.layout import event_tables
from office_mcp.features.calendar.local.notes import stored_notes
from office_mcp.features.calendar.local.service import LocalCalendar
from office_mcp.features.outlook.local.bodies import StoredBodies
from office_mcp.features.outlook.local.layout import mail_tables
from office_mcp.features.outlook.local.letters import Letters
from office_mcp.features.outlook.local.service import LocalMail, SearchRequest
from office_mcp.features.outlook.local.texts import BodyTexts
from office_mcp.features.outlook.mail.filters import SearchFilters
from office_mcp.features.outlook.mail.search import SearchArea
from office_mcp.features.outlook.models import Email, Summary
from office_mcp.features.outlook.rows import RefRegistry
from office_mcp.features.outlook.service import ListRequest, PanePage
from office_mcp.features.outlook.window import FocusedTab
from office_mcp.shared.changes import ChangeStamp, Settling
from office_mcp.shared.hxstore.blocks import StoreFile, lz4_inflater
from office_mcp.shared.hxstore.index import StoreIndex
from office_mcp.shared.local_store import LocalStore, StoreHealth

ZONE = ZoneInfo("Asia/Riyadh")
TODAY = date(2026, 11, 16)


@dataclass
class Desk:
    mail: LocalMail
    store: LocalStore
    registry: RefRegistry
    settling: Settling

    def rows(self, folder: str = "Inbox", **asked: Any) -> list[Summary]:
        found = self.mail.listing(replace(ListRequest(folder), **asked))
        assert found is not None, self.store.problem
        return list(found[0].summaries)

    def read(self, summary: Summary, page: PanePage | None = None) -> Email:
        found = self.mail.read(summary.key, None, page or PanePage())
        assert found is not None, self.store.problem
        return found[0]

    def search(
        self, query: str = "", area: SearchArea = SearchArea.MAILBOX, **asked: Any
    ) -> list[Summary] | None:
        folder = asked.pop("folder", None)
        request = SearchRequest(query, area, folder, 25, 0, replace(SearchFilters(), **asked))
        found = self.mail.search(request)
        return None if found is None else list(found[0].results)


def desk(
    folder: Path, *mails: Mail, shown: FocusedTab | None = None, extra: Mail | None = None
) -> Desk:
    builder = mail_store(folder, *mails)
    if extra is not None:
        builder.add(*replace(extra, body=None).objects())
        builder.add(body_file_object(extra.key, "~/Files/S0/1/body.dat"))
        stored = folder / "Files" / "S0" / "1" / "body.dat"
        stored.parent.mkdir(parents=True)
        stored.write_text(extra.body or "", encoding="utf-8")
    path = builder.save()
    tables = mail_tables()
    index = StoreIndex(StoreFile(path, lz4_inflater()), tables.all)
    store = LocalStore(index, lambda: StoreHealth(True))
    bodies = StoredBodies(index, tables.bodies, folder)
    texts = BodyTexts(index, tables, bodies)
    registry = RefRegistry()
    settling = Settling(ChangeStamp(folder / "changed"), 60.0)
    mail = LocalMail(
        store,
        tables,
        Letters(tables, bodies, ZONE),
        texts,
        registry,
        lambda: shown,
        settling,
        lambda: TODAY,
        ZONE,
        lambda invite, _received: f"when of {invite}",
    )
    store.prepare(mail.prepare)
    store.follow(texts.update)
    store.refresh()
    return Desk(mail, store, registry, settling)


def local_calendar(folder: Path, *bookings: Booking, extra: Sequence[Obj] = ()) -> LocalCalendar:
    builder = calendar_store(folder, *bookings)
    for item in extra:
        builder.add(item)
    path = builder.save()
    tables = event_tables()
    index = StoreIndex(StoreFile(path, lz4_inflater()), tables.all)
    store = LocalStore(index, lambda: StoreHealth(True))
    calendar = LocalCalendar(
        store,
        tables,
        stored_notes(index, tables.details),
        Settling(ChangeStamp(folder / "calendar-changed"), 300.0),
        lambda: TODAY,
        ZONE,
    )
    store.refresh()
    return calendar
