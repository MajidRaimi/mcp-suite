from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from office_mcp.features.calendar.local.layout import event_tables
from office_mcp.features.calendar.local.notes import stored_notes
from office_mcp.features.calendar.local.service import LocalCalendar
from office_mcp.features.outlook.driver import OutlookDriver
from office_mcp.features.outlook.gateway import OutlookGateway
from office_mcp.features.outlook.health import require_working
from office_mcp.features.outlook.local.bodies import StoredBodies
from office_mcp.features.outlook.local.layout import mail_tables
from office_mcp.features.outlook.local.letters import Letters
from office_mcp.features.outlook.local.service import LocalMail
from office_mcp.features.outlook.local.texts import BodyTexts
from office_mcp.shared.changes import ChangeStamp, Settling
from office_mcp.shared.hxstore.blocks import StoreFile, lz4_inflater
from office_mcp.shared.hxstore.index import StoreIndex
from office_mcp.shared.local_store import LocalStore, StoreHealth
from office_mcp.shared.runtime import Runtime
from office_mcp.shared.settings import Settings

MAIL_SETTLES_IN = 4.0
CALENDAR_SETTLES_IN = 120.0
MAIL_SEEN_WITHIN = 60.0
CALENDAR_SEEN_WITHIN = 300.0


@dataclass(frozen=True)
class ChangeStamps:
    apps: ChangeStamp
    calendar: ChangeStamp


@dataclass(frozen=True)
class LocalReading:
    store: LocalStore
    mail: LocalMail
    calendar: LocalCalendar


def change_stamps(settings: Settings) -> ChangeStamps:
    folder = settings.lock_file.parent
    return ChangeStamps(ChangeStamp(folder / "changed"), ChangeStamp(folder / "calendar-changed"))


def store_health(gateway: OutlookGateway, now: Callable[[], datetime]) -> Callable[[], StoreHealth]:
    def check() -> StoreHealth:
        health = require_working(gateway.status_labels(launch=False), now())
        return StoreHealth(health.confirmed, health.warnings)

    return check


def build_local_reading(
    path: Path, runtime: Runtime, outlook: OutlookDriver, stamps: ChangeStamps
) -> LocalReading:
    mail, events = mail_tables(), event_tables()
    index = StoreIndex(StoreFile(path, lz4_inflater()), (*mail.all, *events.all))
    store = LocalStore(index, store_health(outlook.gateway, runtime.now))
    bodies = StoredBodies(index, mail.bodies, path.parent)
    texts = BodyTexts(index, mail, bodies)
    zone = runtime.settings.zone.info
    calendar = LocalCalendar(
        store,
        events,
        stored_notes(index, events.details),
        Settling(stamps.calendar, CALENDAR_SETTLES_IN, CALENDAR_SEEN_WITHIN),
        runtime.today,
        zone,
    )
    local_mail = LocalMail(
        store,
        mail,
        Letters(mail, bodies, zone),
        texts,
        outlook.registry,
        outlook.gateway.focused_tab,
        Settling(stamps.apps, MAIL_SETTLES_IN, MAIL_SEEN_WITHIN),
        runtime.today,
        zone,
        calendar.invitation,
    )
    store.prepare(local_mail.prepare)
    store.follow(texts.update)
    return LocalReading(store, local_mail, calendar)
