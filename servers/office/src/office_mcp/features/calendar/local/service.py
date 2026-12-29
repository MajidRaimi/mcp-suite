from __future__ import annotations

from collections import Counter, defaultdict
from collections.abc import Callable, Iterable
from dataclasses import dataclass, replace
from datetime import UTC, date, datetime, time, timedelta, tzinfo

from office_mcp.features.calendar.local.layout import (
    LISTED_AT_MOST,
    EventTables,
    Invitee,
    StoredEvent,
)
from office_mcp.features.calendar.local.notes import Notes
from office_mcp.features.calendar.locations import require_event_id
from office_mcp.features.calendar.models import (
    Attendee,
    AttendeeList,
    CalendarEvent,
    EventDetails,
    EventListing,
    EventPage,
    EventQuery,
    EventReference,
    MyResponse,
    Peek,
    Responses,
    sort_key,
)
from office_mcp.features.calendar.parse import split_canceled, without_icon
from office_mcp.shared.changes import Settling
from office_mcp.shared.local_store import LocalStore

OCCURRENCE_DAY = slice(32, 40)
NO_DAY = "0" * 8
SECONDS_PER_MINUTE = 60
KEPT_BEFORE = timedelta(days=90)
KEPT_AFTER = timedelta(days=350)
ONLY_FIRST_PEOPLE = (
    f"only the first {LISTED_AT_MOST} people are listed here; pass full=true to open the event in "
    "Teams and see everyone with their answers"
)


@dataclass(frozen=True)
class Known:
    event: CalendarEvent
    stored: StoredEvent


class LocalCalendar:
    def __init__(
        self,
        store: LocalStore,
        tables: EventTables,
        notes: Notes,
        settling: Settling,
        today: Callable[[], date],
        zone: tzinfo,
    ) -> None:
        self._today = today
        self._store = store
        self._tables = tables
        self._notes = notes
        self._settling = settling
        self._zone = zone
        self._series: tuple[int, dict[str, list[StoredEvent]]] | None = None
        self._opened: tuple[int, tuple[Known, ...]] | None = None

    def changed(self) -> None:
        self._settling.stamp.mark()

    def listing(self, query: EventQuery) -> EventListing | None:
        def work(revision: int) -> tuple[CalendarEvent, ...] | None:
            events = {known.event.id: known.event for known in self._events(revision)}
            if not events or not kept_here(query, self._today()):
                return None
            return tuple(sorted(filter(query.covers, events.values()), key=sort_key))

        answer = self._store.answer(work, self._settling)
        return None if answer is None else EventListing(query, *answer)

    def event(self, event: str) -> EventDetails | None:
        event_id = require_event_id(event)

        def work(revision: int) -> EventDetails | None:
            found = [known for known in self._events(revision) if known.event.id == event_id]
            return self._details(found[0]) if len(found) == 1 else None

        answer = self._store.answer(work, self._settling)
        if answer is None:
            return None
        details, warnings = answer
        return replace(details, warnings=(*details.warnings, *warnings))

    def invitation(self, invite: str, received: datetime | None) -> str:
        wanted = series_uid(invite)
        if not wanted:
            return ""
        chosen = chosen_occurrence(self._occurrences().get(wanted, []), invite, received)
        return self._when(chosen) if chosen is not None else ""

    def _occurrences(self) -> dict[str, list[StoredEvent]]:
        revision = self._store.revision
        if self._series is None or self._series[0] != revision:
            series: dict[str, list[StoredEvent]] = defaultdict(list)
            for event in self._own_events():
                if event.is_shown:
                    series[series_uid(event.uid)].append(event)
            self._series = (revision, dict(series))
        return self._series[1]

    def _when(self, stored: StoredEvent) -> str:
        event = calendar_event(stored, self._zone)
        if event is None:
            return ""
        place = f" at {event.location}" if event.location else ""
        if event.all_day:
            return f"{event.start:%a %d/%m/%Y}, all day{place}"
        minutes = round((event.end - event.start).total_seconds() / SECONDS_PER_MINUTE)
        return f"{event.start:%a %d/%m/%Y, %H:%M} ({minutes} minutes){place}"

    def _events(self, revision: int) -> tuple[Known, ...]:
        if self._opened is None or self._opened[0] != revision:
            self._opened = (revision, tuple(self._read_events()))
        return self._opened[1]

    def _own_events(self) -> list[StoredEvent]:
        own = [key for key, calendar in self._tables.calendars.items() if calendar.is_own]
        if len(own) != 1:
            return []
        return [event for event in self._tables.events.records() if event.calendar == own[0]]

    def _read_events(self) -> Iterable[Known]:
        for stored in self._own_events():
            event = calendar_event(stored, self._zone)
            if event is not None:
                yield Known(event, stored)

    def _details(self, known: Known) -> EventDetails | None:
        event, stored = known.event, known.stored
        join_url = self._tables.details.get(stored.detail)
        if stored.invitees is None or join_url is None:
            return None
        attendees = attendee_list(stored.invitees)
        peek = Peek(
            subject=event.subject,
            time_text="",
            recurrence=None,
            location=event.location,
            organizer=event.organizer,
            invited_text="",
            my_response=stored.my_response,
            responses=attendees.responses,
            notes="",
            has_join_button=bool(join_url),
        )
        page = EventPage(
            subject=event.subject,
            location=event.location,
            organizer=event.organizer,
            my_response=stored.my_response,
            online_meeting=stored.online or bool(join_url),
            notes=self._notes(stored.detail),
            attendees=attendees,
            join_url=join_url,
        )
        warnings = (ONLY_FIRST_PEOPLE,) if attendees.partial else ()
        owned = stored.my_response is MyResponse.ORGANIZER
        return EventDetails(event, peek, page, owned, warnings)


def kept_here(query: EventQuery, today: date) -> bool:
    return today - KEPT_BEFORE <= query.first and query.last <= today + KEPT_AFTER


def calendar_event(stored: StoredEvent, zone: tzinfo) -> CalendarEvent | None:
    if not stored.is_shown or stored.start is None or stored.end is None:
        return None
    subject, canceled = split_canceled(without_icon(stored.subject))
    start = local_moment(stored.start, stored.all_day, zone)
    end = local_moment(stored.end, stored.all_day, zone)
    reference = EventReference(
        subject=subject,
        start=start.date().isoformat() if stored.all_day else start.isoformat(),
        end=end.date().isoformat() if stored.all_day else end.isoformat(),
        organizer=stored.organizer,
        canceled=canceled,
    )
    return CalendarEvent(
        id=reference.id,
        subject=subject,
        start=start,
        end=end,
        all_day=stored.all_day,
        location=stored.location,
        organizer=stored.organizer,
        show_as=stored.show_as,
        recurring=stored.recurring,
        canceled=canceled,
    )


def local_moment(moment: datetime, all_day: bool, zone: tzinfo) -> datetime:
    if all_day:
        return midnight(moment.astimezone(UTC).date(), zone)
    return moment.astimezone(zone)


def midnight(day: date, zone: tzinfo) -> datetime:
    return datetime.combine(day, time(), zone)


def attendee_list(invitees: tuple[Invitee, ...]) -> AttendeeList:
    people = tuple(
        Attendee(person.name or person.address, person.response, not person.optional)
        for person in invitees
    )
    if len(people) >= LISTED_AT_MOST:
        return AttendeeList(people, partial=True)
    counted = Counter(person.response for person in people)
    return AttendeeList(
        people,
        Responses(
            accepted=counted[MyResponse.ACCEPTED],
            tentative=counted[MyResponse.TENTATIVE],
            declined=counted[MyResponse.DECLINED],
            not_responded=counted[MyResponse.NOT_RESPONDED],
            invited=len(people),
        ),
    )


def series_uid(uid: str) -> str:
    folded = uid.strip().upper()
    if len(folded) < OCCURRENCE_DAY.stop:
        return ""
    return folded[: OCCURRENCE_DAY.start] + NO_DAY + folded[OCCURRENCE_DAY.stop :]


def chosen_occurrence(
    events: list[StoredEvent], invite: str, received: datetime | None
) -> StoredEvent | None:
    exact = [event for event in events if event.uid.upper() == invite.strip().upper()]
    if exact:
        return exact[0]
    dated = sorted(
        ((event.start, event) for event in events if event.start is not None),
        key=lambda pair: pair[0],
    )
    later = [event for start, event in dated if received is None or start >= received]
    if later:
        return later[0]
    return dated[-1][1] if dated else None
