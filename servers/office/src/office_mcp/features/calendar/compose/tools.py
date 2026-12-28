from __future__ import annotations

from collections.abc import Callable
from typing import Annotated, Any, Literal

from pydantic import Field

from office_mcp.features.calendar.compose import descriptions as text
from office_mcp.features.calendar.compose.availability import MAX_PEOPLE, availability_query
from office_mcp.features.calendar.compose.factory import CalendarCompose
from office_mcp.features.calendar.compose.models import WriteResult
from office_mcp.features.calendar.compose.requests import (
    MAX_ATTENDEES,
    MAX_BODY,
    MAX_LOCATION,
    MAX_MESSAGE,
    MAX_SUBJECT,
    cancellation,
    event_changes,
    event_plan,
)
from office_mcp.shared.drafts import Channel
from office_mcp.shared.errors import ToolDisabledError
from office_mcp.shared.owner import Owner
from office_mcp.shared.registry import (
    Effect,
    Stability,
    ToolGroup,
    ToolSpec,
)
from office_mcp.shared.runner import SEND_BUDGET, Deadline, Lazy, Runner

Record = dict[str, Any]
Subject = Annotated[str, Field(min_length=1, max_length=MAX_SUBJECT)]
NewSubject = Annotated[str | None, Field(min_length=1, max_length=MAX_SUBJECT)]
Addresses = Annotated[list[str] | None, Field(max_length=MAX_ATTENDEES)]
People = Annotated[list[str], Field(min_length=1, max_length=MAX_PEOPLE)]
Location = Annotated[str, Field(max_length=MAX_LOCATION)]
NewLocation = Annotated[str | None, Field(max_length=MAX_LOCATION)]
Body = Annotated[str, Field(max_length=MAX_BODY)]
NewBody = Annotated[str | None, Field(max_length=MAX_BODY)]
Message = Annotated[str, Field(max_length=MAX_MESSAGE)]
ShowAsName = Literal["free", "working_elsewhere", "tentative", "busy", "out_of_office"]
RepeatName = Literal["daily", "weekdays", "weekly", "monthly"]
ScopeName = Literal["occurrence", "series"]
Work = Callable[[CalendarCompose, Deadline], WriteResult]
REPEAT_OFF = (
    "saving a repeating event is experimental and turned off here, so nothing was sent. Use "
    "dry_run=true to check it, or list calendar_create in OFFICE_MCP_EXPERIMENTAL to allow it"
)


class CalendarComposeTools:
    def __init__(
        self,
        runner: Runner,
        compose: Lazy[CalendarCompose],
        owner: Owner,
        rules_text: Callable[[Channel], str] | None = None,
        saves_repeats: bool = False,
        on_change: Callable[[], None] = lambda: None,
    ) -> None:
        self._runner = runner
        self._compose = compose
        self._owner = owner
        self._rules_text = rules_text
        self._saves_repeats = saves_repeats
        self._on_change = on_change

    def specs(self) -> list[ToolSpec]:
        owner = self._owner
        rules = "" if self._rules_text is None else self._rules_text(Channel.RSVP)
        return [
            ToolSpec(
                name="calendar_availability",
                function=self.calendar_availability,
                description=text.calendar_availability(owner),
                group=ToolGroup.READ,
                effect=Effect.READS,
            ),
            write_spec(self.calendar_create, text.calendar_create(owner, rules)),
            write_spec(self.calendar_update, text.calendar_update(owner, rules)),
            write_spec(self.calendar_cancel, text.calendar_cancel(owner, rules), Effect.CANCELS),
        ]

    def calendar_availability(
        self, people: People, start: str, end: str, duration_minutes: int = 30
    ) -> Record:
        def work(deadline: Deadline) -> Record:
            compose = self._compose.get()
            query = availability_query(compose.zone, people, start, end, duration_minutes)
            return compose.availability.find(query, deadline).to_record()

        return self._runner.read(work)

    def calendar_create(
        self,
        subject: Subject,
        start: str,
        end: str,
        attendees: Addresses = None,
        optional_attendees: Addresses = None,
        location: Location = "",
        teams_meeting: bool | None = None,
        body: Body = "",
        all_day: bool = False,
        show_as: ShowAsName | None = None,
        reminder_minutes: int | None = None,
        private: bool = False,
        repeat: RepeatName | None = None,
        repeat_until: str | None = None,
        dry_run: bool = False,
    ) -> Record:
        if repeat is not None and not dry_run and not self._saves_repeats:
            raise ToolDisabledError(REPEAT_OFF)

        def work(compose: CalendarCompose, deadline: Deadline) -> WriteResult:
            plan = event_plan(
                compose.zone,
                subject,
                start,
                end,
                attendees=attendees,
                optional_attendees=optional_attendees,
                location=location,
                teams_meeting=teams_meeting,
                body=body,
                all_day=all_day,
                show_as=show_as,
                reminder_minutes=reminder_minutes,
                private=private,
                repeat=repeat,
                repeat_until=repeat_until,
                dry_run=dry_run,
            )
            return compose.writer.create(plan, deadline)

        return self._write(work)

    def calendar_update(
        self,
        event: str,
        scope: ScopeName | None = None,
        subject: NewSubject = None,
        start: str | None = None,
        end: str | None = None,
        location: NewLocation = None,
        body: NewBody = None,
        teams_meeting: bool | None = None,
        add_attendees: Addresses = None,
        add_optional_attendees: Addresses = None,
        remove_attendees: Addresses = None,
        show_as: ShowAsName | None = None,
        reminder_minutes: int | None = None,
        private: bool | None = None,
        dry_run: bool = False,
    ) -> Record:
        def work(compose: CalendarCompose, deadline: Deadline) -> WriteResult:
            changes = event_changes(
                event,
                scope=scope,
                subject=subject,
                start=start,
                end=end,
                location=location,
                body=body,
                teams_meeting=teams_meeting,
                add_attendees=add_attendees,
                add_optional_attendees=add_optional_attendees,
                remove_attendees=remove_attendees,
                show_as=show_as,
                reminder_minutes=reminder_minutes,
                private=private,
                dry_run=dry_run,
            )
            return compose.writer.update(changes, deadline)

        return self._write(work)

    def calendar_cancel(
        self,
        event: str,
        message: Message = "",
        scope: ScopeName | None = None,
        dry_run: bool = False,
    ) -> Record:
        request = (event, message, scope, dry_run)
        return self._write(
            lambda compose, deadline: compose.writer.cancel(cancellation(*request), deadline)
        )

    def _write(self, work: Work) -> Record:
        def run(deadline: Deadline) -> Record:
            try:
                return work(self._compose.get(), deadline).to_record()
            finally:
                self._on_change()

        return self._runner.write(run, SEND_BUDGET)


def write_spec(
    function: Callable[..., object], description: str, effect: Effect = Effect.SENDS
) -> ToolSpec:
    return ToolSpec(
        name=function.__name__,
        function=function,
        description=description,
        group=ToolGroup.SEND,
        effect=effect,
        stability=Stability.STABLE,
    )
