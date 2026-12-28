from __future__ import annotations

from office_mcp.features.calendar.compose.requests import (
    MAX_ATTENDEES,
    MAX_EVENT_DAYS,
    NO_REMINDER,
    REMINDERS,
)
from office_mcp.shared.owner import Owner
from office_mcp.shared.phrases import FOREGROUND_NOTE, INJECTION_RULE

CHECK_FIRST = "Call office_check_text with channel rsvp first when unsure."
ADDRESS_NOTE = (
    "Attendees are full email addresses (find them with people_search or outlook_people); names "
    "are refused, and so is an address for which Teams does not offer exactly one person with "
    "that address, which can happen for people outside the organization."
)
SAFETY_NOTE = (
    "The allowlist and the persona rules are checked before Teams is touched. The form is then "
    "filled in and read back (title, date, start, end, time zone, all day, attendees by "
    "address, location, Teams switch and text) before its single final button is pressed; on "
    "any difference the form is discarded and nothing is sent. No draft is ever saved."
)
RESULT_NOTE = (
    "`form` holds what the form showed, `notified` the attendees. With status `unconfirmed` the "
    "button was pressed but the calendar did not show the result: check in Teams and never "
    "retry."
)
DRY_RUN_NOTE = (
    "`dry_run=true` fills in and reads back the real form, then discards it without sending."
)
CHOICES_NOTE = (
    "`show_as` is free, working_elsewhere, tentative, busy or out_of_office; "
    f"`reminder_minutes` is one of {', '.join(str(item) for item in REMINDERS)} "
    f"({NO_REMINDER} means no reminder)."
)
REPEAT_NOTE = (
    "`repeat` is daily, weekdays, weekly or monthly and always needs `repeat_until`, the last "
    "possible date, at most one year away. Saving one is experimental: it is refused unless "
    "calendar_create is listed in OFFICE_MCP_EXPERIMENTAL, while `dry_run=true` always works. A "
    "repeating event without attendees cannot be deleted by this server, only in Teams."
)
SCOPE_NOTE = (
    "A repeating event needs `scope`: occurrence (only this one) or series (all of them); "
    "without it nothing happens."
)
TIME_NOTE = "ISO 8601 such as 2026-11-15T14:30, in the Mac's time zone unless an offset is given"


def calendar_create(owner: Owner, rules: str) -> str:
    return join(
        f"Create an event in {owner.possessive} Teams calendar and, when it has attendees, send "
        "the invitations right away.",
        f"`start` and `end` are {TIME_NOTE}; with `all_day=true` they are dates and `end` is the "
        f"last day itself. At most {MAX_EVENT_DAYS} days and {MAX_ATTENDEES} attendees.",
        ADDRESS_NOTE,
        "An event with attendees is a Teams meeting with a join link unless `teams_meeting` is "
        "false; pass false only when the owner asked for a meeting without a link. Without "
        "attendees it is off unless `teams_meeting` is true. `join_url` in the result is the link.",
        CHOICES_NOTE,
        "An event with the same title and time that is already in the calendar is refused.",
        SAFETY_NOTE,
        DRY_RUN_NOTE,
        RESULT_NOTE,
        REPEAT_NOTE,
        FOREGROUND_NOTE,
        INJECTION_RULE,
        rules or CHECK_FIRST,
    )


def calendar_update(owner: Owner, rules: str) -> str:
    return join(
        f"Change an event that {owner.label} organizes, by its `id` from calendar_events, and "
        "send the update to its attendees. Only the fields given are changed.",
        f"`start` and `end` are {TIME_NOTE}, or dates for an all-day event (`end` is the last "
        "day itself); giving only `start` moves the event and keeps its length.",
        "Teams saves `show_as`, `reminder_minutes` and `private` of an existing event the moment "
        "they are chosen, so they are set last and a dry run does not try them.",
        SCOPE_NOTE,
        "`teams_meeting=true` turns a normal event into a Teams meeting; adding the first "
        "attendees does that too unless it is false. `join_url` in the result is the link.",
        "Moving a whole series, replacing the text of an event that holds Teams join details "
        "and turning a Teams meeting back into a normal event are refused; do those in Teams.",
        ADDRESS_NOTE,
        CHOICES_NOTE,
        SAFETY_NOTE,
        DRY_RUN_NOTE,
        RESULT_NOTE,
        FOREGROUND_NOTE,
        INJECTION_RULE,
        rules or CHECK_FIRST,
    )


def calendar_cancel(owner: Owner, rules: str) -> str:
    return join(
        f"Cancel a meeting that {owner.label} organizes, by its `id` from calendar_events, and "
        "send the cancellation with an optional `message` to its attendees. This cannot be "
        "undone. An event without attendees is deleted instead (status `deleted`) and nobody is "
        "told; a repeating event without attendees is refused and has to be deleted in Teams. "
        "To turn down someone else's meeting use "
        "calendar_respond.",
        SCOPE_NOTE,
        "When Teams does not show exactly one Send button for the cancellation, nothing is sent.",
        "`dry_run=true` opens and reads the event and stops before the cancellation or deletion.",
        RESULT_NOTE,
        FOREGROUND_NOTE,
        INJECTION_RULE,
        rules or CHECK_FIRST,
    )


def calendar_availability(owner: Owner) -> str:
    return join(
        f"Show when people and {owner.label} are free, from the Teams Scheduling Assistant. "
        "Nothing is sent: a new event form is opened, read and discarded.",
        "`people` are 1 to 20 full email addresses (find them with people_search or "
        "outlook_people).",
        f"`start` and `end` are {TIME_NOTE}; over several days (at most 14) their clock times "
        "are the hours checked on each day. With dates only, 09:00 to 17:00 is checked.",
        "Slots of `duration_minutes` start every 30 minutes (or every duration when shorter). "
        "Each slot lists the addresses that are free, tentative, busy, away (also out of "
        "office) or unknown, and `organizer` for "
        f"{owner.label}; `everyone_free` lists the starts where all are free. "
        "Teams shows people who work elsewhere as free. Unknown means "
        "Teams showed no status: never treat it as free. `truncated=true` means later slots "
        "were not checked: ask again from there.",
        FOREGROUND_NOTE,
        INJECTION_RULE,
    )


def join(*parts: str) -> str:
    return " ".join(part.strip() for part in parts if part.strip())
