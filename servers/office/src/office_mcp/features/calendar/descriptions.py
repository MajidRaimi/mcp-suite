from __future__ import annotations

from office_mcp.shared.owner import Owner
from office_mcp.shared.phrases import FOREGROUND_NOTE, INJECTION_RULE

SCREEN_NOTE = (
    "Teams switches to its Calendar for a moment (Week view) and then goes back to the app, "
    "view, week and chat it showed before."
)


def calendar_events(owner: Owner) -> str:
    return (
        f"List events from {owner.possessive} Teams calendar for `days` days (1 to 31) from "
        "`start` (ISO date, default today), any date in the past or future. Returns `events` "
        "sorted by time with `total`, `truncated`, `next_offset` and `warnings`. Each event has "
        "an `id` for calendar_event and calendar_respond, subject, ISO start and end with the "
        "Mac's zone offset (dates only for all-day events, and their end date is the day after "
        "the last day), location, whether it is an online meeting, organizer (empty for own "
        "appointments), show-as (free, tentative, busy, out_of_office, working_elsewhere), "
        "recurring and canceled. An event over several days is listed when any of its days is "
        "inside the range. Canceled events are left out unless include_canceled is true. At "
        "most `limit` events come back at once: when truncated is true, call again with "
        "`offset` set to next_offset. A warning says when Teams shows fewer events than it "
        "counts. A week read less than a minute ago is answered from memory without touching "
        "Teams (`age_seconds` above 0); pass refresh=true to read it again. `source` "
        "outlook_store means that Outlook's own local store answered at once and nothing moved on "
        "screen, teams_window that Teams was read. An "
        "id holds the day, subject, times, organizer and canceled state, so it stays "
        f"valid until one of them changes. {SCREEN_NOTE} {INJECTION_RULE}"
    )


def calendar_event(owner: Owner) -> str:
    return (
        f"Show one event from {owner.possessive} Teams calendar by the `id` from "
        "calendar_events: time, recurrence pattern, location, organizer, whether "
        f"{owner.label} is the organizer, {owner.possessive} response (accepted, tentative, "
        "declined, not_responded, organizer or unknown), response counts, attendees with their "
        "responses, notes (at most 20,000 characters at once: when notes_truncated is true, call "
        "again with `notes_offset` set to notes_next_offset; attendees over 150 page the same "
        "way with `attendees_offset`), join_url when the "
        "page shows one and `reference` (subject, start, end, organizer). attendees_complete is "
        "false when not everyone is listed. `source` outlook_store means that Outlook's own local "
        "store answered at once: it keeps only the first 8 people, so pass full=true when the "
        "whole list, everyone's answer or the recurrence pattern matters. Otherwise opens the "
        "event card and its full page in Teams "
        "and closes them again; never answers, joins the meeting or opens its chat. Two events "
        "with the same reference are reported as ambiguous. When an unsaved event form or a "
        "typed reply is open in the calendar it is left untouched and reported. "
        f"{SCREEN_NOTE} {INJECTION_RULE}"
    )


CHECK_RSVP = "Call office_check_text with channel rsvp first when unsure."


def calendar_respond(owner: Owner, rules: str = "") -> str:
    return (
        f"Accept, tentatively accept or decline an invitation in {owner.possessive} Teams "
        "calendar by the `id` from calendar_events. With notify=true the organizer is emailed, "
        "with the optional `comment` (checked against the persona as channel rsvp, at most "
        "2000 characters); notify=false answers without emailing and takes no comment. "
        "For a repeating event `scope` is occurrence (only this one, the default) or series (all "
        "of them). Giving the response the event already has changes nothing; an event that was "
        f"already answered differently has to be changed in Teams, and {owner.possessive} own "
        "events are refused. When "
        "OFFICE_MCP_SEND_ONLY_TO is set only notify=false is allowed. dry_run=true opens the "
        "event card, checks that it is the right event and offers this answer, and closes it "
        "without changing or sending anything. A result with verified=false may still have been "
        "sent: check with calendar_event before retrying. Use channel rsvp with office_check_text. "
        f"{FOREGROUND_NOTE} {SCREEN_NOTE} {INJECTION_RULE} {rules or CHECK_RSVP}"
    )
