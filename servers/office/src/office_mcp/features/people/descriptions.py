from __future__ import annotations

from office_mcp.shared.owner import Owner
from office_mcp.shared.phrases import OUTLOOK_UNAVAILABLE

VISIBLE = (
    " Drives the visible Outlook window for a few seconds (Org Explorer and contact windows) and "
    "puts the previous view back. Read-only: nobody is contacted, called or changed."
)

PEOPLE_SEARCH = (
    "Find people in the company directory by name, part of a name or email address, through "
    "Outlook's own suggestions. Returns `people`, each with name, email, title and department "
    "(null when Outlook shows none), plus `count`, `may_have_more` and `notes`. Outlook suggests "
    "only its best few matches (about 3) and also matches similar names and job titles, so check "
    "the name before using an address and search a fuller name when someone is missing."
    + VISIBLE
    + OUTLOOK_UNAVAILABLE
)

PEOPLE_PROFILE = (
    "One person's contact card: name, email, phones (label and number), company, title, "
    "department, office, manager (their direct manager's name), presence (Available, Away, "
    "Offline...), availability (for example 'Free all day'), working_from ('In the office'), "
    "work_hours, local_time and time_zone. work_hours and time_zone are the text Outlook shows, "
    "relative to the Mac's own time zone. Takes an exact email address (safest) or a full name. "
    "A name that fits more than one person fails with the candidates. Fields Outlook does not "
    "show are null, never guessed." + VISIBLE + OUTLOOK_UNAVAILABLE
)


def people_org(owner: Owner) -> str:
    return (
        "The org chart around one person, read from Outlook's Org Explorer. Leave `person` out "
        f"for {owner.label}, or pass an exact email address (safest) or a full name; a name that "
        "fits more than one person fails with the candidates. Returns `person`, `managers` "
        "(ordered from the top of the company down to the direct manager, hidden levels "
        "included), `direct_reports`, `peers` (others with the same manager) and `works_with` "
        "(Outlook's own list of close collaborators). Each has name, title, department, reports "
        "(everyone below, as Outlook counts them), direct_reports, reports_to, presence and "
        "location, null when not shown. `shown` holds the raw card text when the title could not "
        "be told apart from the office or department. `truncated` names the lists that may be "
        "incomplete, `read_at` says when the chart was read and `cached` is true when it is a "
        "recent copy (up to 10 minutes old). Set peers or reports to false to skip them, which "
        "is faster." + VISIBLE + OUTLOOK_UNAVAILABLE
    )
