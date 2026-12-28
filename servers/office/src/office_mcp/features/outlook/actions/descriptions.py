from __future__ import annotations

from office_mcp.shared.owner import Owner
from office_mcp.shared.phrases import (
    FOREGROUND_NOTE,
    INJECTION_RULE,
    KEYS_ONLY_NOTE,
    OUTLOOK_UNAVAILABLE,
)

BATCH_NOTE = (
    "Takes up to 25 keys; each one is looked up again right before acting, and the result "
    "lists every key with ok, verified and a detail, plus keys `skipped` when the time ran out. "
    "For archive, move and delete `verified` means the conversation left the list it was in; the "
    "destination folder is not opened. Look there before repeating an action that was not verified."
)
FOLDER_NOTE = (
    "`folder` is where to look for the keys first, for example when a mail to yourself is in both "
    "Inbox and Sent; leave it empty to look where each key was listed."
)
NEIGHBOR_NOTE = "Neighbors that Outlook marks read on its own are marked unread again."
UNREAD_NOTE = f"Unread conversations are kept unread, or the detail says so. {NEIGHBOR_NOTE}"
DELETED_READ_NOTE = f"Outlook shows deleted conversations as read. {NEIGHBOR_NOTE}"
REFS_HELP = "Keys from outlook_conversations or outlook_search (12 hex characters), 1 to 25."
FOLDER_HELP = "Folder to look for the keys in first; usually leave empty."
DESTINATION_HELP = "Folder name or path from outlook_folders, or focused, or other."
READ_HELP = "True marks read, false marks unread; leave empty to keep it as it is."
PIN_HELP = "True pins, false unpins; leave empty to keep it as it is."
CATEGORIES_HELP = "Exact names of categories that already exist in Outlook."
COPY_HELP = "True puts a copy into the destination and leaves the mail where it is."
SNOOZE_HELP = "When the mail comes back, or clear to bring it back now."
STATE_HELP = "Flag due bucket, or clear to remove the flag."


def common(owner: Owner) -> str:
    return " ".join(
        (BATCH_NOTE, KEYS_ONLY_NOTE, FOLDER_NOTE, FOREGROUND_NOTE, act_on_request(owner))
    )


def act_on_request(owner: Owner) -> str:
    return f"{INJECTION_RULE} Use only when {owner.label} asked for it."


def outlook_archive(owner: Owner) -> str:
    return (
        f"Move conversations from {owner.possessive} mailbox to Archive. Uses the row's own "
        "Archive action, which does not open the conversation or change its unread state; "
        f"falls back to Message > Archive. {UNREAD_NOTE} {common(owner)}{OUTLOOK_UNAVAILABLE}"
    )


def outlook_delete(owner: Owner) -> str:
    return (
        f"Move conversations from {owner.possessive} mailbox to Deleted Items. Never deletes "
        "permanently: keys in Deleted Items or Recoverable Items are refused, and any alert "
        "that mentions permanent deletion is cancelled and stops the call. The detail says how "
        f"many messages the conversation held. {DELETED_READ_NOTE} {common(owner)}"
        f"{OUTLOOK_UNAVAILABLE}"
    )


def outlook_move(owner: Owner) -> str:
    return (
        f"Move conversations in {owner.possessive} mailbox to another folder, or between the "
        "Focused and Other tabs with `destination` focused or other (never the Always variants). "
        "The folder must match one folder from outlook_folders exactly by name or path; folders "
        "that share a name are refused. Uses a recent folder in the Move menu when Outlook lists "
        "one, else the Move sheet with one exact match, and never moves again after a failed "
        "check. With `copy` true the mail stays and a copy goes to the folder (not to Focused, "
        "Other or Deleted Items); `verified` then means that the copy was seen there, and "
        f"`copy_ref` with `folder` acts on it. {UNREAD_NOTE} {common(owner)}{OUTLOOK_UNAVAILABLE}"
    )


def outlook_mark(owner: Owner) -> str:
    return (
        f"Mark conversations in {owner.possessive} mailbox read or unread, pin or unpin them, and "
        "add or remove Outlook categories, then check the result. Pass at least one change. "
        "Already matching ones are left alone. Categories must exist; an unknown name is refused "
        "with the list of names. Outlook offers no pin for a conversation with several messages. "
        "For pin and categories each result also has `pinned` and `categories` from before and "
        f"after, so the opposite call undoes it. {common(owner)}"
        f"{OUTLOOK_UNAVAILABLE}"
    )


def outlook_flag(owner: Owner) -> str:
    return (
        f"Flag conversations in {owner.possessive} mailbox for follow up with a due bucket "
        "(today, tomorrow, this_week, next_week, no_date) or clear the flag, through the row's "
        "context menu, and check the flag afterwards. Unread conversations are marked unread "
        f"again. {common(owner)}{OUTLOOK_UNAVAILABLE}"
    )


def outlook_snooze(owner: Owner) -> str:
    return (
        f"Snooze conversations in {owner.possessive} mailbox: they leave the list and come back "
        "at the time that Outlook offers for later_today, this_evening, tomorrow, this_weekend or "
        "next_week. Each result has `returns_at` and `snoozed_ref`, the key in the Snoozed folder. "
        "Late in the day some choices are missing, and the result then names the ones that exist. "
        "`until` clear works on keys from the Snoozed folder and moves the mail back to the Inbox "
        "now; Outlook may keep showing the snooze day on it. Mail in Drafts, Sent and Deleted "
        f"Items is refused. {UNREAD_NOTE} {common(owner)}{OUTLOOK_UNAVAILABLE}"
    )
