from __future__ import annotations

from office_mcp.shared.owner import Owner
from office_mcp.shared.phrases import FOREGROUND_NOTE, KEYS_ONLY_NOTE, OUTLOOK_UNAVAILABLE

VIEW_RESTORED = (
    " Outlook's folder, tab, selection and module are put back afterwards. Search results that "
    "were left open are closed and not run again, unless the owner is typing in the search field."
)
UNREAD_RESTORE = (
    " When the conversation was unread it is marked unread again unless keep_unread is "
    "false; that step needs Outlook in front. " + FOREGROUND_NOTE
)

ENVELOPE = (
    " Returns `{count, offset, truncated, next_offset, warnings, results}`. `warnings` must be "
    "told to the owner, for example when Outlook asks to sign in again."
)
PAGING = (
    ENVELOPE + " Long results are cut: when `truncated` is true, call again with `offset` set to "
    "`next_offset`."
)

FROM_THE_STORE = (
    " `source` says where the answer comes from: outlook_store is Outlook's own local store, which "
    "answers at once and changes nothing on screen, outlook_window is the app itself."
)

OUTLOOK_FOLDERS = (
    "List Outlook mail folders with `name`, `path` (parents joined by /), `level`, `unread`, "
    "`total` and `unseen` counts where Outlook shows them. Favorites shortcuts are left out. "
    "Reads the folder pane only and changes nothing on screen." + PAGING
) + OUTLOOK_UNAVAILABLE

OUTLOOK_CONVERSATIONS = (
    "List conversations in a folder, newest first, as Outlook's message list shows them. Each "
    "item has a `key` to pass to outlook_read and the organize and reply tools (valid for the "
    "same day), flags, unread and message counts, `title` (participants then subject), the "
    "time label, a best-effort ISO `date`, meeting details, a preview, `folder`, `view` "
    "(focused or other) and the booleans `flagged`, `replied`, `forwarded`, "
    "`has_attachments` and `pinned`. `view` picks the Focused or Other tab, `both` reads both "
    "and merges them by date, `current` keeps the tab on screen. `days` keeps the last N days "
    "and loads older pages until they are covered; `load_more` loads that many extra pages. "
    "`limit` 0 means all that is loaded. `filter` keeps flagged, completed, has_files, pinned or "
    "meeting mail, read from the list itself; to_me, mentions_me and `category` (an exact Outlook "
    "category name) turn on Outlook's own list filter for a moment and remove it again, on one "
    "tab at a time. A filter that the owner set himself is never removed; `warnings` then says "
    "that the list may be incomplete. `refresh` asks Outlook to sync first, waits up to 15 "
    "seconds, and is refused while an Outbox is listed or the account's folders are not on screen."
    + FROM_THE_STORE
    + PAGING
    + VIEW_RESTORED
) + OUTLOOK_UNAVAILABLE

OUTLOOK_READ = (
    "Open one conversation and return its latest email in full. `ref` is a `key` from "
    "outlook_conversations or outlook_search (best), a row index, or words from the subject. "
    "Returns subject, tags, sender, recipients by field with emails, how many recipients "
    "Outlook collapsed, the sent time, notes, the body with quoted history, `messages` (the "
    "thread split into separate emails, newest first, at most `max_messages`) and "
    "`attachments` (name and size). The open conversation is checked against the one asked for "
    "before anything is returned. Long mail is cut: `truncated` with `next_body_offset` says to "
    "call again with `body_offset`, and `more_messages` or a message with `truncated` says to "
    "call again with `message` (its `number`, 1 is the newest) to get that one email in full. "
    "Always added: `notices` (Outlook's bars above the mail, such as the sensitivity label or "
    "blocked images), `external_sender` and `reactions`. `details` true also reads `categories`, "
    "`archive_policy`, `retention_label`, `pinned` and `can_react`; it needs Outlook in front, "
    "and a detail that Outlook does not show is null and named in `notes`. A key from Sent reads "
    "the message that the list shows; `notes` then says how many newer messages the conversation "
    "has. A mail in Drafts comes back with `draft` true, its recipients, text, attachments and "
    "`scheduled_for`. "
    "From outlook_store `not_checked` names what was not looked at (details=true reads it in "
    "Outlook) and `other_mails` lists the other mails of the conversation, each with a `key` that "
    "only outlook_read takes; `newer` marks those that arrived later. "
    "`warnings` must be told to the owner. Selecting the conversation marks it read in Outlook."
    + FROM_THE_STORE
    + UNREAD_RESTORE
    + VIEW_RESTORED
) + OUTLOOK_UNAVAILABLE

OUTLOOK_SEARCH = (
    "Search mail by words in `query`, by filters, or both; `query` may be empty when a filter is "
    "given. The mail that Outlook keeps on this Mac is searched first, and Outlook's own search "
    "runs when that finds nothing; `searched` says which one answered and where it looked. Pass "
    "full=true for Outlook's own search at once, which also looks inside attached files. "
    "`sender` and `recipient` take a name or an email address, `subject` words from the subject, "
    "`since` and `until` dates as YYYY-MM-DD (both included), and `has_attachments`, `unread` and "
    "`flagged` true or false. Outlook applies the filters and "
    "dates, attachments, unread and flags are checked again on every result; results that do not "
    "fit are left out and counted in `warnings`. `applied` says how each filter was applied. "
    "These are properties of a conversation, so a filter can match an older mail in it. "
    "`scope` is folder, subfolders (both use `folder`, or the folder on screen), mailbox or "
    "all. The result also has `query` and `scope`; each entry of `results` is a conversation like "
    "outlook_conversations returns, with the `folder` it lives in and the result `group` "
    "(Top Results or All Results). No match gives count 0. A `thread` line in a result names the "
    "older mail that matched, with a key for outlook_read. Outlook's own search adds the query to "
    "its history; it is closed and the previous scope put back afterwards."
    + FROM_THE_STORE
    + PAGING
    + VIEW_RESTORED
) + OUTLOOK_UNAVAILABLE

OUTLOOK_PEOPLE = (
    "Look up people by name to find their email address before writing to them. Types the "
    "name into Outlook's search box without searching, reads the people suggestions, then "
    "clears the box. Also returns matching people seen in emails read in this session. "
    "With `source` contacts it looks in the owner's saved contacts instead: that opens People in "
    "Outlook for a moment and adds `phone`, `company` and `details` with every phone number, "
    "address and the notes. For colleagues use people_search. "
    "Each result is `{name, email, source}`; when more than one person fits, ask which one is "
    "meant instead of guessing." + ENVELOPE
) + OUTLOOK_UNAVAILABLE

OUTLOOK_FOLLOW_UPS = (
    "Sent emails from the last `max_days` days that are at least `min_days` old and got no "
    "answer: no conversation with the same subject arrived in the Inbox (both tabs) after "
    "them. Matching is by subject only, so a reply under a new subject is missed. Each result "
    "is `{key, subject, sent_date, to_preview, days_waiting}`, longest waiting first."
    + PAGING
    + VIEW_RESTORED
) + OUTLOOK_UNAVAILABLE

OUTLOOK_SAVE_ATTACHMENT = (
    "Save files of a mail into the configured download folder. With `name`, the exact attachment "
    "name from outlook_read, it saves that one and returns `{path, name, size_bytes, notes}`. "
    "Without `name` it saves every attachment and returns `files` and `not_saved`. With `message` "
    "eml or pdf it saves the whole mail instead; eml also returns `headers` (from, reply_to, "
    "return_path, message_id, authentication_results, list_unsubscribe), which help to judge who "
    "really sent it. Nothing is printed. Files are saved into Downloads through "
    "Outlook's Save window and moves the file into the download folder under a safe, unique "
    "name. Existing files are never replaced. " + KEYS_ONLY_NOTE + UNREAD_RESTORE + VIEW_RESTORED
) + OUTLOOK_UNAVAILABLE


def outlook_needs_reply(owner: Owner) -> str:
    return (
        f"Mail conversations from the last N days that may be waiting on {owner.label}: not "
        "replied or forwarded, not meeting messages, not drafts and not from automated senders "
        "such as no-reply or notifications. With `view` both, Other tab mail is included only "
        "while unread. Unread ones come first, then newest. Each item is a conversation like "
        "outlook_conversations returns plus `reason`. Uses the message list only, so nothing "
        "gets marked read." + PAGING + VIEW_RESTORED
    ) + OUTLOOK_UNAVAILABLE
