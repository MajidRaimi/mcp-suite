from __future__ import annotations

from office_mcp.shared.owner import Owner

RESTORE_NOTE = (
    "Teams goes back to the app and chat it showed before; when that fails the answer is still "
    "returned and `notes` says what was not put back."
)
SIZE_NOTE = (
    "Long answers are cut to a safe size: `truncated` is true when something was left out or a "
    "text was shortened."
)
OFFSET_NOTE = "pass `next_offset` as `offset` for the next part."

TEAMS_CHATS = (
    "List Teams chats from the chat list as `chats`, with unread and muted flags, presence, the "
    "last message preview, who sent it, and when (`time_label` as Teams shows it, `last_active` "
    "as a date). `order` section keeps the order of the list, section by section; recent puts "
    "the newest chats first across all sections. Teams shows a clock time only for today, so "
    "chats from the same earlier day keep their list order. Old chats can be missing: Teams "
    "hides them in collapsed sections (named in `collapsed_sections`) and behind See more at the "
    "end of the list (`more_available`). `expand` true opens those sections, presses See more "
    "until `limit` chats are found (up to 8 times, about 25 chats and 2 seconds each) and closes "
    "the sections again; pass it with a limit when older chats are wanted. "
    f"{SIZE_NOTE} In that case {OFFSET_NOTE} Nothing gets marked read. {RESTORE_NOTE}"
)

TEAMS_READ = (
    "Open a Teams chat by name (or part of it, or thread id) and return its latest messages. "
    "`older` scrolls up that many times first to load older messages. To page back, pass the "
    "`next_before` of the last answer as `before`: only messages older than that id are "
    "returned, and Teams is scrolled up a few times when they are not loaded yet. Each message "
    "has its author, time and text; a reply that quotes another message carries `quote` (author, "
    "sent, text) with the reply text kept apart, and `edited` tells whether it was edited. "
    f"{SIZE_NOTE} The newest messages are kept and a shortened text ends with [truncated: N more "
    "characters]. Opening the chat changes what Teams shows on screen, and Teams marks it read. "
    "With keep_unread true, a chat that was unread is marked unread again through the menu of "
    "its newest message from someone else; `restored_unread` says whether that worked and "
    f"`notes` say why not. {RESTORE_NOTE}"
)

TEAMS_ACTIVITY = (
    "List the Teams activity feed as `items`: mentions, replies, reactions, invitations, meeting "
    "updates and missed calls, newest first, with who, what, a preview, the time label and where "
    "it happened. `filter` unread or mentions switches the matching feed filter on for the read "
    "and back afterwards. Side effect: opening Activity makes Teams open the top item, which "
    "can mark it read, and that cannot be undone. `total` counts the items Teams had loaded (at "
    f"most 100). When more are left, {OFFSET_NOTE} {RESTORE_NOTE}"
)

TEAMS_SEARCH = (
    "Search Teams the way the search box suggests while typing: matching messages (sender, "
    "snippet, chat or other person, time), group chats, people, files and query suggestions, as "
    "`results`. Nothing is opened and nothing is marked read; the search box is cleared "
    "afterwards. `match` says how well an entry fits: all (every longer word of the search text "
    "is in it; of an email address the part before the @ counts), some, or none. Only people and "
    "group chats are returned with none, because Teams also finds them by address or by another "
    "spelling: check who it is before writing to them. `notes` says when nothing fits. "
    "This is the quick suggestion list, not the full results page, so `total` counts "
    f"the suggestions only. When more are left, {OFFSET_NOTE} {SIZE_NOTE} {RESTORE_NOTE}"
)

TEAMS_CHANNELS = (
    "List the teams and the channels Teams shows under them as `channels`, with unread and "
    "private flags and ids. Collapsed teams are not expanded: they come back once with an empty "
    f"channel and `channels_listed` false. When more are left, {OFFSET_NOTE} Side effect: opening "
    "the Teams app makes Teams open the last channel, which can mark it read. "
    f"{RESTORE_NOTE}"
)

TEAMS_CHANNEL_READ = (
    "Read the latest posts of one channel, given the team and channel names from "
    "teams_channels, with each post's author, time, subject, text, reply count and, when "
    "`replies` is true, the replies Teams shows. Only posts Teams has loaded are seen (`loaded` "
    "counts them); pass `next_before` as `before` for the loaded posts older than that one. "
    f"{SIZE_NOTE} The newest posts are kept, and a single post that is too long keeps its newest "
    "replies. Opening the channel marks it read, and opening the Teams app first makes Teams "
    f"open the last channel. {RESTORE_NOTE}"
)


def teams_needs_reply(owner: Owner) -> str:
    return (
        f"Teams chats from the last N days whose last message is not from {owner.label} and "
        "that are not muted, as `chats`. Unread ones come first. Uses the chat list only, so "
        "nothing gets marked read and chats the list hides are not seen. When more are left, "
        f"{OFFSET_NOTE} {RESTORE_NOTE}"
    )
