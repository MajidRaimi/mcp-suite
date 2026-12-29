# office-mcp

An MCP server that works with Microsoft Outlook mail and its people directory, the Teams calendar and Microsoft Teams chats through the desktop apps that are already signed in on a Mac. It uses the macOS Accessibility API, so it sees what the apps show and needs no Microsoft Graph app registration, API keys or tenant configuration.

By default every exposed tool only reads. Organizing mail (drafts, folders, contacts and Outlook settings included) and sending (email, Teams messages, reactions, invitation responses, calendar events) are opt-in tool groups with their own safety checks. All tools drive the visible UI: they switch folders, select conversations and open chats on screen, and tools that change something bring the app to the front for a moment. Read [Safety model](#safety-model) and [Security and limitations](#security-and-limitations) before you turn on a write group.

## Tools

Tools come in three groups. `read` is always on; `organize` and `send` are enabled with `OFFICE_MCP_TOOLS`. Tools marked experimental are registered only when listed in `OFFICE_MCP_EXPERIMENTAL` (or when it is `all`), and their descriptions start with "Experimental: ". `OFFICE_MCP_READ_ONLY=true` wins over everything and leaves only the stable `read` tools.

### read

| Tool | Parameters (defaults) | Returns | Side effects |
|---|---|---|---|
| `office_status` | none | What can be used right now, read from the screen. Outlook: `outlook_running`, `outlook_working`, `outlook_online`, `outlook_today`, `outlook_sign_in_needed`, `outlook_problems`, `outlook_account`, `outlook_mode`, `outlook_undo_delay_seconds` (null until `outlook_settings` read the section `composing`). People: `people_ready`, `people_problems`. Teams: `teams_running`, `teams_working`, `teams_presence`, `teams_problems`, `teams_enhanced_mode`. Calendar: `calendar_ready`, `calendar_problems`. Fast answers: `local_store`, `local_store_ready`, `local_store_problem`. Also `accessibility`, `frontmost_app`, `session`, and the configuration: `read_only`, `tool_groups`, `experimental`, `disabled_tools`, `persona`, `send_only_to`, `self_chat_thread`. Null means it could not be told | None; opens nothing |
| `office_persona` | none | The persona file state, version, prose and rules, plus the rules in words per channel | None |
| `office_check_text` | `text`, `channel` (`email`, `teams` or `rsvp`), `subject` (""), `context` (""), `account` ("") | The persona review: `ok`, `final_text`, `final_subject`, `violations`, `fixes`, `warnings`, `persona_version` | None |
| `outlook_folders` | `offset` (0) | Folders with `name`, `path`, `level`, `unread`, `total`, `unseen`, in the [list envelope](#paging-and-warnings); Favorites duplicates are skipped | None |
| `outlook_conversations` | `folder` ("Inbox"), `unread_only` (false), `days` (none), `limit` (50, 0 means all), `load_more` (0), `view` (`current`, `focused`, `other` or `both`), `offset` (0), `filter` (none; `flagged`, `completed`, `has_files`, `pinned`, `meeting`, `to_me` or `mentions_me`), `category` (none), `refresh` (false) | Conversations newest first in the list envelope, each with a `key`, flags, counts, title, time label, ISO date, preview, `folder`, `view`, `flagged`, `replied`, `forwarded`, `has_attachments`, `pinned` | Switches Outlook to `folder` and the tab; loads older pages for `days` and `load_more`; `to_me`, `mentions_me` and `category` turn on Outlook's own list filter for a moment; `refresh` syncs first; puts the view back |
| `outlook_read` | `ref`, `folder` (none), `keep_unread` (true), `max_body` (20000), `max_messages` (20), `message` (none; a `number` from an earlier read), `body_offset` (0), `details` (false) | The latest email with sender, recipients, sent time, notes, body, `messages` (newest first, each with `number` and `truncated`), `attachments`, `notices`, `external_sender`, `reactions`, `draft` and `warnings`. `details=true` adds `categories`, `archive_policy`, `retention_label`, `pinned` and `can_react`. A mail in Drafts comes back with `draft` true, its current `key` and `scheduled_for`. Long text comes in parts: `body_length`, `truncated`, `next_body_offset`, `more_messages` | Selects the conversation. With `keep_unread=true` an unread email is marked unread again (Outlook comes to the front for that). `details` and drafts also need Outlook in front, and opening a draft can change its key |
| `outlook_search` | `query` ("" when a filter is given), `scope` (`mailbox`; also `folder`, `subfolders`, `all`), `folder` (none), `limit` (25), `load_more` (0), `offset` (0), and the filters `sender`, `recipient`, `subject`, `since`, `until` (YYYY-MM-DD), `has_attachments`, `unread`, `flagged`, and `full` (false; `true` asks Outlook's own search at once) | The list envelope plus `query`, `scope`, `searched` and `applied` (how each filter was applied); each result has `folder` and `group` | Runs Outlook's search and always cancels it, restoring the previous scope. With `OFFICE_MCP_LOCAL_STORE` on, nothing on screen moves unless the local search finds nothing or `full=true` |
| `outlook_people` | `query` (2 to 100 characters), `limit` (8), `source` (`suggestions` or `contacts`) | `name`, `email`, `source` in the list envelope, from Outlook's suggestions and recently read mail. `contacts` looks in your saved contacts and adds `phone`, `company` and `details` | Types into the search field without searching, then clears it. `contacts` opens People in Outlook for a moment |
| `outlook_needs_reply` | `days` (7), `folder` ("Inbox"), `view` (`both`), `limit` (30), `offset` (0) | Conversations that may wait on you, with a `reason`, unread first, in the list envelope | Same as `outlook_conversations` |
| `outlook_follow_ups` | `min_days` (2), `max_days` (14), `limit` (30), `offset` (0) | Sent mail with no answer in the list envelope: `key`, `subject`, `sent_date`, `to_preview`, `days_waiting` | Opens Sent Items and the Inbox, then puts the view back |
| `outlook_settings` (experimental) | `section` (`automatic_replies`, `rules`, `categories`, `junk`, `signatures`, `notifications`, `reading`, `composing`, `viewing`, `work_schedule`, `sync` or `storage`) | `section`, `values` or `items`, and `notes`. Rules come with their full sentence and `can_enable`. The accounts and privacy pages are never read, nor are the texts and times of automatic replies | Opens Outlook's settings window for a moment and closes it. Does nothing when that window is already open |
| `people_search` | `query` (part of a name or address), `limit` (5) | `people` with `name`, `email`, `title`, `department`, plus `count`, `may_have_more` and `notes` | Types into Outlook's search field without searching, then clears it |
| `people_profile` | `person` (exact address or full name) | The contact card: name, email, `phones`, company, title, department, office, `manager`, presence, `availability`, `working_from`, `work_hours`, `local_time`, `time_zone`. Null means Outlook does not show it | Opens the contact window for a moment and closes it |
| `people_org` | `person` (none, meaning you), `peers` (true), `reports` (true) | The org chart around one person: `person`, `managers` (from the top down), `direct_reports`, `peers`, `works_with`, `truncated`, `read_at`, `cached` | Opens Outlook's Org Explorer and puts the view back. A chart is kept for up to 10 minutes |
| `calendar_events` | `start` (today, ISO date), `days` (1 to 31, default 1), `include_canceled` (false), `limit` (100), `offset` (0), `refresh` (false) | `start`, `end`, `total`, `events`, `truncated`, `next_offset`, `age_seconds` (above 0 when a week read less than a minute ago is reused) and `warnings`. Each event has an `id`, subject, start, end, `all_day`, location, `online_meeting`, organizer, show-as, recurring, canceled | Teams switches to its Calendar for a moment and goes back |
| `calendar_event` | `event` (an `id` from `calendar_events`), `notes_offset` (0), `attendees_offset` (0), `full` (false; `true` always opens the event in Teams) | Time, recurrence pattern, location, organizer, `is_organizer`, `my_response`, response counts, attendees with their responses, `attendees_complete`, notes, `join_url`, `reference`, `warnings` | Opens and closes the event card and its full page; never answers or joins |
| `calendar_availability` | `people` (1 to 20 addresses), `start`, `end`, `duration_minutes` (30) | `slots`, each with `all_free`, `organizer` (you) and the addresses that are `free`, `tentative`, `busy`, `away` or `unknown`, plus `everyone_free`, `truncated` and `warnings` | Fills in a new event form, reads the Scheduling Assistant and discards the form; nobody is notified |
| `teams_chats` | `unread_only` (false), `section` (none), `limit` (0, means all), `order` (`section`, or `recent` for newest first), `expand` (false, opens collapsed sections), `offset` (0) | `chats` from the chat list with unread and muted flags, presence, preview, sender and date, plus `total`, `next_offset`, `collapsed_sections`, `more_available` | Switches Teams to the Chat view if needed |
| `teams_read` | `chat`, `limit` (30), `older` (0), `keep_unread` (false), `before` (none; a message id) | The chat and its `messages` (author, mine, time, text, `quote`, `edited`), `next_before` for the page before, `restored_unread` and `notes` | Opens the chat, so Teams marks it read. `keep_unread=true` marks the newest message from someone else unread again |
| `teams_needs_reply` | `days` (7), `include_meetings` (false), `offset` (0) | `chats` whose last message is not yours, not muted, unread first, plus `next_offset` | Reads the chat list only |
| `teams_activity` | `filter` (`all`, `unread` or `mentions`), `limit` (30), `offset` (0) | `items`: kind, person, title, preview, time label, location, plus `next_offset` | Opens Activity, which can open the latest item and mark it read; the rail is put back |
| `teams_search` | `query` (2 to 200 characters), `limit` (15), `offset` (0) | Typeahead `results`: type, text, chat, members, time and `match` (`all`, `some` or `none` of the longer search words are in it), plus `next_offset` | Types into the search box and clears it |
| `teams_channels` | `team` (none), `unread_only` (false), `offset` (0) | `channels` with team, ids, unread and private flags, plus `next_offset` | Opens the Teams rail, which can open a channel; the rail is put back |
| `teams_channel_read` | `team`, `channel`, `limit` (20), `replies` (true), `before` (none; a `post_id`) | `posts` with author, time, subject, text and replies, plus `next_before` | Opens the channel, so Teams marks it read; the rail is put back |

#### Paging and warnings

A result is cut before it gets too long for a client, and says so instead of dropping items silently.

- The Outlook list tools return `{count, offset, truncated, next_offset, warnings, results}`. When `truncated` is true, call again with `offset` set to `next_offset`.
- The Teams read tools return an object with their list, `returned`, `truncated` (cut because it was too long) and `notes`; the list ones also give `total`. There is more to read while `next_offset` is not null. For messages and posts, pass `next_before` as `before` to go further back until the answer is empty.
- `warnings` carries things like Outlook's sign-in banner, which can mean that new mail is late.
- `calendar_events` ids look like `20261116-0123456789ab`. They stay valid, also after a restart, until the subject, times, organizer or canceled state of the event changes.

#### Upgrading from 0.1

Since 0.2.0 these tools return an object where 0.1 returned a bare list. The items are under the name given here and kept their fields:

| Tool | List is now in |
|---|---|
| `calendar_events` | `events` |
| `outlook_conversations`, `outlook_folders`, `outlook_follow_ups`, `outlook_needs_reply`, `outlook_people` | `results` |
| `teams_chats`, `teams_needs_reply` | `chats` |
| `teams_activity` | `items` |
| `teams_search` | `results` |
| `teams_channels` | `channels` |

A script or prompt that reads the old list has to take the list out of the object first, and should follow `next_offset`.

#### Known limits of people and availability

- Outlook suggests only its best 3 or so matches, so `people_search` with a common first name can miss someone. Search a fuller name. When `people_profile` or `people_org` picks a full name from a list that was full, `notes` says that a namesake may exist; pass the exact address to be sure.
- `people_org` needs Org Explorer pinned in Outlook's left bar. `truncated` names the lists that may be incomplete. `shown` holds the raw card text when Outlook does not show where the title ends, in which case `title` is null.
- `calendar_availability` reports `unknown` when Teams shows no status for someone. Unknown is never counted as free. While `OFFICE_MCP_SEND_ONLY_TO` is set it accepts only listed addresses, because it types them into an event form.

### organize

| Tool | Parameters (defaults) | Effect | Notes |
|---|---|---|---|
| `outlook_archive` | `refs` (1 to 25 keys), `folder` (none) | Moves conversations to Archive | Uses the row's own Archive action when it can, so nothing gets selected |
| `outlook_delete` | `refs`, `folder` | Moves conversations to Deleted Items | Soft only. Refused inside Deleted Items; an alert about permanent deletion is cancelled |
| `outlook_move` | `refs`, `destination` (folder name or path, `focused` or `other`), `folder`, `copy` (false) | Moves conversations, or copies them with `copy=true` | A move or copy that cannot be verified is never repeated. Copying into Deleted Items is refused |
| `outlook_mark` | `refs`, `read` (none), `folder`, `pinned` (none), `add_categories` (none), `remove_categories` (none) | Marks read or unread, pins or unpins, sets categories, and checks the row | Only categories that exist in Outlook. Outlook offers no pin for a conversation with several messages |
| `outlook_flag` | `refs`, `state` (`no_date`; also `today`, `tomorrow`, `this_week`, `next_week`, `clear`), `folder` | Flags or clears the flag | |
| `outlook_save_attachment` | `ref`, `name` (none, meaning every attachment), `folder`, `keep_unread` (true), `message` (none; `eml` or `pdf`) | Saves one attachment, all of them, or the whole mail into `OFFICE_MCP_DOWNLOAD_DIR` | Registered only when that variable is set. Goes through Outlook's Save window into Downloads, then moves the file. `eml` also returns `headers` that help to judge who sent the mail |
| `outlook_draft_save` (experimental) | `kind` (`new`; also `reply`, `reply_all`, `forward`, `edit`), `ref` (none), `to`, `cc`, `bcc`, `subject`, `body`, `attachments`, `sensitivity`, `folder` | Writes a mail and keeps it in Drafts; nothing is sent | Returns the `key` of the draft and the key it `replaces`. An own draft is removed with `outlook_delete` and `folder="Drafts"` |
| `outlook_snooze` (experimental) | `refs`, `until` (`later_today`, `this_evening`, `tomorrow`, `this_weekend`, `next_week` or `clear`), `folder` | Snoozes conversations or brings them back | After `clear` Outlook can take about a minute to show the mail in the Inbox |
| `outlook_folder_set` (experimental) | `folder`, `create` (false), `parent` (none), `new_name` (none), `favorite` (none) | Creates, renames, moves or favorites one folder | One change per call. Folders of Outlook itself are refused, and no folder is ever deleted |
| `outlook_contact_save` (experimental) | `first_name`, `last_name`, `personal_email`, `work_email`, `mobile_phone`, `business_phone`, `company`, `notes`, `contact` (none; an exact saved name or address to edit) | Creates or edits one saved contact | No contact is ever deleted |
| `outlook_rule_set` (experimental) | `name`, and either `conditions` with `actions`, or `enabled`, or `position` (`top`, `bottom`, `up` or `down`); `stop_processing` (true), `dry_run` (false) | Creates an inbox rule, switches one on or off, or moves it | Rules that forward, redirect, delete or mark as junk are never created, switched on or moved. No rule is ever deleted |
| `outlook_sender_list` (experimental) | `address`, `list` (`blocked` or `safe`), `remove` (false) | Adds or removes one blocked or safe sender | Whole domains and your own address are refused, and so is blocking your own organization |
| `outlook_setting_set` (experimental) | `setting` (`default_reminder_minutes`, `desktop_alerts` or `new_mail_sound`), `value` | Changes one of these three settings | `before` in the result is the old value |
| `teams_mark_unread` (experimental) | `chat` | Marks the newest message from someone else unread | Fails cleanly in a chat with only your own messages |

Organize tools take only the 12 character keys from `outlook_conversations` or `outlook_search`. A key stays valid for the same day; a key that no longer matches one row fails that item with "list or search again". Batches report each item, and items not reached within the time budget come back as `skipped`.

### send

| Tool | Parameters (defaults) | Effect |
|---|---|---|
| `outlook_send` | `to` (1 to 20 addresses), `subject`, `body`, `cc` (none), `bcc` (none), `sensitivity` (none), `allow_language_mismatch` (false), `allow_duplicate` (false), `dry_run` (false), and the [mail options](#mail-options) | Sends a new email at once, or at `send_at` |
| `outlook_reply` | `ref` (key), `body`, `reply_all` (false), `cc`, `bcc`, `folder`, `sensitivity`, `allow_language_mismatch`, `allow_duplicate`, `dry_run`, and the mail options | Replies to the latest message of a conversation |
| `outlook_forward` | `ref` (key), `to`, `body` (""), `cc`, `bcc`, `folder`, `sensitivity`, `allow_duplicate`, `dry_run`, `as_attachment` (false), and the mail options | Forwards the latest message, or attaches it as a file |
| `outlook_draft_send` (experimental) | `ref` (key of a draft), `to`, `subject`, `cc`, `bcc`, `attachments`, `send_at`, `allow_duplicate`, `dry_run` | Sends a draft when its recipients, subject and attachments are exactly the ones you name |
| `outlook_undo_send` (experimental) | `ref` (none) | With the key of a scheduled mail, cancels it and leaves it in Drafts. Without `ref`, takes back the last mail this server sent within 30 seconds using Outlook's Undo Send, which exists only while Outlook's own undo delay runs |
| `outlook_react` (experimental) | `ref` (key), `reaction` (`like`; also `love`, `laugh`, `celebrate`, `surprised`, `sad`), `remove` (false), `folder` | Sets or removes your reaction to a mail; everyone on the mail can see it |
| `outlook_auto_reply_set` (experimental) | `enabled`, `internal_text`, `end`, `start`, `external_audience` (`none`, `contacts` or `everyone`), `external_text`, `dry_run` | Turns automatic replies off. Turning them on is only checked with `dry_run=true`; do that in Outlook |
| `calendar_create` | `subject`, `start`, `end`, `attendees` (none), `optional_attendees` (none), `location` (""), `teams_meeting` (none: on when there are attendees), `body` (""), `all_day` (false), `show_as` (`free`, `tentative`, `busy`, `out_of_office` or `working_elsewhere`), `reminder_minutes`, `private` (false), `repeat` (none; `daily`, `weekdays`, `weekly` or `monthly`), `repeat_until` (none; needed with `repeat`), `dry_run` (false) | Creates an event and invites its attendees at once |
| `calendar_update` | `event` (an `id` from `calendar_events`), `scope` (`occurrence` or `series`, needed for a repeating event), `subject`, `start`, `end`, `location`, `body`, `teams_meeting`, `add_attendees`, `add_optional_attendees`, `remove_attendees`, `show_as`, `reminder_minutes`, `private`, `dry_run` | Changes an event you organize and sends the update to its attendees |
| `calendar_cancel` | `event`, `message` (""), `scope`, `dry_run` | Cancels a meeting you organize and tells its attendees. Cannot be undone. An event without attendees is deleted instead |
| `calendar_respond` (experimental) | `event`, `response` (`accept`, `tentative` or `decline`), `notify` (true), `comment` (none), `dry_run` (false), `scope` (`occurrence` or `series`) | Answers an invitation from the Teams event card |
| `teams_send` | `chat` (thread id, exact full name, or the exact address of one person), `text`, `group_ok` (false), `allow_language_mismatch`, `allow_duplicate`, `dry_run` | Posts a message |
| `teams_reply` | `chat`, `message_id`, `text`, `group_ok`, `allow_language_mismatch`, `allow_duplicate`, `dry_run` | Replies with a quote of that message |
| `teams_react` | `chat`, `message_id`, `reaction` (`like`, `heart`, `laugh` or `surprised`), `remove` (false) | Sets or removes a reaction; giving the current state changes nothing |
| `teams_delete_message` | `chat`, `message_id`, `dry_run` (false) | Deletes one of your own messages |

Send results carry `status`: `sent` (verified in Sent Items or the chat), `submitted` (waiting in the Outbox), `not_sent` (mail only: Send was pressed, but the mail stayed in Drafts as a new draft), `unconfirmed` (the send was pressed but it is not known where it went), `scheduled` (waiting in Drafts for `send_at`) or `dry_run`, plus `text_sent` (the exact text after persona fixes) and `persona` (version, fixes, warnings). Never retry an `unconfirmed` send without checking first. Sending the same mail again after `not_sent` needs `allow_duplicate=true`.

A reply or forward is refused while the newest item of the conversation is a saved draft, because Outlook then opens that draft. Send or delete the draft first.

#### Mail options

`outlook_send`, `outlook_reply` and `outlook_forward` also take these. Each one is read back from the mail before Send, and nothing is sent when it does not show.

| Parameter | Meaning |
|---|---|
| `attachments` | Up to 10 plain file names from `OFFICE_MCP_UPLOAD_DIR`, 20 MB each and 25 MB together. Refused while that variable is not set |
| `importance` | `high` or `low` |
| `receipts` | `delivery`, `read` or both. Whether a receipt comes back depends on the other side |
| `protection` | `encrypt_only` or `do_not_forward` |
| `signature` | The exact name of one of Outlook's own signatures, in place of the usual one |
| `send_at` | A local ISO time from 5 minutes ahead until the end of tomorrow. The mail waits in Drafts as `scheduled`, and `outlook_undo_send` with its key cancels it |

The result warns when a signature card that an add-in normally adds is missing.

Mail can carry a sensitivity label. `sensitivity` is the path in Outlook's Sensitivity menu, such as `["Confidential", "Internal"]`. Without it, `OFFICE_MCP_DEFAULT_SENSITIVITY` is used only when every recipient has your own mail domain; a mail to anyone outside, or without a default, is refused with the list of labels. A reply or forward keeps the label of the original mail. Nothing is sent while the labels cannot be read or the label on the mail cannot be matched. The result names the label in `sensitivity` and its origin in `sensitivity_source` (`explicit`, `default` or `kept`). When Outlook offers no labels, none is needed.

Unknown arguments are refused, so a misspelled `dry_run` never runs the real action.

The calendar tools return `status` (`created`, `updated`, `unchanged`, `canceled`, `deleted`, `unconfirmed` or `dry_run`), `detail`, `event` (the new id), `join_url` (the Teams link of the saved meeting), `notified`, `form` (what the filled in form showed), `persona` and `warnings`. Their `dry_run=true` fills in the real form in Teams, reads it back and discards it, so problems with an attendee show up before anyone is invited; `calendar_cancel` stops before the cancellation step. For `calendar_respond` it opens the event card, checks that it is the right event and that the answer, scope and message controls are there, and closes it again without answering.

An event with attendees is a Teams meeting unless `teams_meeting` is false, and the result then warns that it has no link. `calendar_update` with `teams_meeting=true` turns a normal event into a Teams meeting, and so does adding its first attendees.

What the calendar tools refuse, with nothing sent:

- saving a repeating event, unless `calendar_create` is listed in `OFFICE_MCP_EXPERIMENTAL` or that is `all` (`dry_run=true` always works); moving a whole series, replacing text that holds Teams join details, or turning a Teams meeting back into a normal event;
- deleting a repeating event without attendees (delete it in Teams), or any delete question from Teams that is not plainly about one event;
- an attendee that Teams does not resolve to exactly one person with that address;
- `calendar_respond` on your own event, or to change an answer you already gave;
- `calendar_respond` with `notify=true` while `OFFICE_MCP_SEND_ONLY_TO` is set.

For an all-day event `calendar_create` and `calendar_update` take the last day itself as `end`, while `calendar_events` gives the day after the last day.

Every tool carries MCP annotations that follow its effect: reads are `read_only_hint=true`; tools that mark mail or chats read have `read_only_hint=false`; organize tools that move or mark are idempotent; deletes and `calendar_cancel` are `destructive_hint=true`; send tools are `open_world_hint=true`.

## Safety model

- **Opt-in groups.** The default exposes only the 23 stable `read` tools. `outlook_settings` is a `read` tool too, but experimental. `OFFICE_MCP_READ_ONLY=true` hides every write tool whatever the other variables say. `OFFICE_MCP_DISABLED_TOOLS` removes single tools, and an unknown name in it or in `OFFICE_MCP_EXPERIMENTAL` stops the server at startup.
- **Checks before any UI.** Arguments, the persona rules, the recipient allowlist and the duplicate guard run before a compose window, chat box or event form is touched. A mail `dry_run` runs these checks, opens one empty mail to look at the signature and discards it; for `outlook_draft_send` it opens the draft and closes it again. A Teams `dry_run` still opens the chat to read it, and types nothing. A calendar `dry_run` fills in the form and discards it, or for `calendar_respond` opens the event card and closes it.
- **Exact targets.** Outlook write tools take keys only; Teams write tools take a thread id or the exact full chat name, and `teams_send` also the exact address of one person. Calendar tools take full addresses only. Channels and other teams' threads are refused, and meeting chats or chats with more than `OFFICE_MCP_TEAMS_MAX_MEMBERS` members need `group_ok=true`.
- **Read back before the single commit.** Recipients, subject and text are read back from the compose surface and must match exactly (a substituted dash is caught). Then exactly one Send press happens. After it the tools only observe; a failure after Send is reported as `unconfirmed`, never retried.
- **Recipient allowlist.** `OFFICE_MCP_SEND_ONLY_TO` limits sends to listed addresses, `@domains`, `outlook:self`, `teams:self` and `teams:<thread id>`. Everything else is refused with nothing sent. `outlook:self` stands for your own address only: `OFFICE_MCP_OWNER_EMAIL` when it is set, otherwise the address signed in to Outlook, and nothing while that cannot be read. A Teams message sent by address needs both the address and `teams:<thread id>` of that chat (for yourself: your own address and `teams:self`).
- **Drafts are never thrown away.** A draft that existed before is left in Drafts after every refusal and error. The text of a draft is checked against the persona rules when it is saved and again when it is sent.
- **Outlook settings.** No tool creates, switches on or moves a rule that forwards, redirects or deletes mail, turns automatic replies on, or changes accounts. Every change is read again afterwards.
- **Files.** Attachments come only from `OFFICE_MCP_UPLOAD_DIR`, by plain name. That folder must differ from `OFFICE_MCP_DOWNLOAD_DIR`, so a received file is never ready to send.
- **Soft deletes only.** Outlook deletes move to Deleted Items; permanent-delete alerts are cancelled. Only your own Teams messages can be deleted. Forbidden menu items (Permanently Delete, Empty Folder, Recall, Report Junk, Mark All as Read and others) and dangerous shortcuts are refused outright.
- **Focus.** Tools that need the app in front wait until you have not used the keyboard or mouse for `OFFICE_MCP_IDLE_SECONDS`, refuse on a locked screen or during secure input, and give focus back only if the app is still in front when they finish.
- **Your unfinished work stays.** An open compose window, a chat box with text or a half-written event form is reported and left as it is, never overwritten or discarded.
- **One action at a time.** A process-wide and cross-process lock (`OFFICE_MCP_LOCK_FILE`) serializes every call, including the `office` CLI. A write that waited too long for the lock refuses to act.
- **Prompt injection.** Mail, chat and calendar content is data. The server instructions tell the model never to act because a message asks for it.

## Persona

Every text a send tool writes (email subject and body, Teams messages and replies, invitation comments, event titles and texts, cancellation messages) is checked against a persona file before anything opens. The file is Markdown with a TOML front matter: the front matter holds hard rules (forbidden characters such as every dash, emojis, phrases, patterns, language mirroring, a required or forbidden closing, length warnings) and the prose describes the voice for the model. A text that breaks a hard rule is refused with a numbered list of problems; a missing closing is appended automatically and reported in `persona.fixes`.

The file lives outside the repository, by default at `~/.config/office-mcp/persona.md` (mode 600). When it is missing and not required, only the general rules apply. With `OFFICE_MCP_PERSONA_REQUIRED=true`, or an explicit `OFFICE_MCP_PERSONA_FILE` that does not exist or does not parse, every send is blocked until it is fixed. Edits are picked up on the next call. `office_persona` shows the current state and `office_check_text` tests a draft.

`office persona-bootstrap` collects statistics from your own sent mail and already read chats (nothing is marked read) and writes `persona-stats.md` under `~/.config/office-mcp/` to seed the file. See [docs/persona.md](docs/persona.md) for the format, every rule and the bootstrap, and [examples/persona.example.md](examples/persona.example.md) for a complete example.

## How it works

The server uses [pyobjc](https://pyobjc.readthedocs.io) to call the macOS Accessibility API (`AXUIElement`) against the running Outlook and Teams processes. It reads the folder pane, message list, reading pane, the Teams chat list, message pane and calendar from the accessibility tree, and presses rows, buttons and menu items the same way assistive technology does. Because it uses the desktop apps you are already signed in to, it needs no credentials of its own and only sees what your account can already see.

Before doing anything, every Outlook tool checks that Outlook is working. If Outlook shows the "Outlook is offline" banner, or its calendar's "Today" is not the Mac's date, the tool fails with an "Outlook is not working right now" error that says what is wrong and how to fix it, instead of returning out-of-date mail. A banner that asks to sign in again is a warning, not an error, because mail can keep arriving behind it: results carry it in `warnings`. `office_status` runs the same check for Outlook and looks for the Teams app bar, the Calendar button and the Org Explorer button, but never opens or focuses an app, so it cannot promise that a page loads.

### Fast answers from Outlook's local store

Reading through the screen takes 1 to 10 seconds. With `OFFICE_MCP_LOCAL_STORE=true` the server reads the file in which the new Outlook keeps its mail and calendar (`HxStore.hxd` in your Outlook profile) and answers most questions in well under a second, without touching the screen, marking anything read or making a network call. The file is opened read-only and never copied. No sign-in token is read.

| Answered from the store | Still read in the app |
|---|---|
| `outlook_conversations`, `outlook_needs_reply`, `outlook_follow_ups` | Drafts, `refresh=true`, `load_more`, the filters `to_me`, `mentions_me` and `category` |
| `outlook_read` | Drafts, `details=true`, `keep_unread=false`, a `ref` that is not a key, a mail whose text Outlook did not keep |
| `outlook_search`: subject, people, text and attachment names | `full=true`, search operators such as `from:`, and every search that finds nothing locally |
| `calendar_events` from 90 days ago to 350 days ahead, `calendar_event` | `refresh=true`, `full=true`, other dates, an event whose people or details Outlook did not keep |

Every answer has a `source`: `outlook_store`, `outlook_window` or `teams_window`. The server goes back to the app by itself, with the same result fields, when:

- Outlook is not running, is offline or shows an old date;
- the file did not change for 15 minutes and Outlook cannot be confirmed to work;
- this server changed the calendar less than 2 minutes ago, or Outlook has not saved its file since a change made through this server, so that you never see the state before your own change (after a change to mail the answer first waits up to 4 seconds for that);
- the file is damaged or its list of current entries cannot be read, because deleted mail could then show up;
- more than one own calendar is in the file;
- the file has a layout that this version does not know, for example after an Outlook update.

`office_status` shows the reason in `local_store_problem`. The first reading takes about 10 seconds after the start and the server then needs about 450 MB of memory for a store of 200 MB. The file format is not documented by Microsoft; [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md) names the projects whose published work on it made this possible.

## Requirements

- macOS with a logged-in GUI session (the apps must be on screen, not running behind a locked or headless session).
- The new Outlook for Mac (bundle id `com.microsoft.Outlook`), signed in.
- The new Microsoft Teams (bundle id `com.microsoft.teams2`), signed in.
- English UI in both apps. The parsers match English labels such as "Load more conversations", "Mark as Unread" and "Unread message".
- Date formats: the Outlook message list must show dates as D/M/YYYY with 12-hour or 24-hour times. The Teams chat list shows dates as M/D or M/D/YYYY.
- For `OFFICE_MCP_LOCAL_STORE`: the default Outlook profile (`Main Identity`) with one mailbox, day/month/year dates and a 24-hour clock in the message list, so that keys are the same from both sources.
- The Accessibility permission for the process that starts the server (see [Setup](#setup)).
- [uv](https://docs.astral.sh/uv/) and Python 3.13 (uv installs Python for you).

## Setup

1. Clone the repository on the Mac and install the server:

   ```sh
   git clone https://github.com/MajidRaimi/mcp-suite
   cd mcp-suite
   uv sync --package office-mcp
   ```

2. Grant Accessibility in System Settings, Privacy and Security, Accessibility, to the app that starts the server:
   - your terminal (Terminal or iTerm) when you run it by hand,
   - Claude.app when Claude Desktop starts it over stdio,
   - `/usr/libexec/sshd-keygen-wrapper` when it is started over SSH from another machine,
   - the `python3` binary in `.venv` (or `uv`) when launchd starts it.

   Restart the server after you grant it.

3. Check the result:

   ```sh
   uv run --package office-mcp office status
   ```

   `accessibility`, `outlook_running` and `teams_running` should be `true`.

## Configuration

The server reads these variables from its environment. `.env.example` lists every one with its default. The server does not load a `.env` file by itself; export the variables, put them in your client's `env` block, or run with `uv run --env-file servers/office/.env ...`. Values are trimmed, a blank value counts as unset, and an invalid value stops the server at startup with a clear message.

| Variable | Default | Meaning |
|---|---|---|
| `OFFICE_MCP_TRANSPORT` | `stdio` | `stdio` or `streamable-http`. `--transport` and `--http` override it. |
| `OFFICE_MCP_HOST` | `127.0.0.1` | HTTP bind address. `--host` overrides it. |
| `OFFICE_MCP_PORT` | `8769` | HTTP port. `--port` overrides it. |
| `OFFICE_MCP_TIMEZONE` | system zone, else UTC | IANA zone used for Teams message timestamps. List labels are read against the Mac's own date. |
| `OFFICE_MCP_TOKEN` | unset | When set, every HTTP request (including `/health`) must send `Authorization: Bearer <token>`. Ignored for stdio. |
| `OFFICE_MCP_ALLOWED_HOSTS` | unset | Comma-separated `host` or `host:port` values accepted in the `Host` and `Origin` headers, in addition to loopback. |
| `OFFICE_MCP_OWNER_NAME` | unset | Name used in the instructions and descriptions. Falls back to "the user". |
| `OFFICE_MCP_OWNER_EMAIL` | unset | Your own address. Used for reply all, follow-ups and the persona's account scoping; when unset it is read from the Outlook window title. Set it when `teams_send` should reach you by your own address. |
| `OFFICE_MCP_DEFAULT_SENSITIVITY` | unset | Sensitivity label for mail inside your own domain, as the menu path, for example `Confidential > Internal`. |
| `OFFICE_MCP_TOOLS` | `read` | Comma-separated groups (`read`, `organize`, `send`) or `all`. `read` is always included. |
| `OFFICE_MCP_READ_ONLY` | `false` | `true` exposes only the stable `read` tools, whatever the other variables say. |
| `OFFICE_MCP_DISABLED_TOOLS` | unset | Comma-separated tool names to hide. |
| `OFFICE_MCP_EXPERIMENTAL` | unset | Comma-separated experimental tool names to register, or `all`. Listing `calendar_create` allows it to save repeating events. |
| `OFFICE_MCP_UPFRONT_TOOLS` | unset | Comma-separated tool names that Claude Code loads at the start of a session instead of searching for them first (`anthropic/alwaysLoad`). Saves a step on the questions you ask most; every name costs context in each session. |
| `OFFICE_MCP_PERSONA_FILE` | `~/.config/office-mcp/persona.md` | The persona file. Setting it explicitly makes a missing file block sends. |
| `OFFICE_MCP_PERSONA_REQUIRED` | `false` | `true` blocks every send while the persona file is missing or invalid. |
| `OFFICE_MCP_SEND_ONLY_TO` | unset | Recipient allowlist: `user@domain`, `@domain`, `outlook:self` (`OFFICE_MCP_OWNER_EMAIL`, or else the address signed in to Outlook), `teams:self` and `teams:<thread id>` entries. Unset means no allowlist. |
| `OFFICE_MCP_SELF_CHAT_THREAD` | `48:notes` | Thread id that `teams:self` stands for. |
| `OFFICE_MCP_TEAMS_MAX_MEMBERS` | `25` | Group chats with more members need `group_ok=true` (2 to 1000). |
| `OFFICE_MCP_RESTORE_FRONTMOST` | `true` | Give focus back to the previous app after a tool brought Outlook or Teams forward. |
| `OFFICE_MCP_IDLE_SECONDS` | `1.5` | How long you must not have used the Mac before a tool brings an app forward (0 to 30, 0 turns the wait off). |
| `OFFICE_MCP_ACTION_TIMEOUT` | `12` | Seconds a single UI step waits for the app (1 to 120). |
| `OFFICE_MCP_LOCK_FILE` | `~/Library/Caches/office-mcp/ui.lock` | Cross-process lock shared by the server and the CLI. |
| `OFFICE_MCP_LOCK_TIMEOUT` | `20` | Seconds a write waits for the lock before it fails as busy (1 to 300). Reads wait at least 90 seconds. |
| `OFFICE_MCP_STALE_AFTER` | `10` | A write that waited longer than this for the lock refuses to act (1 to 300). |
| `OFFICE_MCP_LOCAL_STORE` | `false` | `true` answers from [Outlook's local store](#fast-answers-from-outlooks-local-store) where it can. |
| `OFFICE_MCP_DOWNLOAD_DIR` | unset | Absolute folder for `outlook_save_attachment`. The tool is registered only when it is set. |
| `OFFICE_MCP_UPLOAD_DIR` | unset | The only folder that files can be attached from, for example `~/Downloads/Office uploads`. It must be a visible folder directly inside `~/Downloads` and differ from the download folder. While unset, `attachments` is refused. |

The experimental tools stay off until they are listed. A typical owner setup turns on everything stable and keeps the invitation responses off for good:

```sh
OFFICE_MCP_TOOLS=all
OFFICE_MCP_DISABLED_TOOLS=calendar_respond
OFFICE_MCP_PERSONA_FILE=~/.config/office-mcp/persona.md
OFFICE_MCP_PERSONA_REQUIRED=true
```

## Running

stdio, for clients that start the server themselves:

```sh
uv run --package office-mcp office-mcp
```

Streamable HTTP on `http://127.0.0.1:8769/mcp` (stateless, JSON responses):

```sh
uv run --package office-mcp office-mcp --http --port 8769
curl http://127.0.0.1:8769/health
```

To start HTTP mode at login, copy [`examples/local.office-mcp.plist`](examples/local.office-mcp.plist) to `~/Library/LaunchAgents/`, adjust the paths, and load it with `launchctl bootstrap gui/$(id -u) ~/Library/LaunchAgents/local.office-mcp.plist`. Grant Accessibility to the Python binary that launchd starts.

### CLI

`office` runs the same tools and prints JSON. Every tool is a subcommand named after it with dashes (`office outlook-search budget --scope all`); required parameters are positional, list parameters repeat (`--to a@example.com --to b@example.com`), and booleans take `--flag` or `--no-flag`. The parts of a rule are JSON objects (`--actions '{"move_to": "Atlas"}'`). The same exposure variables apply, so a tool that the server would not expose is refused. The old short names still work:

```sh
uv run --package office-mcp office status
uv run --package office-mcp office folders
uv run --package office-mcp office mail --folder Inbox --days 3 --view both
uv run --package office-mcp office read-mail <key>
uv run --package office-mcp office chats --unread-only
uv run --package office-mcp office read-chat "Jane Doe" --limit 10
uv run --package office-mcp office needs-reply --days 7
uv run --package office-mcp office office-check-text "Draft text" email
uv run --package office-mcp office persona-bootstrap --emails 40 --chats 15 --per-chat 20
```

`office read-mail` keeps the unread state by default; pass `--mark-read` (or `--no-keep-unread`) to leave it read.

## Connecting clients

### Claude Code

Over stdio:

```sh
claude mcp add office -- uv run --quiet --no-dev --project /path/to/mcp-suite/servers/office office-mcp
```

Over HTTP, with the server running:

```sh
claude mcp add --transport http --scope user office http://127.0.0.1:8769/mcp \
  --header "Authorization: Bearer your-token"
```

### Claude Desktop

Add this to `claude_desktop_config.json` and grant Accessibility to Claude.app:

```json
{
  "mcpServers": {
    "office": {
      "command": "uv",
      "args": ["run", "--quiet", "--no-dev", "--project", "/path/to/mcp-suite/servers/office", "office-mcp"],
      "env": { "OFFICE_MCP_TIMEZONE": "Europe/London" }
    }
  }
}
```

### Open WebUI

In Admin Settings, External Tools, add a server of type "MCP (Streamable HTTP)" with the URL `http://127.0.0.1:8769/mcp`. If Open WebUI runs in Docker, use `http://host.docker.internal:8769/mcp`, set `OFFICE_MCP_ALLOWED_HOSTS=host.docker.internal`, and set `OFFICE_MCP_TOKEN` and the matching bearer token in Open WebUI.

### From another machine over SSH

The server has to run on the Mac, but the client can live elsewhere. Two scripts in [`examples/`](examples) cover this. Both read `MAC_HOST` (required), plus optional `MAC_USER`, `MAC_REPO` (default `$HOME/mcp-suite`) and `MAC_UV` (default `$HOME/.local/bin/uv`). `ssh-tunnel.sh` also reads `LOCAL_PORT`, `REMOTE_PORT` (default 8769) and `START_REMOTE`.

- [`ssh-stdio.sh`](examples/ssh-stdio.sh) runs the server over SSH as a stdio MCP server.
- [`ssh-tunnel.sh`](examples/ssh-tunnel.sh) forwards a local port to the Mac and starts HTTP mode there for as long as the tunnel lives. [`office-mcp.service`](examples/office-mcp.service) is a systemd user unit that keeps the tunnel up, reading `~/.config/office-mcp/tunnel.env` (see [`tunnel.env.example`](examples/tunnel.env.example)).

A server started over SSH needs Accessibility granted to `/usr/libexec/sshd-keygen-wrapper` on the Mac.

## Live testing

The unit tests run anywhere against fakes. The real apps are tested by a self-only protocol on the Mac: every message goes to your own address and your own Teams chat, enforced by `OFFICE_MCP_SEND_ONLY_TO`. The steps, preconditions and pass rules are in [docs/live-testing.md](docs/live-testing.md). The harness in `tests/live/` runs only with `OFFICE_MCP_LIVE=1` and the `live` marker, and refuses unless `office_status.send_only_to` is exactly your address (or `outlook:self`) and your self chat (or `teams:self`).

## Security and limitations

- The Accessibility permission lets the granted process read and control the entire UI of the Mac. Grant it only to processes you trust.
- Granting Accessibility to `sshd-keygen-wrapper` gives that power to every SSH session on the Mac. Prefer a dedicated Mac or VM.
- The tools change what is on screen, and write tools bring the apps forward. They wait for you to be idle, but do not use the Mac interactively while a client is calling write tools.
- Sends go out at once unless a mail has `send_at`; the persona, allowlist and duplicate checks are the guard rails. To look at a mail first, turn on `outlook_draft_save`.
- Tool output (names, addresses, mail and chat content) goes to whatever model provider your MCP client uses. Treat it as confidential.
- Message content can contain prompt injection. Keep the write groups off for clients you do not fully control, or use `OFFICE_MCP_SEND_ONLY_TO`.
- HTTP mode has no authentication unless `OFFICE_MCP_TOKEN` is set. Keep it on loopback and use the SSH tunnel for remote access.
- This is UI scraping. A Microsoft update to Outlook or Teams can change labels or layout and break a tool until it is updated. Non-English UIs and other date formats are not supported.

## Development

From `servers/office`:

```sh
uv run ruff check .
uv run ruff format --check .
uv run mypy src tests
uv run pytest
uv run python -I scripts/no_comments.py src tests scripts
uv run python -I scripts/contract_check.py
```

The tests run on any OS. pyobjc is imported only when the server first touches the apps, and every feature is tested against fake accessibility trees, gateways and scopes. Live tests are excluded by default (`-m 'not live'`).

Layout:

```
src/office_mcp/
  server.py          MCP server, transports, registration
  cli.py             office CLI generated from the tool specs
  container.py       wires settings, drivers, services and tool specs
  tools.py           office_status
  bootstrap.py       sources for persona-bootstrap
  descriptions.py    server instructions
  features/outlook/  folders, list, reading, search, people, organize, compose, drafts, settings
  features/people/   directory search, contact cards, org chart
  features/calendar/ Teams calendar events, responses, availability, event forms
  features/teams/    chats, messages, activity, search, channels, writing
  features/persona/  persona file, rules, guard and bootstrap
  shared/            settings, registry, accessibility core, focus, menus, runner, text
```

## Troubleshooting

- **"Outlook is not working right now. Outlook is offline..."**: press Go Online in the yellow banner or sign in again, then retry.
- **"Outlook is not working right now. Outlook's view is stuck on..."**: quit and reopen Outlook.
- **`accessibility: false`** in `office status`: grant Accessibility to the process that starts the server and restart it.
- **BusyError "another office action is still running"**: another call (or the CLI) holds the lock. A read already waited 90 seconds for it, a write `OFFICE_MCP_LOCK_TIMEOUT`. Wait and retry. "the owner is using the Mac" means you were typing or moving the mouse; the tool waits up to 10 seconds for `OFFICE_MCP_IDLE_SECONDS` of idle time.
- **ActivationError "could not bring ... to the front"**: another app or a dialog kept focus. Close the dialog and retry.
- **SessionUnavailableError**: the screen is locked or a password field has secure input on. Unlock the Mac or leave the password field.
- **MenuItemDisabledError**: the app was not frontmost or nothing was selected, so the menu item was off. Retry when the Mac is idle.
- **PersonaViolationError "Not sent: the text breaks N persona rules"**: fix each listed problem and call again, or test with `office_check_text` first. "The persona file is missing" or "invalid" means sends stay blocked until the file is fixed; `office_persona` shows the error.
- **RecipientNotAllowedError**: the target is not in `OFFICE_MCP_SEND_ONLY_TO`. Nothing was sent.
- **SendRefusedError**: Outlook or Teams showed an alert after Send, or Teams sent part of the text early. The alert text is in the message; nothing more was sent.
- **ComposeBusyError**: a compose window, reply, chat box or event form already holds text (perhaps your own unfinished draft). Finish or discard it in the app first. A reply or forward also reports it when the conversation holds a saved draft.
- **`outlook_sign_in_needed: true`**: Outlook shows its sign-in banner. Click Sign in on it in Outlook; the server never does.
- **`teams_working: false`**: Teams runs but shows no app bar. It may be signed out, loading or showing a dialog. Look at Teams on the Mac.
- **"attachments are off on this server"**: set `OFFICE_MCP_UPLOAD_DIR` to a folder directly inside Downloads and restart the server.
- **"the Outlook settings window is already open"**: close it in Outlook and retry.
- **"list Drafts for its new key"**: opening or saving a draft can change its key. List `Drafts` again and use the new one.
- **"Drafts holds another mail with the same subject"**: Outlook does not show which of two equal drafts is open, so none is changed, sent or cancelled. Delete the extra one or finish it in Outlook.
- **"holds the text of an untitled draft"**: Drafts has a draft without subject and recipient, and the new mail showed the same text, so it was left alone. Give that draft a subject or delete it.
- **"did not prove that it shows the chosen row"**: two mails in the list look the same and their recipients do not tell them apart. Finish or delete one of them in Outlook.
- **`people_ready: false`**: pin Org Explorer in Outlook's left bar.
- **`local_store_problem`** in `office_status`: why the last question was answered by the app instead of the local store. "unknown layout" stays until this server is updated for your Outlook version; the tools keep working through the screen.
- **`calendar_ready: false`**: pin Calendar in the Teams app bar.
- **DuplicateSendError**: the same text went out recently, or the same mail still waits in Drafts for its send time (cancel that one with `outlook_undo_send` and its key). Pass `allow_duplicate=true` only when it really must go out again.
- **"office-mcp reads Outlook and Teams through the macOS accessibility API..."**: the server runs on a machine that is not a Mac, or pyobjc is missing.
- **Wrong Teams message timestamps**: set `OFFICE_MCP_TIMEZONE` to your zone.
- **421 "Invalid Host header"** over HTTP: add the host name your client uses to `OFFICE_MCP_ALLOWED_HOSTS`.
- **401 unauthorized**: the client is not sending `Authorization: Bearer <token>` matching `OFFICE_MCP_TOKEN`.
