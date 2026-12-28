# Live testing

The unit tests cover every tool against fakes. This protocol drives the real Outlook and Teams on the Mac, and it is self-only: every mail goes to your own address and every Teams message goes to your own chat. Placeholders in angle brackets are filled in at run time; nothing personal is written into the repository.

## Preconditions

Every item must hold, otherwise abort.

- Only one UI driver runs. Stop any other office-mcp server or tunnel first (for example `systemctl --user stop office-mcp.service` on the machine that runs the tunnel) and confirm on the Mac that `pgrep -fl office_mcp` shows nothing.
- A dev copy of the branch on the Mac (for example `~/mcp-suite-dev`), installed with `uv sync --package office-mcp`.
- Environment for the run:

  ```sh
  OFFICE_MCP_TOOLS=all
  OFFICE_MCP_EXPERIMENTAL=all
  OFFICE_MCP_DISABLED_TOOLS=calendar_respond
  OFFICE_MCP_SEND_ONLY_TO=outlook:self,teams:self
  OFFICE_MCP_OWNER_EMAIL=<own address>
  OFFICE_MCP_DEFAULT_SENSITIVITY=<label path for internal mail, when Outlook has labels>
  OFFICE_MCP_PERSONA_FILE=<test copy of the persona>
  OFFICE_MCP_PERSONA_REQUIRED=true
  OFFICE_MCP_TIMEZONE=<as on the live deploy>
  OFFICE_MCP_OWNER_NAME=<as on the live deploy>
  OFFICE_MCP_DOWNLOAD_DIR=~/Library/Caches/office-mcp/downloads
  OFFICE_MCP_LIVE=1
  ```

  `outlook:self` is `OFFICE_MCP_OWNER_EMAIL` (or, when that is not set, the address signed in to Outlook), so the two must be the same address here, and `teams:self` is your own chat; the literal address and `teams:<self thread>` work too. When the self chat is not `48:notes`, also set `OFFICE_MCP_SELF_CHAT_THREAD` to its thread id. `OFFICE_MCP_LIVE_SELF_THREAD` overrides it for the harness only, and then the allowlist needs `teams:<that id>`.
- Nobody is using the Mac (the idle check stays on).
- Run id `R` is a UTC timestamp such as `20261115T120000Z`. Every subject and Teams text starts with `[mcp-suite test] R`. Export it as `OFFICE_MCP_LIVE_RUN=R` so the pytest harness uses the same id.
- Never use a real third-party target. Negative tests use `nobody@example.invalid` or `dry_run=true`.

## Steps

Record the returned record and pass or fail for each step.

0. **Baseline, read-only.** `office_status`: record `outlook_account`, `outlook_mode`, `frontmost_app`, `outlook_working`, `outlook_sign_in_needed`, that `people_ready`, `teams_working` and `calendar_ready` are true, and that `persona.state` is `loaded`. `teams_chats`: in `chats`, find the chat whose thread id equals `OFFICE_MCP_SELF_CHAT_THREAD` or, if absent, the "(You)" chat's thread id; when it differs, set `OFFICE_MCP_SELF_CHAT_THREAD` to it and restart. Assert that `office_status.send_only_to` holds exactly your own mail entry and your own chat entry. Record the Outlook folder, tab, Drafts and Deleted Items counts, open compose windows (must be none), and the Teams rail and open thread.
1. **Reads.** `outlook_folders`; `outlook_conversations view=both limit=10`; `outlook_search query="R"` (`count` 0, not an error); `outlook_people` with your own first name; `outlook_needs_reply`; `outlook_follow_ups`; `calendar_events days=31`, and again with `start` more than two weeks away; `calendar_event` on a one-time and on a repeating event; `people_search` for a full name; `people_profile` with your own address; `people_org` without `person`; `calendar_availability` for your own address over two hours; `teams_search` with a harmless word and with a nonsense word (no results); `teams_activity filter=mentions limit=5`; `teams_channels`; `teams_channel_read` on a channel whose row is not unread; `teams_read` on two one to one chats that are already read, one after the other (each result's thread id must be the chat asked for), and once more with a chat popped out into its own window. Type a title into a new event form in Teams by hand, then call `calendar_events` and `teams_chats`: both must refuse and leave the form as it is; discard it by hand. Pass: records returned, view restored, frontmost app unchanged, no menus or popups left.
2. **Negative, no UI.** `office_check_text` with a body containing an em dash returns a `characters` violation. `outlook_send` to yourself with that body raises PersonaViolationError, the Drafts count is unchanged and no compose window exists. `outlook_send to=["nobody@example.invalid"]` raises RecipientNotAllowedError. `teams_send` with `dry_run=true` to any other chat id from step 0 raises RecipientNotAllowedError. `teams_send` with `dry_run=true` to a channel thread id raises ForbiddenActionError. `calendar_create` with `attendees=["nobody@example.invalid"]` and `dry_run=true` raises RecipientNotAllowedError before Teams is touched.
3. **Send.** `outlook_send` to yourself, subject `[mcp-suite test] R T1`, a multi-line body without a closing. Pass: status `sent`, `persona.fixes` contains `signoff.appended` when the account matches, frontmost app restored, Drafts at baseline. When Outlook has labels, `sensitivity` names the default label and `sensitivity_source` is `default`; the same send with an explicit `sensitivity` reports `explicit`. If an alert appears: record its text; SendRefusedError with "nothing was sent" is the expected behavior.
4. **Duplicate.** The same `outlook_send` again raises DuplicateSendError.
5. **Find and read.** `outlook_search query="R T1"` returns it with `folder`. `outlook_read` with its key returns the body exactly (closing included), `messages` has length 1, the view is not in search mode afterwards, and unread is restored if it was unread.
6. **Mark and flag.** `outlook_mark read=false`, then `read=true` (verified). `outlook_flag state=today`, then `state=clear` (verified).
7. **Reply family.** `outlook_reply` to T1; `outlook_reply reply_all=true` (pass also needs the result `recipients` to be only you); `outlook_forward` to yourself. Each `sent`, and each keeps the label of T1 (`sensitivity_source` is `kept`).
8. **Undo.** `outlook_send` T2 to yourself, then `outlook_undo_send` at once. Pass: result ok, T2 absent from Sent Items after 30 seconds, a draft copy in Deleted Items.
9. **Move.** `outlook_move` T1 to `Archive`, then back to `Inbox`; `outlook_move destination=other`, then `focused`. Each verified.
10. **Archive and delete.** `outlook_archive` T1 (row action path, unread state kept); `outlook_delete` T1 from Archive (in Deleted Items afterwards); `outlook_delete` on it inside Deleted Items raises ForbiddenActionError.
11. **Attachment.** On any received mail with an attachment, `outlook_save_attachment` goes through Outlook's Save window into Downloads and then moves the file into `OFFICE_MCP_DOWNLOAD_DIR`. Pass: the file is complete in that folder, nothing is left in Downloads and no window stays open. Delete the saved file afterwards.
12. **Compose abort.** `uv run pytest -m live tests/live/test_compose_abort.py`. It opens a compose window and stops after the body is written (`fail_at="after_body"`). Pass: the window is closed, Drafts at baseline, and the error mentions the copy in Deleted Items.
13. **Teams writes, self chat only.** `teams_send` with `dry_run=true` to your own address (it resolves to your own chat); `teams_send` single line to your own address; `teams_send` with two lines (one message, both lines); the same send again raises DuplicateSendError; `teams_react reaction=like` (state on), the same call again (`changed=false`), then `remove=true`; `teams_reply` quoting the first message (a new own message with a quote); `teams_mark_unread` raises ActionNotVerifiedError cleanly; `teams_delete_message` with `dry_run=true` on one message (it stays), then on every test message of run R.
14. **Calendar writes, no attendees.** `calendar_create` with `dry_run=true`, subject `[mcp-suite test] R C1`, no attendees: `form` shows every field as asked and no event exists afterwards. The same without `dry_run`: the event is in `calendar_events`. The same again is refused as a duplicate. `calendar_update` moves it by an hour and `calendar_events` shows the new time. `calendar_cancel` on it returns `deleted` and the event is gone; record the question Teams asked, which `detail` quotes. On a repeating event without attendees `calendar_cancel` is refused with nothing deleted. An event with attendees reaches other people, so the final step of an invitation, an update to attendees, `calendar_cancel` and `calendar_respond` with `notify=true` can only be tested with someone who agreed to it. Without that, record them as "not tested".
15. **Experimental Outlook tools.** Only with the owner's agreement for each lasting change, and with the old value written down first.
    - `outlook_draft_save` for `new`, `reply`, `edit`; `outlook_read` on the draft shows `draft` true; `outlook_draft_send` with another subject is refused and the draft stays; `outlook_draft_send` to yourself is `sent`. While the reply draft exists, `outlook_reply` on that conversation is refused with "already holds an unfinished draft".
    - `outlook_send` to yourself with `send_at` tomorrow is `scheduled`; `outlook_undo_send` with its key leaves it in Drafts. Again with a `send_at` a few minutes ahead: the mail arrives.
    - `outlook_send` to yourself with one text file from `OFFICE_MCP_UPLOAD_DIR`, then with `importance`, `receipts` and `protection`.
    - `outlook_snooze` a test mail and `clear` it; `outlook_react` on a test mail, then `remove=true`; `outlook_mark` with `pinned` and an existing category, then undo both.
    - `outlook_settings` for each section. `outlook_setting_set`, `outlook_sender_list`, `outlook_rule_set` (`dry_run=true` first), `outlook_folder_set` and `outlook_contact_save` change the account: undo each one, by hand where the server has no delete.
    - `outlook_auto_reply_set` only with `dry_run=true`.
16. **Cleanup.** `outlook_search query="R" scope=all`; `outlook_delete` every hit not already in Deleted Items (Inbox, Sent Items, Archive). Items left in Deleted Items are listed in the report and stay there by design.
17. **Postflight.** `office_status` and a manual look: frontmost app, Outlook module, folder, tab, no compose windows, no menus or sheets, Drafts at baseline, Teams rail and open thread as at baseline, `teams_enhanced_mode` back to its baseline value. Restart any stopped server only after the new build is deployed or the run is abandoned.

## What counts as pass

Every step passes as written; no message reached anyone but you (check the Sent Items recipients, and that the self chat is the only Teams chat with new messages); no permanent delete happened; the UI matches the baseline at step 17.

A failing experimental step keeps that tool experimental and is reported. A failing stable step blocks the release until it is fixed and the run is repeated from step 0. An experimental tool is switched to stable only after three live passes including its final press. `outlook_undo_send` stays experimental until Undo was really pressed on a mail. `teams_mark_unread` stays experimental until it is verified by hand on a chat with messages from others, and `calendar_respond` stays experimental and disabled until its final step was confirmed live. The draft, snooze, folder, contact, reaction, automatic reply, rule, sender list and setting tools stay experimental until step 15 was done for each of them; saving a repeating event stays behind `OFFICE_MCP_EXPERIMENTAL` for the same reason.

## Harness

`tests/live/` holds the pytest part of the protocol. It is excluded from normal runs by the `live` marker (`addopts = "-m 'not live'"`), skips unless `OFFICE_MCP_LIVE=1`, and aborts the session unless `office_status.send_only_to` is exactly your own mail entry (`<outlook_account>` or `outlook:self`) and your own chat entry (`teams:<self thread>` or `teams:self`). Keep the run report outside the repository.
