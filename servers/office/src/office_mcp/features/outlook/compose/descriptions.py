from __future__ import annotations

from office_mcp.shared.owner import Owner
from office_mcp.shared.phrases import (
    FOREGROUND_NOTE,
    KEYS_ONLY_NOTE,
    NO_RETRY_NOTE,
    OUTLOOK_UNAVAILABLE,
)

CHECK_FIRST = "Call office_check_text first when unsure."
RESULT_NOTE = (
    "Returns `status`: `sent` (found in Sent Items), `submitted` (waiting in the Outbox), "
    "`not_sent` (Send was pressed, but the mail stayed in Drafts as a new draft), `unconfirmed` "
    "(Send was pressed but it is not known where the mail went; a copy in Drafts alone does not "
    "prove it was not sent) or `dry_run`, plus "
    "`text_sent` (the exact text after persona fixes such as an appended closing) and "
    "`persona` (version, fixes, warnings). `dry_run=true` runs every check, the sensitivity "
    "label included, and returns the final text without writing that mail. It opens one empty mail "
    "to look at the signature and discards it."
)
SAFETY_NOTE = (
    "Before anything opens, the addresses, the persona rules and the recipient allowlist are "
    "checked; the same mail twice within two minutes, or one already in Sent Items from the "
    "last ten minutes, or the same mail still waiting in Drafts for its send time, is refused "
    "unless `allow_duplicate=true` (this also holds after "
    "`not_sent`). Recipients, subject and text "
    "are read back from the compose window before the single Send press; on any mismatch the "
    "unsent draft is discarded (a copy lands in Deleted Items) and nothing is sent."
)
SENSITIVITY_NOTE = (
    "`sensitivity` picks a label from Outlook's Sensitivity menu before Send, given as the "
    'menu path such as ["General"] or ["Confidential", "Internal"]; the compose must show '
    "that label or nothing is sent. Without it, the configured default label is used only when "
    "every recipient has the owner's own mail domain; with any outside recipient, or without a "
    "default, the send is refused and the error lists the labels Outlook offers. Then ask which "
    "label fits, never guess. A reply or forward keeps the label of the original mail unless "
    "`sensitivity` is given, and is refused when that label cannot be matched. "
    "The result names the label in `sensitivity` and where it came from in "
    "`sensitivity_source` (`explicit`, `default` or `kept`)."
)
ADDRESS_NOTE = (
    "Recipients must be full email addresses (find them with outlook_people); names are "
    "refused. Plain text only; newlines are kept."
)

SIGNATURE_NOTE = (
    "The formal signature card comes from an add-in. When a note starts with `WARNING: the formal "
    "signature card is missing`, tell the owner that the mail carries Outlook's own signature and "
    "that Outlook needs a restart; `dry_run=true` reports this before anything is sent."
)
DRAFT_IN_THREAD_NOTE = (
    "Refused while the newest item of the conversation is a saved draft: send or delete that draft "
    "first."
)
OPTIONS_NOTE = (
    "Optional: `attachments` takes up to 10 plain file names from the upload folder "
    "OFFICE_MCP_UPLOAD_DIR (20 MB each, 25 MB together; off until that folder is set). "
    "`importance` is `high` or `low`. `receipts` asks for `delivery` and `read` receipts. "
    "`protection` is `encrypt_only` or `do_not_forward`. `signature` picks one of Outlook's own "
    "signatures by its exact name in place of the usual card. `send_at` is a local ISO time from 5 "
    "minutes ahead until the end of tomorrow: the mail then waits in Drafts with `status` "
    "`scheduled`, `scheduled_for` and a key in `message_ref`, and outlook_undo_send with that key "
    "takes it back. Each part is read back from the mail before Send, and nothing is sent when one "
    "does not show."
)


def outlook_send(owner: Owner, rules: str) -> str:
    return join(
        f"Send a new email from {owner.possessive} Outlook right away. To write it "
        "without sending, use outlook_draft_save.",
        ADDRESS_NOTE,
        "`to` takes 1 to 20 addresses, `cc` and `bcc` up to 20 each; `subject` 1 to 255 "
        "characters; `body` 1 to 20000 characters.",
        SAFETY_NOTE,
        SENSITIVITY_NOTE,
        OPTIONS_NOTE,
        SIGNATURE_NOTE,
        RESULT_NOTE,
        NO_RETRY_NOTE,
        FOREGROUND_NOTE,
        OUTLOOK_UNAVAILABLE.strip(),
        rules_tail(rules),
    )


def outlook_reply(owner: Owner, rules: str) -> str:
    return join(
        f"Reply as {owner.label} to the latest message of a conversation and send it right away.",
        KEYS_ONLY_NOTE,
        "Reply goes to the sender; `reply_all=true` also goes to everyone on the message "
        f"except {owner.label}. `cc` and `bcc` add more addresses. The other side's latest "
        "message sets the expected language; `allow_language_mismatch=true` overrides that "
        "check.",
        ADDRESS_NOTE,
        SAFETY_NOTE,
        SENSITIVITY_NOTE,
        OPTIONS_NOTE,
        SIGNATURE_NOTE,
        RESULT_NOTE,
        "Also returns `in_reply_to` and the `recipients` the reply went to.",
        DRAFT_IN_THREAD_NOTE,
        "Selecting the conversation marks it read.",
        NO_RETRY_NOTE,
        FOREGROUND_NOTE,
        OUTLOOK_UNAVAILABLE.strip(),
        rules_tail(rules),
    )


def outlook_forward(owner: Owner, rules: str) -> str:
    return join(
        f"Forward the latest message of a conversation from {owner.possessive} Outlook and "
        "send it right away.",
        KEYS_ONLY_NOTE,
        "`to` takes 1 to 20 addresses; `body` is an optional note above the forwarded "
        "message and is checked against the persona when not empty. `as_attachment=true` attaches "
        "the mail as a file in place of quoting it.",
        ADDRESS_NOTE,
        SAFETY_NOTE,
        SENSITIVITY_NOTE,
        OPTIONS_NOTE,
        SIGNATURE_NOTE,
        RESULT_NOTE,
        "Also returns `forwarded` with the key and subject.",
        DRAFT_IN_THREAD_NOTE,
        "Selecting the conversation marks it read.",
        NO_RETRY_NOTE,
        FOREGROUND_NOTE,
        OUTLOOK_UNAVAILABLE.strip(),
        rules_tail(rules),
    )


def outlook_undo_send(owner: Owner) -> str:
    return join(
        "Take back the last mail this server sent, using Outlook's Undo Send, when it was "
        "sent less than 30 seconds ago and Outlook still offers it. Outlook offers it only while "
        "its own undo delay runs: with a delay of 0 seconds it never does. office_status shows the "
        "delay in `outlook_undo_delay_seconds` once outlook_settings has read it.",
        "The reopened draft is checked against the subject that was sent and then discarded "
        "(a copy lands in Deleted Items).",
        "With `ref`, the key of a mail that waits in Drafts for its `send_at` time, it cancels "
        "that sending: the mail stays in Drafts, unscheduled, and `status` is `cancelled` with "
        "the new `key`. An ordinary draft is refused, and so is a mail that cannot be told apart "
        "from another one in Drafts.",
        "Without `ref` it returns `ok`, `undone_subject`, `detail` and `focus_restored`; fails "
        f"without doing anything when there is nothing to undo. Use it only when {owner.label} "
        "asks to stop a mail that was just sent.",
        FOREGROUND_NOTE,
    )


def rules_tail(rules: str) -> str:
    text = rules.strip()
    return text if text.endswith(CHECK_FIRST) else f"{text} {CHECK_FIRST}".strip()


def join(*parts: str) -> str:
    return " ".join(part.strip() for part in parts if part.strip())
