from __future__ import annotations

from office_mcp.features.outlook.compose.descriptions import (
    ADDRESS_NOTE,
    DRAFT_IN_THREAD_NOTE,
    SIGNATURE_NOTE,
    join,
    rules_tail,
)
from office_mcp.shared.owner import Owner
from office_mcp.shared.phrases import FOREGROUND_NOTE, NO_RETRY_NOTE, OUTLOOK_UNAVAILABLE

KEY_CHANGES = (
    "Opening or saving a draft can change its key, so always use the key from the latest result or "
    'list Drafts again with outlook_conversations(folder="Drafts").'
)


def outlook_draft_save(owner: Owner, rules: str) -> str:
    return join(
        f"Write a mail in {owner.possessive} Outlook and keep it in Drafts. Nothing is sent.",
        "`kind` is `new`, `reply`, `reply_all`, `forward` or `edit`. `ref` is the key of the mail "
        "to answer or forward, or for `edit` the key of the draft. `new` needs `to` or `subject`. "
        "`reply` and `forward` take their subject from Outlook, and a reply its recipients. For "
        "`edit` give only the fields to change: a list replaces that recipient field, `body` "
        "replaces your own text above the signature, `attachments` adds files.",
        DRAFT_IN_THREAD_NOTE,
        ADDRESS_NOTE,
        "Returns `status` `saved`, the `key`, `replaces` (the old key, now void), the recipients, "
        "`subject` and `attachments` as Outlook shows them. A draft that existed before is never "
        "discarded, also not after an error. An edit is refused when another draft has the same "
        "subject and start of text.",
        KEY_CHANGES,
        SIGNATURE_NOTE,
        FOREGROUND_NOTE,
        OUTLOOK_UNAVAILABLE.strip(),
        rules_tail(rules),
    )


def outlook_draft_send(owner: Owner, rules: str) -> str:
    return join(
        f"Send a draft from {owner.possessive} Drafts folder.",
        "Repeat who it goes to and what it is: `to`, `cc`, `bcc`, `subject` and the names of all "
        "`attachments`. The draft is opened and compared, and nothing is sent when anything "
        "differs; the error then shows the real values. The text is checked against the same "
        "writing rules as outlook_send.",
        "`send_at` schedules it for today or tomorrow. `dry_run=true` opens and checks the draft "
        "and returns its current key in `message_ref`. A refused draft stays in Drafts. Text below "
        "the signature is refused.",
        KEY_CHANGES,
        SIGNATURE_NOTE,
        NO_RETRY_NOTE,
        FOREGROUND_NOTE,
        OUTLOOK_UNAVAILABLE.strip(),
        rules_tail(rules),
    )
