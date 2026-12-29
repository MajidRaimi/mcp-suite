from __future__ import annotations

import re
from dataclasses import dataclass, replace

from office_mcp.features.outlook.listing import clean
from office_mcp.features.outlook.models import Attachment, Email, Person, ThreadMessage
from office_mcp.features.outlook.thread import split_thread, top_text
from office_mcp.shared.node import Node

HEADER_DETAILS = "Message Header Details"
READING_PANE = "Reading Pane"
WEB_AREA = "AXWebArea"
STATIC_TEXT = "AXStaticText"
BUTTON = "AXButton"
FROM_PREFIX = "From:"
FIELD_LABEL = re.compile(r"^(To|Cc|Bcc|Required|Optional|Resources):$", re.IGNORECASE)
HIDDEN_RECIPIENTS = re.compile(r"^\+\s*(\d+)\s+more(?:,\s*Show Details)?$", re.IGNORECASE)
MEETING_TIME_PREFIX = "When:"
TIMESTAMP_ROLES = frozenset({"AXStaticText", "AXUnknown"})
EMAIL = re.compile(r"[\w.+'-]+@[\w-]+(?:\.[\w-]+)+")
NOTE_HINTS = (
    "importance",
    "you don't often get email",
    "this message was sent",
    "you replied",
    "you forwarded",
)
JOIN_TIGHT_BEFORE = (">", ")", ".", ",", ":", ";", "|", "!", "?")
JOIN_TIGHT_AFTER = ("<", "(", "/", "@")
DEFAULT_MAX_BODY = 20000
DEFAULT_MAX_MESSAGES = 20
LEAD_CHARS = 4000
ATTACHMENT_LIST = re.compile(r"^\d+ Attachments?$", re.IGNORECASE)
ATTACHMENT_NAME = "Attachment name"
ATTACHMENT_MENU = "More Options"
POPUP_BUTTON = "AXPopUpButton"
SIZE = re.compile(r"^\d+(?:[.,]\d+)?\s*(?:bytes|B|KB|MB|GB)$", re.IGNORECASE)


@dataclass(frozen=True)
class AttachmentEntry:
    attachment: Attachment
    menu_button: Node | None


def parse_email(
    pane: Node,
    max_body: int = DEFAULT_MAX_BODY,
    max_messages: int = DEFAULT_MAX_MESSAGES,
    body_offset: int = 0,
    message: int | None = None,
) -> Email | None:
    header = pane.find(lambda node: node.description == HEADER_DETAILS)
    if header is None:
        return None
    holder = next((child for child in pane.children if child.find(lambda n: n is header)), pane)
    subject, tags = subject_and_tags(holder, header)
    sender, recipients, hidden, sent, notes = parse_header(header)
    web = pane.find(lambda node: node.role == WEB_AREA and bool(node.children))
    body = body_text(web) if web else ""
    email = Email(
        subject=subject,
        tags=tags,
        sender=sender,
        recipients=recipients,
        hidden_recipients=hidden,
        sent=sent,
        notes=notes,
        body=body,
        truncated=False,
        attachments=tuple(entry.attachment for entry in attachment_entries(pane)),
        lead=body[:LEAD_CHARS],
        body_length=len(body),
    )
    return paged_email(email, body, max_body, max_messages, body_offset, message)


def paged_email(
    email: Email,
    body: str,
    max_body: int = DEFAULT_MAX_BODY,
    max_messages: int = DEFAULT_MAX_MESSAGES,
    body_offset: int = 0,
    message: int | None = None,
) -> Email:
    wanted = max_messages if message is None else message
    thread = thread_messages(email, body, wanted + 1)
    if message is None:
        paged = replace(email, messages=thread[:wanted], more_messages=len(thread) > wanted)
        return body_page(paged, body, body_offset, max_body)
    if len(thread) < message:
        return replace(email, body="", message=message)
    chosen = replace(
        email,
        message=message,
        messages=(thread[message - 1],),
        more_messages=len(thread) > message,
    )
    return body_page(chosen, chosen.messages[0].body, body_offset, max_body)


def body_page(email: Email, text: str, offset: int, size: int) -> Email:
    return replace(
        email,
        body=text[offset : offset + size],
        body_offset=offset,
        text_length=len(text),
        truncated=len(text) > offset + size,
    )


def thread_messages(email: Email, body: str, limit: int) -> tuple[ThreadMessage, ...]:
    if limit <= 0:
        return ()
    newest = ThreadMessage(
        sender=person_text(email.sender),
        sent=email.sent,
        to=people_text(email.recipients.get("to", [])),
        cc=people_text(email.recipients.get("cc", [])),
        subject=email.subject,
        body=top_text(body),
    )
    return (newest, *split_thread(body, limit - 1))


def person_text(person: Person | None) -> str:
    if person is None:
        return ""
    if person.email and person.name != person.email:
        return f"{person.name} <{person.email}>"
    return person.name or person.email


def people_text(people: list[Person]) -> str:
    return "; ".join(person_text(person) for person in people)


def attachment_entries(pane: Node) -> list[AttachmentEntry]:
    lists = [
        node
        for node in pane.walk()
        if node.role == "AXList" and ATTACHMENT_LIST.match(clean(node.description))
    ]
    entries: list[AttachmentEntry] = []
    for holder in lists:
        for group in holder.walk():
            entry = attachment_entry(group)
            if entry is not None and entry not in entries:
                entries.append(entry)
    return entries


def attachment_entry(group: Node) -> AttachmentEntry | None:
    if group.role != "AXGroup":
        return None
    name_node = next(
        (child for child in group.children if child.description == ATTACHMENT_NAME), None
    )
    if name_node is None or not clean(name_node.value):
        return None
    size = next(
        (
            clean(child.value)
            for child in group.children
            if child.role == STATIC_TEXT and SIZE.match(clean(child.value))
        ),
        "",
    )
    menu = next(
        (
            child
            for child in group.children
            if child.role == POPUP_BUTTON and child.label() == ATTACHMENT_MENU
        ),
        None,
    )
    return AttachmentEntry(Attachment(name=clean(name_node.value), size=size), menu)


def subject_and_tags(pane: Node, header: Node) -> tuple[str, tuple[str, ...]]:
    texts: list[str] = []
    for node in pane.children:
        if node is header or node.role == BUTTON:
            continue
        if node.find(lambda child: child is header) is not None:
            continue
        value = clean(node.value or node.title)
        if value and node.role in (STATIC_TEXT, "AXUnknown", "", "AXGroup"):
            texts.append(value)
        texts.extend(
            clean(child.value)
            for child in node.children
            if child.value and child.role != BUTTON and clean(child.value) not in texts
        )
    if not texts:
        return "", ()
    return texts[0], tuple(dict.fromkeys(texts[1:]))


def parse_header(
    header: Node,
) -> tuple[Person | None, dict[str, list[Person]], dict[str, int], str, tuple[str, ...]]:
    sender: Person | None = None
    recipients: dict[str, list[Person]] = {}
    hidden: dict[str, int] = {}
    sent = ""
    notes: list[str] = []
    field = "to"
    for node in header.walk():
        value = clean(node.value or (node.title if node.role == BUTTON else ""))
        if not value or node is header:
            continue
        label = FIELD_LABEL.match(value)
        if label:
            field = label[1].casefold()
        elif value.startswith(FROM_PREFIX) and node.role != BUTTON:
            sender = parse_person(value.removeprefix(FROM_PREFIX))
        elif node.role == BUTTON and sender is not None and EMAIL.search(value):
            person = parse_person(value)
            if person and person != sender and person not in recipients.get(field, []):
                recipients.setdefault(field, []).append(person)
        elif node.role == BUTTON and (more := HIDDEN_RECIPIENTS.match(value)):
            hidden[field] = int(more[1])
        elif node.role == STATIC_TEXT and any(hint in value.casefold() for hint in NOTE_HINTS):
            notes.append(value)
        elif node.role in TIMESTAMP_ROLES and not sent and is_sent_time(node, value):
            sent = value
    return sender, recipients, hidden, sent, tuple(notes)


def parse_person(text: str) -> Person | None:
    parts = [clean(part) for part in text.split(",")]
    found = next((index for index, part in enumerate(parts) if EMAIL.fullmatch(part)), None)
    email = parts[found] if found is not None else ""
    before = parts[:1] if found is None else parts[:found]
    name = ", ".join(part for part in before if part)
    if not name and not email:
        return None
    return Person(name=name or email, email=email)


def is_sent_time(node: Node, value: str) -> bool:
    return looks_like_date(value) and not clean(node.title).startswith(MEETING_TIME_PREFIX)


def looks_like_date(value: str) -> bool:
    lowered = value.casefold()
    return bool(re.search(r"\d{1,2}:\d{2}", value)) and (
        " at " in lowered or "/" in value or "am" in lowered or "pm" in lowered
    )


def body_text(web: Node) -> str:
    pieces = [clean(node.value) for node in web.walk() if node.role == STATIC_TEXT]
    text = ""
    for piece in pieces:
        if not piece:
            continue
        if not text:
            text = piece
        elif piece.startswith(JOIN_TIGHT_BEFORE) or text.endswith(JOIN_TIGHT_AFTER):
            text += piece
        else:
            text += "\n" + piece
    return text
