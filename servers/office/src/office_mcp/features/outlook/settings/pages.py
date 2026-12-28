from __future__ import annotations

from dataclasses import dataclass
from enum import StrEnum


class Page(StrEnum):
    AUTOMATIC_REPLIES = "Automatic Replies"
    RULES = "Rules"
    CATEGORIES = "Categories"
    JUNK = "Junk"
    SIGNATURES = "Signatures"
    NOTIFICATIONS = "Notifications & Sounds"
    READING = "Reading"
    COMPOSING = "Composing"
    VIEWING = "Viewing"
    WORK_SCHEDULE = "Work Schedule"
    SYNC = "Sync"
    STORAGE = "Storage"


class Section(StrEnum):
    AUTOMATIC_REPLIES = "automatic_replies"
    RULES = "rules"
    CATEGORIES = "categories"
    JUNK = "junk"
    SIGNATURES = "signatures"
    NOTIFICATIONS = "notifications"
    READING = "reading"
    COMPOSING = "composing"
    VIEWING = "viewing"
    WORK_SCHEDULE = "work_schedule"
    SYNC = "sync"
    STORAGE = "storage"

    @property
    def page(self) -> Page:
        return Page[self.name]


SETTINGS_MENU = ("Outlook", "Settings\u2026")
DIRECT_MENUS = {
    Page.AUTOMATIC_REPLIES: ("Tools", "Automatic Replies..."),
    Page.RULES: ("Tools", "Rules..."),
    Page.JUNK: ("Tools", "Junk Email Preferences"),
    Page.STORAGE: ("Tools", "Manage Storage"),
}


class Kind(StrEnum):
    SWITCH = "switch"
    CHOICE = "choice"
    NAMED_CHOICE = "named_choice"
    PICKED = "picked"
    STEPPER = "stepper"


@dataclass(frozen=True)
class Control:
    label: str
    kind: Kind = Kind.SWITCH
    options: tuple[str, ...] = ()
    many: bool = False
    turn: int = 0
    shown_as: str = ""

    @property
    def name(self) -> str:
        return self.shown_as or self.label.rstrip(":")


def switches(*labels: str) -> tuple[Control, ...]:
    return tuple(Control(label) for label in labels)


def choices(*labels: str) -> tuple[Control, ...]:
    return tuple(Control(label, Kind.CHOICE) for label in labels)


SEND_REPLIES = "Send Automatic Replies"
NEW_SIGNATURE = "For new messages"
REPLY_SIGNATURE = "For replies or forwards"
UNDO_DELAY = "Undo send delay in seconds"
REMINDER_TIME = "Default reminder time"
NEW_MESSAGE_ALERT = "Display new message alert on desktop"
NEW_MESSAGE_SOUND = "New Message"
WEEK_DAYS = ("Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday")

CONTROLS: dict[Page, tuple[Control, ...]] = {
    Page.SIGNATURES: choices(NEW_SIGNATURE, REPLY_SIGNATURE),
    Page.NOTIFICATIONS: (
        *switches(NEW_MESSAGE_ALERT),
        Control(NEW_MESSAGE_ALERT, Kind.CHOICE, shown_as="Desktop alert shows"),
        *switches("Bounce Outlook icon on desktop"),
        *choices("Unread count"),
        *switches("Include delegate inboxes", "Show reminders"),
        *choices("Reminder style"),
        *switches(
            NEW_MESSAGE_SOUND,
            "Message sent",
            "No new messages",
            "Welcome",
            "Reminder",
            "Mailbox sync error",
        ),
    ),
    Page.READING: (
        *switches(
            "Group message list by conversation",
            "Automatically expand a conversation when selected",
        ),
        *choices("Sort messages by"),
        Control("Layout", Kind.PICKED, ("On the right", "On the bottom", "Hide")),
        *switches("Sort Messages into Focused and Other"),
        *choices("Mark mail as read:", "Download external images"),
        *switches("Open files in Microsoft 365 apps for Mac whenever possible"),
        *choices("Preview font for messages"),
    ),
    Page.COMPOSING: (
        Control("Default font", Kind.CHOICE, shown_as="Default font for new messages"),
        *switches("Show CC field by default", "Show BCC field by default"),
        *choices("Automatically add yourself to all sent messages"),
        *switches("Open new messages and replies in a separate window"),
        Control("Wait to send messages for", Kind.STEPPER, shown_as=UNDO_DELAY),
        Control("Default font", Kind.CHOICE, turn=1, shown_as="Default font for replies"),
        *switches(
            "Indent each line of the original message",
            "Use the format of the original message",
            "Only reply to selected text",
            "Close the original message window after sending",
        ),
        *choices("Attribution of original message"),
    ),
    Page.VIEWING: (
        *switches("Default reminder"),
        *choices(REMINDER_TIME, "Time Scale"),
        *switches(
            "Show week numbers",
            "Always create events in a new window",
            "Add online meetings to all events",
            "Shorten duration for all events",
            "Show declined events on your calendar - you will show as being free",
            "Delete invitations from Inbox after responding",
            "Automatically decline invitations that conflict with existing events",
        ),
    ),
    Page.WORK_SCHEDULE: (
        Control("Work week", Kind.PICKED, WEEK_DAYS, many=True),
        *choices("First day of week"),
        *switches("Allow attendees to propose another time for meetings"),
    ),
    Page.SYNC: (
        Control("Days of mail to sync", Kind.NAMED_CHOICE),
        *switches("Include file attachments:"),
    ),
}
