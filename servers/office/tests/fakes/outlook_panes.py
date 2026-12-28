from __future__ import annotations

from dataclasses import dataclass, field

from fakes.ax_backend import FakeElement, element

ACTION_UNSUPPORTED = -25206
ALICE = "Alice Example, alice@example.com, Presence Unknown"


@dataclass(frozen=True)
class HeaderSpec:
    subject: str = "Re: Project Atlas budget"
    sender: str = ALICE
    sent: str = "Yesterday at 14:35"
    to: tuple[str, ...] = ("Jane Doe, jane@example.com, Presence Unknown",)
    hidden_to: tuple[str, ...] = ()
    cc: tuple[str, ...] = ()
    body: tuple[str, ...] | None = ("Hi Jane", "Numbers attached.")


@dataclass
class PaneElements:
    pane: FakeElement
    more: FakeElement | None = None
    link: FakeElement | None = None
    buttons: dict[str, FakeElement] = field(default_factory=dict)


def static(value: str) -> FakeElement:
    return element("AXStaticText", AXValue=value)


def person(label: str) -> FakeElement:
    return element("AXButton", AXValue=label)


def recipients_group(identifier: str, label: str, people: tuple[str, ...]) -> FakeElement:
    return element(
        "AXGroup",
        static(label),
        *(person(name) for name in people),
        AXValue=f"{label} {' '.join(people)}",
        AXIdentifier=identifier,
    )


def message_pane(spec: HeaderSpec) -> PaneElements:
    buttons = {
        title: element("AXButton", AXTitle=title, AXHelp=title)
        for title in ("Reply", "Reply all", "Forward")
    }
    recipients = recipients_group("messageHeaderRecipientsContent", "To:", spec.to)
    details = element(
        "AXScrollArea",
        element("AXGroup", person(spec.sender), AXValue=f"From: {spec.sender}"),
        element("AXUnknown", AXTitle=f"Sent on: {spec.sent}", AXValue=spec.sent),
        recipients,
        AXDescription="Message Header Details",
    )
    header = element(
        "AXGroup", static(spec.subject), *buttons.values(), details, AXTitle="Message header"
    )
    pane = element("AXGroup", header)
    if spec.body is not None:
        pane.add(web_area(spec.body))
    found = PaneElements(pane, buttons=buttons)
    if spec.hidden_to or spec.cc:
        hide_recipients(found, details, recipients, spec)
    return found


INVITEES = ("Jane Doe, jane@example.com, Available", "Sam Test, sam@example.com, Away")
MEETING_TIME = "Tuesday, 27 October 2026 at 14:00 - 14:30."
WATCHERS = ("Dan Demo, dan@example.com, Away",)


def invitation_parts(body: tuple[str, ...] = ("Dear all,", "Agenda below.")) -> list[FakeElement]:
    details = element(
        "AXScrollArea",
        element("AXButton", element("AXImage", AXTitle="Alice Example"), AXDescription="Alice"),
        element("AXGroup", person(ALICE), AXValue=f"From: {ALICE}"),
        element("AXStaticText", AXValue="Required:", AXIdentifier="messageHeaderRequiredLabel"),
        element("AXGroup", *(person(name) for name in INVITEES), AXValue=" ".join(INVITEES)),
        element("AXStaticText", AXValue="Optional:", AXIdentifier="messageHeaderOptionalLabel"),
        element(
            "AXGroup",
            *(person(name) for name in WATCHERS),
            element("AXButton", AXTitle="+ 7 more", AXValue="+ 7 more"),
            element("AXLink", AXTitle="\ufffc", AXSubrole="AXTextLink"),
            AXValue=" ".join(WATCHERS),
        ),
        element(
            "AXStaticText",
            AXValue="Monday, 19 October 2026 at 12:21",
            AXIdentifier="messageHeaderTimeStampContent",
        ),
        element("AXUnknown", AXTitle=f"When: {MEETING_TIME}", AXValue=MEETING_TIME),
        element(
            "AXUnknown",
            AXTitle="Location: Microsoft Teams Meeting",
            AXValue="Microsoft Teams Meeting",
        ),
        static("Email organizer"),
        element("AXCheckBox", AXTitle="Email organizer switch", AXValue=1),
        static("RSVP to this event"),
        element("AXScrollArea", element("AXTextArea", AXTitle="Optional message to organizer")),
        *(element("AXButton", AXDescription=answer) for answer in ("Accept", "Decline")),
        AXDescription="Message Header Details",
    )
    return [
        element("AXStaticText", AXValue="RE: Project Atlas review"),
        *(element("AXButton", AXTitle=title) for title in ("Reply", "Reply all", "Forward")),
        element("AXCheckBox", AXDescription="View with a light background", AXValue=1),
        details,
        element("AXScrollArea", AXTitle="Infobar View"),
        element("AXSplitGroup", element("AXGroup", element("AXScrollArea", web_area(body)))),
    ]


def web_area(lines: tuple[str, ...]) -> FakeElement:
    return element(
        "AXWebArea",
        *(element("AXGroup", static(line)) for line in lines),
        AXDescription="Reading Pane",
    )


def hide_recipients(
    found: PaneElements, details: FakeElement, recipients: FakeElement, spec: HeaderSpec
) -> None:
    label = f"+{len(spec.hidden_to) + len(spec.cc)} more, Show Details"
    more = element("AXButton", AXTitle=label, AXValue=label)
    more.action_codes["AXPress"] = ACTION_UNSUPPORTED
    link = element("AXLink")
    recipients.add(more, link)

    def show_details() -> None:
        recipients.remove()
        details.add(
            recipients_group("messageHeaderToContent", "To:", (*spec.to, *spec.hidden_to)),
            recipients_group("messageHeaderCcContent", "Cc:", spec.cc),
            element("AXButton", AXTitle="Hide Details", AXValue="Hide Details"),
        )

    link.actions["AXPress"] = show_details
    found.more, found.link = more, link
