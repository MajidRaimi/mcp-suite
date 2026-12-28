from __future__ import annotations

from collections.abc import Callable, Sequence
from contextlib import suppress

from office_mcp.features.outlook.compose.activation import activate
from office_mcp.features.outlook.compose.blank import is_blank_mail
from office_mcp.features.outlook.compose.gateway import (
    AlertSheet,
    ComposeSurface,
    RecipientField,
    RecipientRead,
    RecipientToken,
    ReplyKind,
    ShownMail,
)
from office_mcp.features.outlook.compose.labels import LabelError
from office_mcp.features.outlook.compose.matching import (
    candidates,
    clock_of,
    is_only_candidate,
    names_mail_by_time,
    node_fit,
    spoken_words,
)
from office_mcp.features.outlook.compose.people_fit import Fit
from office_mcp.features.outlook.compose.recipients import is_blank, parse_token, pending_text
from office_mcp.features.outlook.compose.sensitivity import (
    LabelPath,
    require_label,
    show_label,
    shows_label,
)
from office_mcp.features.outlook.compose.surface import SurfaceFinder
from office_mcp.features.outlook.compose.verify import safe_alert_button
from office_mcp.features.outlook.conversation import THREAD_BUSY, LatestMessage
from office_mcp.features.outlook.gateway import OutlookGateway
from office_mcp.features.outlook.keyboard import make_main
from office_mcp.features.outlook.models import Email
from office_mcp.features.outlook.reading import parse_email
from office_mcp.features.outlook.window import OutlookWindow, classify_window
from office_mcp.shared.ax import MENU_OPEN_CODES, AxApp, as_sequence
from office_mcp.shared.errors import (
    AxActionError,
    ComposeBusyError,
    ComposeError,
    ElementNotFoundError,
    OfficeError,
    UiTimeoutError,
)
from office_mcp.shared.events import Key, Modifier, Shortcut
from office_mcp.shared.menus import MenuBar, PopupMenus
from office_mcp.shared.node import Node
from office_mcp.shared.recipients import normalize_email
from office_mcp.shared.text import normalize
from office_mcp.shared.text_input import TextWriter
from office_mcp.shared.waiting import Waiter
from office_mcp.shared.windows import WindowLocator

NEW_MAIL = ("File", "New", "Mail")
NEW_MAIL_SHORTCUT = Shortcut(Key.N, Modifier.COMMAND)
UNDO_SEND = ("Edit", "Undo Send")
SAVE = ("File", "Save")
FORWARD_AS_ATTACHMENT = ("Message", "Forward as Attachment")
DRAFT_MENU = "Draft"
SENSITIVITY_MENU = (DRAFT_MENU, "Sensitivity")
OPEN_TIMEOUT = 8.0
DRAFT_TIMEOUT = 12.0
SHOW_TIMEOUT = 10.0
EMPTY_PANE_TIMEOUT = 1.0
STEADY_LOOKS = 3
TOKEN_TIMEOUT = 5.0
FIELD_TIMEOUT = 3.0
ALERT_TIMEOUT = 3.0
CLOSE_TIMEOUT = 8.0
LABEL_TIMEOUT = 4.0
LABEL_SETTLE = 0.6
MENU_TIMEOUT = 2.0
LEFTOVER_TIMEOUT = 3.0
NO_SENSITIVITY = "the compose has no Sensitivity button, so no label can be set"
DISCARD = "Discard"
INLINE_BUSY = "a draft is already open in Outlook's reading pane; finish or discard it first"
WINDOW_BUSY = (
    "a mail window that is not a blank new mail opened in Outlook, so it was left alone and "
    "nothing was written; finish or close it first"
)
NOT_THE_ROW = "Outlook did not show the mail of the chosen row"
UNPROVEN_ROW = (
    "Outlook did not prove that it shows the chosen row: another mail in the list has the same "
    "subject and text, and the recipients do not prove which one is on screen, so nothing was done"
)
NO_DRAFT = "Outlook did not open the draft for writing, so nothing was changed"
TOKEN_SEPARATOR = ";"
COMMIT_TOKEN = Shortcut(Key.TAB)
MAIL_WINDOW_BEHIND = (
    "another Outlook window keeps the menus, so nothing was forwarded; close it or try again"
)


class AxCompose:
    def __init__(
        self,
        app: AxApp,
        windows: WindowLocator,
        menus: MenuBar,
        popups: PopupMenus,
        text: TextWriter,
        outlook: OutlookGateway,
        waiter: Waiter,
    ) -> None:
        self._app = app
        self._windows = windows
        self._menus = menus
        self._popups = popups
        self._text = text
        self._outlook = outlook
        self._waiter = waiter
        self._finder = SurfaceFinder(app)
        self._left_open: ComposeSurface | None = None
        self._pane_was_empty = False

    def surfaces(self) -> list[ComposeSurface]:
        found = [
            self._finder.window_surface(probe.handle)
            for probe in self._windows.probes()
            if classify_window(probe) is OutlookWindow.COMPOSE
        ]
        inline = self._inline()
        return [*found, inline] if inline is not None else found

    def stray_surfaces(self, before: Sequence[ComposeSurface]) -> list[ComposeSurface]:
        return [surface for surface in self.surfaces() if not self._known(surface, before)]

    def open_new(self) -> ComposeSurface:
        self._leave_remembered_draft()
        self._deselect_all()
        before = self.surfaces()
        self._menus.press(NEW_MAIL, NEW_MAIL_SHORTCUT)
        opened = self._waiter.until(self._new_mail_since(before), OPEN_TIMEOUT)
        if opened is not None:
            return opened
        strays = self.stray_surfaces(before)
        if strays:
            inline = any(surface.inline for surface in strays)
            raise ComposeBusyError(INLINE_BUSY if inline else WINDOW_BUSY)
        raise UiTimeoutError("Outlook did not open a new mail in time")

    def _new_mail_since(
        self, before: Sequence[ComposeSurface]
    ) -> Callable[[], ComposeSurface | None]:
        seen: list[ComposeSurface] = []

        def look() -> ComposeSurface | None:
            strays = self.stray_surfaces(before)
            blank = next((surface for surface in strays if self._is_new_mail(surface)), None)
            if blank is None or (seen and not self._same_surface(seen[-1], blank)):
                seen.clear()
            if blank is not None:
                seen.append(blank)
            return blank if len(seen) >= STEADY_LOOKS else None

        return look

    def _is_new_mail(self, surface: ComposeSurface) -> bool:
        if surface.inline and self._outlook.selected_rows():
            return False
        return is_blank_mail(self, surface)

    def open_reply(self, row: Node, kind: ReplyKind, original: LatestMessage) -> ComposeSurface:
        self._leave_remembered_draft()
        before = self.surfaces()
        self._outlook.select(row)
        button = self._waiter.require(
            lambda: self._answer_button(kind, original),
            lambda: ElementNotFoundError(
                f"the reading pane did not show the message that was read before together with "
                f"its {kind.value!r} button, so no {kind.value} was opened; read it again"
            ),
            OPEN_TIMEOUT,
        )
        self._outlook.press_button(button)
        return self._waiter.require(
            lambda: next(iter(self.stray_surfaces(before)), None),
            lambda: UiTimeoutError(f"Outlook did not open the {kind.value} compose in time"),
            OPEN_TIMEOUT,
        )

    def open_as_attachment(self, row: Node, original: LatestMessage) -> ComposeSurface:
        self._leave_remembered_draft()
        before = self.surfaces()
        self._outlook.select(row)
        self._waiter.require(
            lambda: self._answer_button(ReplyKind.FORWARD, original),
            lambda: ElementNotFoundError(
                "the reading pane did not show the message that was read before, so nothing was "
                "forwarded; read it again"
            ),
            OPEN_TIMEOUT,
        )
        make_main(self._app, self._outlook.main_probe().handle, MAIL_WINDOW_BEHIND)
        self._menus.press(FORWARD_AS_ATTACHMENT)
        return self._waiter.require(
            lambda: next(iter(self.stray_surfaces(before)), None),
            lambda: UiTimeoutError("Outlook did not open the forward with the mail attached"),
            OPEN_TIMEOUT,
        )

    def show_row(self, row: Node) -> None:
        def twice() -> bool | None:
            if not self.shows_row(row):
                return None
            self._waiter.sleep(self._waiter.poll)
            return self.shows_row(row) or None

        if self._select_until(row, lambda: self._waiter.until(twice, SHOW_TIMEOUT)) is None:
            raise ElementNotFoundError(self._row_failure(row, NOT_THE_ROW))

    def shows_row(self, row: Node) -> bool:
        return self._shows_mail(row) or self._shows_draft(row) is not None

    def _row_failure(self, row: Node, plain: str) -> str:
        surface = self._inline()
        if surface is None:
            shown = self.shown_mail()
        else:
            shown = self._written_mail(surface) if self.is_loaded(surface) else None
        unproven = shown is not None and node_fit(row, shown) is not Fit.OTHER
        return UNPROVEN_ROW if unproven else plain

    def shown_mail(self) -> ShownMail | None:
        if self._inline() is not None:
            return None
        shown = self._shown_mail(with_body=True)
        return ShownMail(shown.subject, shown.body, recipients_of(shown)) if shown else None

    def shown_clock(self) -> str:
        shown = self._shown_mail(with_body=False)
        return clock_of(shown.sent) if shown is not None else ""

    def open_draft(self, row: Node) -> ComposeSurface:
        opened = self._select_until(row, lambda: self._opened_draft(row))
        if opened is None:
            raise ComposeError(self._row_failure(row, NO_DRAFT))
        return opened

    def _select_until[T](self, row: Node, look: Callable[[], T | None]) -> T | None:
        self._empty_pane()
        self._select_fresh(row)
        shown = look()
        if shown is None:
            self._deselect_all()
            self._select_fresh(row)
            shown = look()
        return shown

    def _select_fresh(self, row: Node) -> None:
        try:
            self._outlook.select(row)
        except AxActionError:
            same = [
                node for node in self._outlook.message_rows() if node.description == row.description
            ]
            if len(same) != 1:
                raise
            self._outlook.select(same[0])

    def _empty_pane(self) -> None:
        self._deselect_all()
        empty = self._waiter.until(
            lambda: self._inline() is None and self._shown_mail(with_body=False) is None,
            EMPTY_PANE_TIMEOUT,
        )
        self._pane_was_empty = empty is not None
        self._left_open = self._inline()

    def _opened_draft(self, row: Node) -> ComposeSurface | None:
        seen: list[ComposeSurface] = []

        def steady() -> ComposeSurface | None:
            shown = self._shows_draft(row)
            if shown is None:
                seen.clear()
                return None
            same = bool(seen) and self._same_surface(seen[-1], shown)
            seen.append(shown)
            return shown if same else None

        return self._waiter.until(steady, DRAFT_TIMEOUT)

    def _shows_draft(self, row: Node) -> ComposeSurface | None:
        surface = self._inline()
        if surface is None or not self.is_loaded(surface):
            return None
        kept = self._left_open is not None and self._same_surface(surface, self._left_open)
        shown = self._written_mail(surface)
        if kept and len(candidates(self._outlook.message_rows(), shown)) > 1:
            return None
        return surface if self._is_mail_of(row, shown) else None

    def _written_mail(self, surface: ComposeSurface) -> ShownMail:
        people = self.recipients(surface, RecipientField.TO).tokens
        return ShownMail(self.subject(surface), self.body(surface), people)

    def _is_mail_of(self, row: Node, shown: ShownMail) -> bool:
        fit = node_fit(row, shown)
        if fit is not Fit.UNPROVEN or self._pane_was_empty:
            return fit is not Fit.OTHER
        return is_only_candidate(row, self._outlook.message_rows(), shown)

    def _shows_mail(self, row: Node) -> bool:
        if self._inline() is not None:
            return False
        shown = self._shown_mail(with_body=True)
        if shown is None:
            return False
        people = recipients_of(shown)
        if not spoken_words(shown.body):
            rows = self._outlook.message_rows()
            return names_mail_by_time(row, rows, shown.subject, clock_of(shown.sent), people)
        return self._is_mail_of(row, ShownMail(shown.subject, shown.body, people))

    def _shown_mail(self, with_body: bool) -> Email | None:
        pane = self._outlook.reading_pane(with_body=with_body)
        return parse_email(pane) if pane is not None else None

    def is_loaded(self, surface: ComposeSurface) -> bool:
        try:
            self._finder.body_area(surface)
            self._finder.subject_field(surface)
        except ElementNotFoundError:
            return False
        return self._finder.recipient_field(surface, RecipientField.TO) is not None

    def leave(self, surface: ComposeSurface) -> bool:
        if not self.is_open(surface):
            return True
        if surface.inline:
            self._deselect_all()
        else:
            self._close_window(surface.window)
        closed = self._waiter.until(lambda: not self.is_open(surface), LEFTOVER_TIMEOUT)
        return closed is not None

    def _close_window(self, window: object) -> None:
        button = self._app.attribute(window, "AXCloseButton")
        if button is None:
            raise ElementNotFoundError("the mail window has no close button")
        self._app.perform(button, "AXPress", "Close", tolerate=MENU_OPEN_CODES)

    def save(self, surface: ComposeSurface) -> None:
        self._raise(surface)
        activate(self._app, self._finder, surface)
        self._menus.press(SAVE)

    def _leave_remembered_draft(self) -> None:
        if self._inline() is None:
            return
        self._deselect_all()
        self._waiter.require(
            lambda: self._inline() is None,
            lambda: ComposeBusyError(INLINE_BUSY),
            LEFTOVER_TIMEOUT,
        )

    def _deselect_all(self) -> None:
        for node in self._outlook.selected_rows():
            self._outlook.deselect(node)

    def _answer_button(self, kind: ReplyKind, original: LatestMessage) -> Node | None:
        button = self._pane_button(kind, original)
        if button is None and self._inline() is not None:
            raise ComposeBusyError(THREAD_BUSY)
        return button

    def dismiss_popovers(self) -> int:
        return self._outlook.dismiss_known_popovers()

    def body(self, surface: ComposeSurface) -> str:
        return self._text.read(self._finder.body_area(surface))

    def insert_body(self, surface: ComposeSurface, text: str) -> None:
        area = self._finder.body_area(surface)
        self._text.focus(area)
        self._app.set_attribute(area, "AXSelectedTextRange", self._app.text_range(0, 0))
        self._text.paste(area, text)

    def replace_text(self, surface: ComposeSurface, old: str, new: str) -> None:
        area = self._finder.body_area(surface)
        if not self._text.read(area).startswith(old):
            raise ComposeError("the text of the draft changed while it was open; nothing was typed")
        self._text.focus(area)
        self._app.set_attribute(
            area, "AXSelectedTextRange", self._app.text_range(0, utf16_length(old))
        )
        self._text.paste(area, new)

    def subject(self, surface: ComposeSurface) -> str:
        return self._app.text(self._finder.subject_field(surface), "AXValue")

    def sender(self, surface: ComposeSurface) -> str:
        return self._finder.account(surface).rsplit(" (", maxsplit=1)[0].strip()

    def set_subject(self, surface: ComposeSurface, text: str) -> None:
        field = self._finder.subject_field(surface)
        self._text.focus(field)
        old = self._text.read(field)
        self._app.set_attribute(
            field, "AXSelectedTextRange", self._app.text_range(0, utf16_length(old))
        )
        self._app.set_attribute(field, "AXSelectedText", text)

    def add_recipient(self, surface: ComposeSurface, field: RecipientField, address: str) -> None:
        element = self._field(surface, field)
        self._text.write(element, f"{address}{TOKEN_SEPARATOR}")
        self._text.press_in(element, COMMIT_TOKEN)
        wanted = normalize_email(address)
        self._waiter.until(
            lambda: any(token.address == wanted for token in self._read(element).tokens),
            TOKEN_TIMEOUT,
        )

    def clear_recipients(self, surface: ComposeSurface, field: RecipientField) -> None:
        element = self._finder.recipient_field(surface, field)
        if element is None:
            return
        self._text.set_value(element, "")
        self._waiter.require(
            lambda: is_blank(self.recipients(surface, field)),
            lambda: ComposeError(f"the {field.value} field of the draft could not be emptied"),
            FIELD_TIMEOUT,
        )

    def recipients(self, surface: ComposeSurface, field: RecipientField) -> RecipientRead:
        element = self._finder.recipient_field(surface, field)
        if element is None:
            return RecipientRead(tokens=(), pending="")
        return self._read(element)

    def set_sensitivity(self, surface: ComposeSurface, path: LabelPath) -> None:
        button = self._finder.sensitivity_button(surface.handle)
        if button is None:
            raise ElementNotFoundError(NO_SENSITIVITY)
        before = self.alerts(surface.window)
        menu = self._popups.open(button, "AXPress")
        try:
            self._popups.choose(menu, path)
        except OfficeError:
            with suppress(OfficeError):
                self._popups.close(menu)
            raise
        self._waiter.until(
            lambda: (
                self.new_alert(surface.window, before) is not None
                or any(shows_label(text, path) for text in self.shown_texts(surface))
            ),
            LABEL_TIMEOUT,
        )
        alert = self._waiter.until(lambda: self.new_alert(surface.window, before), LABEL_SETTLE)
        if alert is not None:
            self._close_alert(surface.window, alert)
            raise LabelError(
                f"Outlook did not simply accept the label {show_label(path)!r}; it asked: "
                f"{alert.text[:200]!r}. That answer belongs to the owner, so nothing was sent"
            )
        require_label(self.shown_texts(surface), path)

    def offered_labels(self, surface: ComposeSurface) -> tuple[LabelPath, ...] | None:
        activate(self._app, self._finder, surface)
        offered = self._waiter.until(self._menu_labels, MENU_TIMEOUT)
        if offered is not None:
            return offered
        return () if self._has_no_labels(surface) else None

    def _menu_labels(self) -> tuple[LabelPath, ...] | None:
        paths = [
            entry.path[len(SENSITIVITY_MENU) :]
            for entry in self._menus.entries_under(SENSITIVITY_MENU) or ()
        ]
        return tuple(path for path in paths if not is_parent(path, paths)) or None

    def _has_no_labels(self, surface: ComposeSurface) -> bool:
        items = self._menus.entries(DRAFT_MENU)
        if not items or any(item.path == SENSITIVITY_MENU for item in items):
            return False
        return self.is_open(surface) and not self._finder.has_sensitivity(surface.handle)

    def shown_texts(self, surface: ComposeSurface) -> list[str]:
        return self._finder.shown_texts(surface.handle)

    def label_texts(self, surface: ComposeSurface) -> list[str]:
        return self._finder.label_texts(surface.handle)

    def send_button(self, surface: ComposeSurface) -> Node:
        found = self._finder.send_buttons(surface.handle)
        if len(found) != 1:
            raise ElementNotFoundError(
                f"expected one Send button in the compose, found {len(found)}"
            )
        return Node(role="AXButton", title="Send", handle=found[0])

    def press_send(self, button: Node) -> None:
        if button.handle is None:
            raise ElementNotFoundError("the Send button has no element")
        self._app.perform(button.handle, "AXPress", "Send", tolerate=MENU_OPEN_CODES)

    def is_open(self, surface: ComposeSurface) -> bool:
        if not self._finder.window_alive(surface.window):
            return False
        if not self._finder.element_alive(surface.handle):
            return False
        if surface.editor is not None and not self._finder.element_alive(surface.editor):
            return False
        return bool(self._finder.send_buttons(surface.handle))

    def alerts(self, window: object) -> list[AlertSheet]:
        return [
            to_alert(self._app.snapshot(child))
            for child in as_sequence(self._app.attribute(window, "AXChildren"))
            if self._app.text(child, "AXRole") == "AXSheet"
        ]

    def new_alert(self, window: object, before: Sequence[AlertSheet]) -> AlertSheet | None:
        return next(
            (
                alert
                for alert in self.alerts(window)
                if not any(self._same_sheet(alert, old) for old in before)
            ),
            None,
        )

    def press_alert(self, alert: AlertSheet, title: str) -> None:
        button = alert.node.find(lambda node: node.role == "AXButton" and node.label() == title)
        if button is None:
            raise ElementNotFoundError(f"the alert has no {title!r} button")
        self._outlook.press_button(button)

    def discard(self, surface: ComposeSurface) -> bool:
        if not self.is_open(surface):
            return False
        self._raise(surface)
        for shown in self.alerts(surface.window):
            if DISCARD not in shown.buttons:
                self._close_alert(surface.window, shown)
        button = self._finder.discard_button(surface.handle)
        self._app.perform(button, "AXPress", DISCARD, tolerate=MENU_OPEN_CODES)
        alert = self._waiter.until(lambda: self._discard_alert(surface.window), ALERT_TIMEOUT)
        if alert is not None:
            self.press_alert(alert, DISCARD)
        self._waiter.require(
            lambda: not self.is_open(surface),
            lambda: UiTimeoutError("the unsent draft did not close after Discard"),
            CLOSE_TIMEOUT,
        )
        return True

    def undo_send_enabled(self) -> bool:
        try:
            return self._menus.entry(UNDO_SEND).enabled
        except ElementNotFoundError:
            return False

    def undo_send(self) -> None:
        self._menus.press(UNDO_SEND)

    def _close_alert(self, window: object, alert: AlertSheet) -> None:
        choice = safe_alert_button(alert.buttons)
        if choice is None:
            return
        self.press_alert(alert, choice)
        self._waiter.until(
            lambda: not any(self._same_sheet(alert, shown) for shown in self.alerts(window)),
            ALERT_TIMEOUT,
        )

    def _discard_alert(self, window: object) -> AlertSheet | None:
        return next((alert for alert in self.alerts(window) if DISCARD in alert.buttons), None)

    def _same_sheet(self, first: AlertSheet, second: AlertSheet) -> bool:
        if first.node.handle is None or second.node.handle is None:
            return False
        return self._app.same(first.node.handle, second.node.handle)

    def _raise(self, surface: ComposeSurface) -> None:
        with suppress(OfficeError):
            self._app.set_attribute(surface.window, "AXMain", True)
        self._app.perform(surface.window, "AXRaise", "compose window", tolerate=MENU_OPEN_CODES)

    def _field(self, surface: ComposeSurface, field: RecipientField) -> object:
        element = self._finder.recipient_field(surface, field)
        if element is not None:
            return element
        show = self._finder.show_button(surface, field)
        if show is None:
            raise ElementNotFoundError(f"the compose has no {field.value} field to show")
        self._app.perform(show, "AXPress", f"Show {field.value}", tolerate=MENU_OPEN_CODES)
        return self._waiter.require(
            lambda: self._finder.recipient_field(surface, field),
            lambda: ElementNotFoundError(f"the compose {field.value} field did not appear"),
            FIELD_TIMEOUT,
        )

    def _read(self, element: object) -> RecipientRead:
        tokens = tuple(
            parse_token(label, extra) for label, extra in self._finder.token_labels(element)
        )
        return RecipientRead(tokens=tokens, pending=pending_text(self._text.read(element)))

    def _inline(self) -> ComposeSurface | None:
        return self._finder.inline_surface(self._outlook.main_probe().handle)

    def _pane_button(self, kind: ReplyKind, original: LatestMessage) -> Node | None:
        pane = self._outlook.reading_pane(with_body=False)
        if pane is None or not shows_message(parse_email(pane), original):
            return None
        wanted = kind.value.casefold()
        return pane.find(lambda node: node.role == "AXButton" and node.title.casefold() == wanted)

    def _known(self, surface: ComposeSurface, before: Sequence[ComposeSurface]) -> bool:
        return any(self._same_surface(surface, old) for old in before)

    def _same_surface(self, first: ComposeSurface, second: ComposeSurface) -> bool:
        if first.editor is not None and second.editor is not None:
            return self._app.same(first.editor, second.editor)
        return first.inline == second.inline and self._app.same(first.handle, second.handle)


def recipients_of(mail: Email) -> tuple[RecipientToken, ...]:
    shown = [
        RecipientToken(person.name or person.email, person.email or None)
        for person in mail.recipients.get("to", [])
    ]
    hidden = [RecipientToken("", None)] if mail.hidden_recipients.get("to") else []
    return (*shown, *hidden)


def shows_message(shown: Email | None, original: LatestMessage) -> bool:
    if shown is None or normalize(shown.subject) != normalize(original.subject):
        return False
    return shown.sent == original.sent and shown.sender == original.sender


def utf16_length(text: str) -> int:
    return len(text.encode("utf-16-le")) // 2


def is_parent(path: LabelPath, paths: Sequence[LabelPath]) -> bool:
    return any(len(other) > len(path) and other[: len(path)] == path for other in paths)


def to_alert(sheet: Node) -> AlertSheet:
    buttons = tuple(
        node.label() for node in sheet.walk() if node.role == "AXButton" and node.label()
    )
    return AlertSheet(text=sheet.text() or sheet.label(), buttons=buttons, node=sheet)
