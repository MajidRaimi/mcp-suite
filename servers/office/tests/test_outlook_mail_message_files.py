from __future__ import annotations

from dataclasses import dataclass, field
from email.message import EmailMessage
from pathlib import Path

import pytest
from fakes.ax_backend import FakeElement, element
from fakes.clock import FakeClock
from fakes.p1_mail import MailGateway, PaneSpec, mail_rig, mail_row, reading_pane
from fakes.trees import AppRig, menu_bar, menu_item, outlook_rows

from office_mcp.features.outlook.keyboard import MailWindowMenus
from office_mcp.features.outlook.mail.downloads import PathDownloadsWatcher
from office_mcp.features.outlook.mail.message_files import (
    NO_FILE,
    MessageFormat,
    MessageSaver,
    file_stem,
)
from office_mcp.features.outlook.mail.print_sheet import AxPrintSheet
from office_mcp.features.outlook.mail.save_panel import AxSavePanel
from office_mcp.shared.errors import ActionNotVerifiedError, AttachmentError

SUBJECT = "Harbor plan: part 1/2"


def mail_bytes(subject: str = SUBJECT) -> bytes:
    message = EmailMessage()
    message["Subject"] = subject
    message["From"] = "Alice Example <alice@example.com>"
    message["Message-ID"] = "<one@example.com>"
    message["Authentication-Results"] = "mx.example.com; spf=pass"
    message.set_content("Numbers attached.")
    return message.as_bytes()


@dataclass
class Desk:
    root: AppRig
    downloads: Path
    content: bytes | None
    kind: str = "Email Message"
    pdf_menu: bool = True
    offered: str = "Harbor plan- part 1-2"
    pressed: list[str] = field(default_factory=list)

    def menus(self) -> FakeElement:
        save, printing = menu_item("Save As..."), menu_item("Print...")
        save.actions["AXPress"] = lambda: self.open_panel(self.window, ".eml")
        printing.actions["AXPress"] = self.open_print
        return menu_bar(("File", [save, printing]))

    @property
    def window(self) -> FakeElement:
        return self.root.root.children[0]

    def open_print(self) -> None:
        pdf = element("AXMenuButton", AXDescription="PDF")
        printing = element("AXButton", AXTitle="Print", AXEnabled=True)
        printing.actions["AXPress"] = lambda: self.pressed.append("Print")
        cancel = element("AXButton", AXTitle="Cancel")
        sheet = element("AXSheet", printing, cancel, *([pdf] if self.pdf_menu else []))
        mail, save = menu_item("Send in Mail"), menu_item("Save as PDF\u2026")
        mail.actions["AXPress"] = lambda: self.pressed.append("Send in Mail")
        menu = element("AXMenu", mail, save)
        pdf.actions["AXShowMenu"] = lambda: attach(pdf, menu)

        def choose() -> None:
            menu.remove()
            self.open_panel(sheet, ".pdf")

        save.actions["AXPress"] = choose
        cancel.actions["AXPress"] = lambda: self.close(sheet, "Cancel print")
        self.window.add(sheet)

    def open_panel(self, parent: FakeElement, suffix: str) -> None:
        name = element("AXTextField", AXIdentifier="saveAsNameTextField", AXValue=self.offered)
        where = popup("Office uploads", "Downloads", AXIdentifier="where popup")
        kinds = [popup(self.kind, "Email Message")] if suffix == ".eml" else []
        save = element("AXButton", AXIdentifier="OKButton", AXEnabled=True)
        cancel = element("AXButton", AXIdentifier="CancelButton")
        sheet = element("AXSheet", name, where, *kinds, save, cancel, AXIdentifier="save-panel")

        def write() -> None:
            self.close(sheet, "Save")
            assert where.attributes["AXValue"] == "Downloads"
            assert all(kind.attributes["AXValue"] == "Email Message" for kind in kinds)
            if self.content is not None:
                stem = name.attributes["AXValue"]
                (self.downloads / f"{stem}{suffix}").write_bytes(self.content)
            if parent.attributes["AXRole"] == "AXSheet":
                parent.remove()

        save.actions["AXPress"] = write
        cancel.actions["AXPress"] = lambda: self.close(sheet, "Cancel save")
        parent.add(sheet)

    def close(self, sheet: FakeElement, name: str) -> None:
        self.pressed.append(name)
        sheet.remove()


def attach(parent: FakeElement, child: FakeElement) -> None:
    parent.add(child)


def popup(value: str, other: str, **attributes: object) -> FakeElement:
    button = element("AXPopUpButton", AXValue=value, **attributes)
    item = menu_item(other)
    menu = element("AXMenu", item)

    def choose() -> None:
        menu.remove()
        button.attributes["AXValue"] = other

    item.actions["AXPress"] = choose
    button.actions["AXPress"] = lambda: attach(button, menu)
    return button


def saver(
    tmp_path: Path, content: bytes | None, **options: object
) -> tuple[MessageSaver, str, Desk]:
    downloads = tmp_path / "Downloads"
    downloads.mkdir()
    gateway = MailGateway(rows=outlook_rows(mail_row("Alice Example", SUBJECT, "9:15", "Numbers")))
    gateway.panes["row0"] = reading_pane(PaneSpec(subject=SUBJECT))
    rig = mail_rig(gateway)
    app = rig.rig.app
    desk = Desk(app, downloads, content)
    for name, value in options.items():
        setattr(desk, name, value)
    bar = desk.menus()
    app.root.add(bar)
    app.root.attributes["AXMenuBar"] = bar
    driver = rig.rig.driver
    clock = FakeClock()
    menus = MailWindowMenus(driver.app, lambda: desk.window)
    service = MessageSaver(
        rig.core,
        menus,
        AxSavePanel(driver.app, driver.popups, driver.waiter),
        AxPrintSheet(driver.app, menus, driver.popups, driver.waiter),
        PathDownloadsWatcher(downloads, clock, clock.sleep),
        tmp_path / "saved",
    )
    return service, rig.mail.conversations("Inbox", False, None, 0)[0].key, desk


@pytest.mark.parametrize("kind", ["Email Message", "Outlook for Mac Archive"])
def test_a_mail_is_saved_as_eml_with_the_headers_that_matter(tmp_path: Path, kind: str) -> None:
    service, key, desk = saver(tmp_path, mail_bytes(), kind=kind)

    record = service.save(key, "eml", None, True).to_record()

    assert Path(record["path"]) == tmp_path / "saved" / "Harbor plan part 1 2.eml"
    assert record["headers"] == {
        "from": "Alice Example <alice@example.com>",
        "reply_to": None,
        "return_path": None,
        "message_id": "<one@example.com>",
        "authentication_results": "mx.example.com; spf=pass",
        "list_unsubscribe": None,
    }
    assert desk.pressed == ["Save"]
    assert list(desk.downloads.iterdir()) == []


def test_another_mail_in_the_file_is_refused_and_left_where_it_is(tmp_path: Path) -> None:
    service, key, desk = saver(tmp_path, mail_bytes("Lunch"))

    with pytest.raises(AttachmentError, match="holds another mail"):
        service.save(key, "eml", None, True)
    assert len(list(desk.downloads.iterdir())) == 1


def test_pdf_goes_through_the_pdf_menu_and_nothing_is_printed(tmp_path: Path) -> None:
    service, key, desk = saver(tmp_path, b"%PDF-1.7 rest")

    record = service.save(key, "pdf", None, True).to_record()

    assert record["name"] == "Harbor plan part 1 2.pdf"
    assert record["headers"] is None
    assert desk.pressed == ["Save"]


@pytest.mark.parametrize("content", [None, b"not a pdf"])
def test_an_incomplete_pdf_is_an_error(tmp_path: Path, content: bytes | None) -> None:
    service, key, desk = saver(tmp_path, content)

    with pytest.raises(AttachmentError, match=NO_FILE):
        service.save(key, "pdf", None, True)
    assert "Print" not in desk.pressed
    assert not [child for child in desk.window.children if child.attributes["AXRole"] == "AXSheet"]


def test_the_print_window_is_cancelled_when_it_has_no_pdf_menu(tmp_path: Path) -> None:
    service, key, desk = saver(tmp_path, None, pdf_menu=False)

    with pytest.raises(AttachmentError, match="PDF menu did not open"):
        service.save(key, "pdf", None, True)
    assert desk.pressed == ["Cancel print"]


@pytest.mark.parametrize(
    ("subject", "stem"),
    [("RE: Plan 1/2", "RE Plan 1 2"), (" ... ", "message"), ("a" * 300, "a" * 100)],
)
def test_file_names_come_from_the_subject(subject: str, stem: str) -> None:
    assert file_stem(subject) == stem


@pytest.mark.parametrize("kind", ["eml", "pdf"])
def test_an_open_draft_window_does_not_get_the_file_menu(
    tmp_path: Path, kind: MessageFormat
) -> None:
    content = mail_bytes() if kind == "eml" else b"%PDF-1.7"
    service, key, desk = saver(tmp_path, content)
    desk.window.attributes["AXMain"] = False

    service.save(key, kind, None, True)

    assert desk.window.attributes["AXMain"] is True


def test_nothing_is_saved_while_a_draft_window_keeps_the_menus(tmp_path: Path) -> None:
    service, key, desk = saver(tmp_path, mail_bytes())
    desk.window.attributes["AXMain"] = False
    desk.window.on_set["AXMain"] = lambda _value: None

    with pytest.raises(ActionNotVerifiedError, match="nothing was pressed"):
        service.save(key, "eml", None, True)
    assert desk.pressed == []


@pytest.mark.parametrize("kind", ["eml", "pdf"])
def test_nothing_is_saved_when_the_window_offers_another_mail(
    tmp_path: Path, kind: MessageFormat
) -> None:
    service, key, desk = saver(tmp_path, b"%PDF-1.7", offered="Lunch on Monday")

    with pytest.raises(AttachmentError, match="another mail"):
        service.save(key, kind, None, True)
    assert "Save" not in desk.pressed
    assert list(desk.downloads.iterdir()) == []
