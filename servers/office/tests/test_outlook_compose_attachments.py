from __future__ import annotations

from pathlib import Path

import pytest
from fakes.ax_backend import FakeElement, element
from fakes.clock import fake_waiter
from fakes.events import RecordingEvents
from fakes.p3_compose import (
    FakeAttachments,
    FakeCompose,
    compose_rig,
    inbox_key,
    latest_message,
)
from fakes.trees import app_rig, menu_bar, menu_item, window

from office_mcp.features.outlook.compose.attach_panel import AxAttachments
from office_mcp.features.outlook.compose.attachments import (
    MAX_FILE_BYTES,
    UploadFile,
    UploadFolder,
    attach_files,
)
from office_mcp.features.outlook.compose.gateway import ComposeSurface
from office_mcp.features.outlook.compose.mails import ForwardMail, NewMail
from office_mcp.features.outlook.compose.options import MailOptions
from office_mcp.shared.errors import AttachmentError, ComposeError, DuplicateSendError
from office_mcp.shared.menus import MenuBar, PopupMenus
from office_mcp.shared.results import SendStatus

SUBJECT = "Office check"
SURFACE = ComposeSurface(handle="compose", window="compose", inline=True)


@pytest.fixture
def uploads(tmp_path: Path) -> Path:
    folder = tmp_path / "Office uploads"
    folder.mkdir()
    (folder / "plan.txt").write_text("plan")
    (folder / "list.txt").write_text("a longer list")
    return folder


def mail(*names: str, dry_run: bool = False) -> NewMail:
    return NewMail(
        to=("jane@example.com",),
        subject=SUBJECT,
        body="Hello",
        dry_run=dry_run,
        options=MailOptions(attachments=names),
    )


def test_attachments_are_off_until_a_folder_is_set() -> None:
    with pytest.raises(AttachmentError, match="Set OFFICE_MCP_UPLOAD_DIR first"):
        UploadFolder(None).resolve(("plan.txt",))


@pytest.mark.parametrize(
    "name", ["../plan.txt", "sub/plan.txt", ".hidden", " plan.txt", "", "a:b", "a\\b", "a\nb"]
)
def test_only_plain_visible_names_are_taken(uploads: Path, name: str) -> None:
    with pytest.raises(AttachmentError, match="plain file name"):
        UploadFolder(uploads).resolve((name,))


def test_links_folders_and_missing_files_are_refused(uploads: Path, tmp_path: Path) -> None:
    outside = tmp_path / "secret.txt"
    outside.write_text("secret")
    (uploads / "link.txt").symlink_to(outside)
    (uploads / "folder").mkdir()
    folder = UploadFolder(uploads)

    for name in ("link.txt", "folder"):
        with pytest.raises(AttachmentError, match="only plain files"):
            folder.resolve((name,))
    with pytest.raises(AttachmentError, match="not in the upload folder"):
        folder.resolve(("missing.txt",))


def test_the_upload_folder_itself_may_not_be_a_link(uploads: Path, tmp_path: Path) -> None:
    alias = tmp_path / "alias"
    alias.symlink_to(uploads)

    with pytest.raises(AttachmentError, match="real folder"):
        UploadFolder(alias).resolve(("plan.txt",))


def test_sizes_names_and_count_are_limited(uploads: Path) -> None:
    folder = UploadFolder(uploads)
    for name in ("big.bin", "one.bin", "two.bin"):
        with (uploads / name).open("wb") as file:
            file.truncate(MAX_FILE_BYTES + 1 if name == "big.bin" else MAX_FILE_BYTES - 1)

    with pytest.raises(AttachmentError, match="larger than 20 MB"):
        folder.resolve(("big.bin",))
    with pytest.raises(AttachmentError, match="25 MB together"):
        folder.resolve(("one.bin", "two.bin"))
    with pytest.raises(AttachmentError, match="named twice"):
        folder.resolve(("plan.txt", "plan.txt"))
    with pytest.raises(AttachmentError, match="at most 10"):
        folder.resolve(tuple(f"{index}.txt" for index in range(11)))


def test_a_dry_run_names_the_files_and_attaches_nothing(uploads: Path) -> None:
    rig = compose_rig(uploads=uploads)

    record = rig.service.send(mail("plan.txt", dry_run=True), rig.deadline()).to_record()

    assert record["attachments"] == [{"name": "plan.txt", "size": 4}]
    assert rig.attachments.calls == []


def test_a_missing_file_stops_the_send_before_anything_opens(uploads: Path) -> None:
    rig = compose_rig(uploads=uploads)

    with pytest.raises(AttachmentError):
        rig.service.send(mail("missing.txt"), rig.deadline())

    assert rig.compose.calls == []


def test_files_are_attached_before_send_and_reported(uploads: Path) -> None:
    rig = compose_rig(uploads=uploads)
    rig.compose.on_send = lambda: rig.deliver_to_sent(SUBJECT)

    result = rig.service.send(mail("plan.txt", "list.txt"), rig.deadline())

    assert result.status is SendStatus.SENT
    assert rig.attachments.calls == ["plan.txt", "list.txt"]
    assert any("does not show the attachment" in note for note in result.notes)


def test_a_file_that_does_not_show_is_never_sent(uploads: Path) -> None:
    rig = compose_rig(uploads=uploads)
    rig.attachments.lost = True

    with pytest.raises(AttachmentError, match="finished attachment"):
        rig.service.send(mail("plan.txt"), rig.deadline(90))

    assert rig.compose.send_presses == 0
    assert rig.compose.discards == 1


def test_an_attachment_nobody_asked_for_stops_the_send(monkeypatch: pytest.MonkeyPatch) -> None:
    rig = compose_rig()
    shown = iter([(), ("other.txt",)])
    monkeypatch.setattr(rig.attachments, "attached", lambda surface: next(shown))

    with pytest.raises(AttachmentError, match=r"other\.txt"):
        rig.service.send(mail(), rig.deadline())

    assert rig.compose.send_presses == 0


def test_another_file_makes_another_mail(uploads: Path) -> None:
    rig = compose_rig(uploads=uploads)
    rig.service.send(mail("plan.txt"), rig.deadline())
    rig.attachments.names.clear()

    with pytest.raises(DuplicateSendError):
        rig.service.send(mail("plan.txt"), rig.deadline())
    rig.service.send(mail("list.txt"), rig.deadline())

    assert rig.compose.send_presses == 2


def attached_forward() -> ForwardMail:
    return ForwardMail(key=inbox_key(), to=("bob@example.com",), as_attachment=True)


def test_a_mail_is_forwarded_as_one_file_under_the_name_outlook_gives_it() -> None:
    rig = compose_rig(
        compose=FakeCompose(reply_subject="FW: Re- Project Atlas"),
        latest=latest_message(inbox_key(), subject="Re: Project Atlas"),
    )
    rig.attachments.names.append("Re- Project Atlas.eml")
    rig.compose.on_send = lambda: rig.deliver_to_sent("FW: Re- Project Atlas")

    result = rig.service.forward(attached_forward(), rig.deadline())

    assert result.status is SendStatus.SENT
    assert any(call.startswith("open_as_attachment:") for call in rig.compose.calls)


@pytest.mark.parametrize("names", [[], ["one.eml", "two.eml"]])
def test_a_forward_without_exactly_the_mail_attached_is_refused(names: list[str]) -> None:
    rig = compose_rig(compose=FakeCompose(reply_subject="FW: Project Atlas budget"))
    rig.attachments.names.extend(names)

    with pytest.raises(AttachmentError, match="instead of the one mail"):
        rig.service.forward(attached_forward(), rig.deadline())

    assert rig.compose.send_presses == 0


def test_another_mail_in_the_attached_forward_is_refused() -> None:
    rig = compose_rig(compose=FakeCompose(reply_subject="FW: Something else"))
    rig.attachments.names.append("Something else.eml")

    with pytest.raises(ComposeError, match="does not match"):
        rig.service.forward(attached_forward(), rig.deadline())


def test_an_upload_in_progress_is_waited_for(tmp_path: Path) -> None:
    gateway = FakeAttachments(busy_rounds=6)

    shown = attach_files(
        gateway, SURFACE, (UploadFile("plan.txt", tmp_path / "plan.txt", 4),), fake_waiter()
    )

    assert shown == ("plan.txt",)
    assert gateway.busy_reads > 6


class Url:
    def __init__(self, path: Path) -> None:
        self._path = path

    def filePathURL(self) -> Url:
        return self

    def path(self) -> str:
        return str(self._path)


class PanelScreen:
    def __init__(self, uploads: Path, other: str = "") -> None:
        self.uploads = uploads
        self.other = other
        self.browse = menu_item("Browse this Mac")
        self.compose = window("Untitled • jane@example.com")
        self.rig = app_rig(
            self.compose,
            menu_bar=menu_bar(("Draft", [menu_item("Attach File", self.browse)])),
        )
        self.browse.actions["AXPress"] = self.open_panel
        self.panel: FakeElement | None = None
        waiter = self.rig.app.waiter
        popups = PopupMenus(self.rig.app, RecordingEvents(), waiter)
        self.gateway = AxAttachments(self.rig.app, MenuBar(self.rig.app), popups, waiter)
        self.surface = ComposeSurface(self.compose, self.compose, inline=False)

    def entry(self, path: Path) -> FakeElement:
        return element("AXGroup", element("AXImage", AXURL=Url(path)))

    def open_panel(self) -> int:
        folder = self.entry(self.uploads)
        first = element("AXList", folder)
        columns = element("AXBrowser", first, AXIdentifier="ColumnView")
        where = element("AXPopUpButton", AXIdentifier="where popup", AXValue="Downloads")
        choose = element("AXButton", AXIdentifier="OKButton", AXTitle="Choose")
        cancel = element("AXButton", AXIdentifier="CancelButton", AXTitle="Cancel")
        self.panel = element("AXSheet", where, columns, choose, cancel, AXIdentifier="open-panel")

        def open_folder(chosen: object) -> None:
            assert chosen == [folder]
            first.attributes["AXSelectedChildren"] = [folder]
            files = [self.entry(path) for path in sorted(self.uploads.iterdir())]
            second = element("AXList", *files)
            columns.add(second)
            if self.other:
                second.on_set["AXSelectedChildren"] = lambda _value: second.attributes.update(
                    AXSelectedChildren=[self.entry(self.uploads / self.other)]
                )

        first.on_set["AXSelectedChildren"] = open_folder
        choose.actions["AXPress"] = self.close
        cancel.actions["AXPress"] = self.close
        self.compose.add(self.panel)
        return 0

    def close(self) -> int:
        assert self.panel is not None
        self.panel.remove()
        return 0

    def pressed(self) -> list[object]:
        return [node.attributes.get("AXTitle") for node in self.rig.backend.actions_of("AXPress")]


def test_the_file_window_chooses_the_exact_file(uploads: Path) -> None:
    screen = PanelScreen(uploads)

    screen.gateway.attach(screen.surface, UploadFile("plan.txt", uploads / "plan.txt", 4))

    assert screen.pressed()[-1] == "Choose"


def test_another_selection_in_the_file_window_is_cancelled(uploads: Path) -> None:
    screen = PanelScreen(uploads, other="list.txt")

    with pytest.raises(AttachmentError, match=r"plan\.txt.*could not be selected"):
        screen.gateway.attach(screen.surface, UploadFile("plan.txt", uploads / "plan.txt", 4))

    assert screen.pressed()[-1] == "Cancel"
    assert "Choose" not in screen.pressed()


def test_a_file_window_that_was_open_before_is_left_alone(uploads: Path) -> None:
    screen = PanelScreen(uploads)
    screen.open_panel()

    with pytest.raises(AttachmentError, match="did not open"):
        screen.gateway.attach(screen.surface, UploadFile("plan.txt", uploads / "plan.txt", 4))

    assert screen.pressed() == []


def test_attachment_names_are_read_from_the_attachment_list(uploads: Path) -> None:
    screen = PanelScreen(uploads)
    name = element("AXStaticText", AXDescription="Attachment name", AXValue="plan.txt")
    size = element("AXStaticText", AXValue="4 bytes")
    screen.compose.add(
        element(
            "AXList",
            element("AXList", element("AXGroup", name, size)),
            AXIdentifier="attachmentGrid",
        )
    )

    assert screen.gateway.attached(screen.surface) == ("plan.txt",)
    assert screen.gateway.uploading(screen.surface) is False


@pytest.mark.parametrize("role", ["", "AXProgressIndicator"])
def test_an_attachment_with_an_unfinished_part_is_still_uploading(uploads: Path, role: str) -> None:
    screen = PanelScreen(uploads)
    screen.compose.add(
        element("AXList", element("AXGroup", element(role)), AXIdentifier="attachmentGrid")
    )

    assert screen.gateway.uploading(screen.surface) is True
