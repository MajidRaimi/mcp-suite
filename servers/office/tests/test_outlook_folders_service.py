from __future__ import annotations

from datetime import date

import pytest
from fakes.p11_folders import ACCOUNT, folder_rig
from fakes.trees import outlook_rows

from office_mcp.features.outlook.folders.service import FolderChange
from office_mcp.features.outlook.listing import parse_rows
from office_mcp.features.outlook.rows import FolderLocator
from office_mcp.shared.errors import ActionNotVerifiedError, OfficeError, error_text


def test_a_folder_is_added_to_and_removed_from_favorites() -> None:
    rig = folder_rig()

    added = rig.service.change(FolderChange("Travel", favorite=True)).to_record()
    again = rig.service.change(FolderChange("Travel", favorite=True)).to_record()
    removed = rig.service.change(FolderChange("Travel", favorite=False)).to_record()

    path = f"{ACCOUNT}/Travel"
    assert (added["status"], added["target"]) == ("changed", path)
    assert added["before"] == {"path": path, "favorite": False}
    assert added["after"] == {"path": path, "favorite": True}
    assert again["status"] == "unchanged"
    assert removed["after"] == {"path": path, "favorite": False}
    assert rig.pane.chosen == ["Add to Favorites", "Remove from Favorites"]


def test_a_favorite_that_does_not_show_is_unconfirmed() -> None:
    rig = folder_rig()
    rig.pane.works = False

    record = rig.service.change(FolderChange("Travel", favorite=True)).to_record()

    assert (record["ok"], record["after"]) == (False, None)
    assert "Check outlook_folders before trying again" in " ".join(record["notes"])


def test_a_new_folder_is_named_and_read_back() -> None:
    rig = folder_rig()

    record = rig.service.change(FolderChange("Dock", create=True, parent="Projects")).to_record()

    assert record["before"] is None
    assert record["after"] == {"path": f"{ACCOUNT}/Projects/Dock", "favorite": False}
    assert "cannot remove the new folder" in " ".join(record["notes"])


def test_a_new_folder_that_cannot_be_named_is_reported_by_name() -> None:
    rig = folder_rig()
    rig.pane.editable = False

    with pytest.raises(ActionNotVerifiedError) as caught:
        rig.service.change(FolderChange("Dock", create=True, parent="Projects"))

    assert "folder left behind" in error_text(caught.value)
    assert "untitled folder" in error_text(caught.value)


def test_a_rename_drops_the_keys_of_the_folder() -> None:
    rig = folder_rig()
    rows = parse_rows(
        outlook_rows("  Alice Example, Plan,   9:15,      Numbers"), date(2026, 10, 20)
    )
    finder = rig.outlook.driver.rows
    finder.register(rows[0], FolderLocator("Travel"))

    record = rig.service.change(FolderChange("Travel", new_name="Trips")).to_record()

    assert record["before"]["path"] == f"{ACCOUNT}/Travel"
    assert record["after"]["path"] == f"{ACCOUNT}/Trips"
    assert finder.forget_folder("Travel") == 0


def test_a_folder_moves_into_its_new_parent() -> None:
    rig = folder_rig()

    record = rig.service.change(FolderChange("Travel", parent="Projects")).to_record()

    assert record["status"] == "changed"
    assert record["after"]["path"] == f"{ACCOUNT}/Projects/Travel"


@pytest.mark.parametrize(
    ("change", "message"),
    [
        (FolderChange("Travel"), "one change"),
        (FolderChange("Travel", new_name="Trips", favorite=True), "one change"),
        (FolderChange("Dock", create=True), "inside another folder"),
        (FolderChange("Inbox", new_name="Mail"), "stays as it is"),
        (FolderChange("Archive", parent="Projects"), "stays as it is"),
        (FolderChange("Travel", new_name="Inbox"), "stays as it is"),
        (FolderChange("Travel", parent="Deleted Items"), "deleted or junk"),
        (FolderChange("Dock", create=True, parent="Old"), "deleted or junk"),
        (FolderChange("Harbor", create=True, parent="Projects"), "already a folder"),
        (FolderChange("Travel", new_name="Projects"), "already a folder"),
        (FolderChange("Projects", parent="Harbor"), "into itself"),
        (FolderChange("Travel", new_name="A/B"), "slash"),
    ],
)
def test_changes_that_are_refused_press_nothing(change: FolderChange, message: str) -> None:
    rig = folder_rig()

    with pytest.raises(OfficeError, match=message):
        rig.service.change(change)
    assert rig.pane.chosen == []


def test_an_entry_that_outlook_does_not_offer_is_not_pressed() -> None:
    rig = folder_rig()
    rig.pane.offered = ("Delete Folder",)

    with pytest.raises(OfficeError, match="does not offer"):
        rig.service.change(FolderChange("Travel", new_name="Trips"))
    assert rig.pane.chosen == []
