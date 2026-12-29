from __future__ import annotations

import os
from pathlib import Path

import pytest
from fakes.store import Obj, StoreBuilder, entry

from office_mcp.shared.errors import LocalStoreError
from office_mcp.shared.hxstore.blocks import StoreFile, lz4_inflater
from office_mcp.shared.hxstore.directory import listed_offsets
from office_mcp.shared.hxstore.index import StoreIndex
from office_mcp.shared.hxstore.objects import HxObject, objects
from office_mcp.shared.hxstore.tables import Table, object_key

KIND = 0x4F
TAG = 0x200


def note(key: int, text: str, stamp: int = 1, tag: int = TAG) -> Obj:
    return Obj(KIND, tag, key, stamp=stamp, texts={300: text})


def read_text(item: HxObject) -> str:
    return item.text(300)


def notes_index(path: Path) -> tuple[StoreIndex, Table[int, str]]:
    table = Table(KIND, TAG, read_text, object_key)
    return StoreIndex(StoreFile(path, lz4_inflater()), [table]), table


def rewrite(builder: StoreBuilder) -> None:
    before = builder.path.stat().st_mtime_ns
    builder.save()
    os.utime(builder.path, ns=(before + 1_000_000, before + 1_000_000))


@pytest.fixture
def builder(tmp_path: Path) -> StoreBuilder:
    return StoreBuilder(tmp_path / "HxStore.hxd")


def test_objects_are_read_with_their_text() -> None:
    payload = note(7, "Budget").encoded() + note(8, "ميزانية").encoded()

    found = [(item.key, item.text(300), item.trusted) for item in objects(payload, {KIND})]

    assert found == [(7, "Budget", True), (8, "ميزانية", True)]


def test_newest_copy_wins_and_older_copies_stay_reachable(builder: StoreBuilder) -> None:
    builder.add(note(7, "new", stamp=9))
    builder.add(note(7, "old", stamp=3))
    index, table = notes_index(builder.save())

    index.refresh()

    assert table.get(7) == "new"
    assert [copy.record for copy in table.copies(7)] == ["new", "old"]


def test_refresh_reads_added_blocks_and_forgets_removed_ones(builder: StoreBuilder) -> None:
    first = builder.add(note(7, "first"))
    index, table = notes_index(builder.save())
    index.refresh()
    revision = index.revision

    del builder.blocks[first]
    builder.add(note(8, "second"))
    rewrite(builder)
    index.refresh()

    assert (table.get(7), table.get(8)) == (None, "second")
    assert index.revision > revision


def test_unchanged_file_is_not_read_again(builder: StoreBuilder) -> None:
    builder.add(note(7, "first"))
    index, _ = notes_index(builder.save())
    index.refresh()
    revision = index.revision

    index.refresh()

    assert index.revision == revision


@pytest.mark.parametrize("crowded", [False, True])
@pytest.mark.parametrize("switch", [0, 1])
def test_directory_lists_the_current_blocks(
    builder: StoreBuilder, crowded: bool, switch: int
) -> None:
    kept = {builder.add(note(key, f"note {key}")) for key in range(1, 40)}
    builder.add(note(90, "deleted"), listed=False)
    builder.crowded, builder.switch = crowded, switch
    builder.save()

    directory = StoreFile(builder.path, lz4_inflater()).directory()

    assert directory is not None
    assert directory.offsets == kept


def test_a_block_that_the_first_directory_does_not_list_is_left_out(builder: StoreBuilder) -> None:
    builder.add(note(7, "kept"))
    builder.add(note(8, "deleted"), listed=False)
    index, table = notes_index(builder.save())

    index.refresh()

    assert (table.get(7), table.get(8)) == ("kept", None)


def test_a_block_taken_out_of_the_directory_is_forgotten_at_once(builder: StoreBuilder) -> None:
    offset = builder.add(note(8, "deleted later"))
    index, table = notes_index(builder.save())
    index.refresh()
    before = table.get(8)

    builder.unlisted.add(offset)
    rewrite(builder)
    index.refresh()

    assert (before, table.get(8)) == ("deleted later", None)


def test_a_new_block_that_never_gets_listed_is_forgotten(builder: StoreBuilder) -> None:
    builder.add(note(7, "kept"))
    index, table = notes_index(builder.save())
    index.refresh()

    builder.add(note(8, "never listed"), listed=False)
    seen: list[str | None] = []
    for _ in range(3):
        rewrite(builder)
        index.refresh()
        seen.append(table.get(8))

    assert seen == ["never listed", "never listed", None]


def test_new_block_counts_before_the_directory_lists_it(builder: StoreBuilder) -> None:
    builder.add(note(7, "before", stamp=1))
    index, table = notes_index(builder.save())
    index.refresh()

    fresh = builder.add(note(7, "after", stamp=2), listed=False)
    rewrite(builder)
    index.refresh()
    early = table.get(7)
    builder.unlisted.discard(fresh)
    for _ in range(3):
        rewrite(builder)
        index.refresh()

    assert (early, table.get(7)) == ("after", "after")


def tear_directory(path: Path) -> None:
    raw = bytearray(path.read_bytes())
    raw[0x68] = 77
    path.write_bytes(bytes(raw))


def test_without_a_readable_directory_nothing_is_answered(builder: StoreBuilder) -> None:
    builder.add(note(7, "kept"))
    path = builder.save()
    tear_directory(path)
    index, table = notes_index(path)

    with pytest.raises(LocalStoreError, match="could not be read just now"):
        index.refresh()
    assert not index.ready

    rewrite(builder)
    index.refresh()

    assert index.ready
    assert table.get(7) == "kept"


def test_a_directory_torn_for_a_moment_is_bridged_but_not_for_long(builder: StoreBuilder) -> None:
    builder.add(note(7, "kept"))
    index, table = notes_index(builder.save())
    index.refresh()

    def torn_refresh() -> None:
        rewrite(builder)
        tear_directory(builder.path)
        index.refresh()

    torn_refresh()
    assert table.get(7) == "kept"
    with pytest.raises(LocalStoreError):
        for _ in range(10):
            torn_refresh()


def damaged(raw: bytes) -> bytes:
    return raw[:-1] + bytes([raw[-1] ^ 0xFF])


def test_a_damaged_current_block_stops_answers_until_it_is_whole(builder: StoreBuilder) -> None:
    builder.add(note(7, "fine"))
    torn = builder.add(note(8, "torn"))
    whole = builder.blocks[torn]
    builder.blocks[torn] = damaged(whole)
    index, table = notes_index(builder.save())
    with pytest.raises(LocalStoreError, match="could not be read"):
        index.refresh()
    assert not index.ready

    builder.blocks[torn] = whole
    rewrite(builder)
    index.refresh()

    assert (table.get(7), table.get(8)) == ("fine", "torn")


def test_damage_in_a_block_that_is_not_listed_yet_is_left_out(builder: StoreBuilder) -> None:
    builder.add(note(7, "fine"))
    index, table = notes_index(builder.save())
    index.refresh()
    torn = builder.add(note(8, "torn"), listed=False)
    builder.blocks[torn] = damaged(builder.blocks[torn])
    rewrite(builder)

    index.refresh()

    assert (table.get(7), table.get(8)) == ("fine", None)


def test_unknown_layout_is_refused_for_good(builder: StoreBuilder) -> None:
    builder.add(note(7, "other layout", tag=TAG + 8))
    index, _ = notes_index(builder.save())

    for _ in range(2):
        with pytest.raises(LocalStoreError, match="layout"):
            index.refresh()

    assert not index.ready


def test_missing_and_foreign_files_are_reported(tmp_path: Path) -> None:
    foreign = tmp_path / "foreign.hxd"
    foreign.write_bytes(b"something else entirely")

    for path in (tmp_path / "missing.hxd", foreign):
        index, _ = notes_index(path)
        with pytest.raises(LocalStoreError):
            index.refresh()


@pytest.mark.parametrize(
    ("entries", "count", "expected"),
    [
        (b"", 0, []),
        (entry(1024, False) + entry(2048, True), 2, [1024, 2048]),
        (entry(1024, False), 2, None),
        (entry(1024, True)[:-4], 1, None),
        (b"\x01\0\0\0\x63\0\0\0" + bytes(12), 1, None),
    ],
)
def test_directory_entries_have_short_and_long_keys(
    entries: bytes, count: int, expected: list[int] | None
) -> None:
    assert listed_offsets(entries, count) == expected


def test_a_directory_that_was_torn_once_is_read_again(
    builder: StoreBuilder, monkeypatch: pytest.MonkeyPatch
) -> None:
    offset = builder.add(note(8, "deleted later"))
    path = builder.save()
    blocks = StoreFile(path, lz4_inflater())
    table = Table(KIND, TAG, read_text, object_key)
    index = StoreIndex(blocks, [table])
    index.refresh()
    builder.unlisted.add(offset)
    rewrite(builder)
    whole = blocks.directory
    answers = iter([None, None, None])
    monkeypatch.setattr(blocks, "directory", lambda: next(answers, whole()))

    index.refresh()
    index.refresh()

    assert table.get(8) is None


def test_a_new_copy_with_the_same_stamp_waits_until_it_replaces_the_listed_one(
    builder: StoreBuilder,
) -> None:
    offset = builder.add(note(8, "committed"))
    index, table = notes_index(builder.save())
    index.refresh()
    newer = builder.add(note(8, "in progress"), listed=False)
    rewrite(builder)
    index.refresh()
    during = table.get(8)

    builder.unlisted = {offset} | (builder.unlisted - {newer})
    rewrite(builder)
    index.refresh()

    assert (during, table.get(8)) == ("committed", "in progress")
