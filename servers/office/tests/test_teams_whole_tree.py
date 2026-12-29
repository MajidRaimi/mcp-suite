from __future__ import annotations

from collections.abc import Sequence
from typing import Any

from fakes.ax_backend import FakeBackend, FakeElement, element
from fakes.trees import AppRig, app_rig, window

from office_mcp.features.teams.whole_tree import (
    CopiedPart,
    HierarchyCopier,
    WholeTrees,
    system_copier,
)
from office_mcp.shared.node import Node
from office_mcp.shared.snapshot import SNAPSHOT_ATTRIBUTES

CANNOT_COMPLETE = -25204


def values_of(item: FakeElement) -> list[object]:
    kids = [*item.children, *item.extra_children]
    return [*(item.attributes.get(name) for name in SNAPSHOT_ATTRIBUTES[:-1]), kids]


def whole(root: FakeElement) -> list[FakeElement]:
    return [root, *(item for kid in root.children for item in whole(kid))]


def outline(node: Node) -> tuple[object, ...]:
    return (node.role, node.title, node.dom_id, node.handle, tuple(map(outline, node.children)))


class PartsCopier:
    def __init__(self, *parts: tuple[FakeElement, CopiedPart | None]) -> None:
        self.parts = parts
        self.asked: list[object] = []

    def copy(self, element: object) -> CopiedPart | None:
        self.asked.append(element)
        return next((part for root, part in self.parts if root is element), None)


def part_of(items: list[FakeElement], *elsewhere: FakeElement) -> CopiedPart:
    return CopiedPart({item: values_of(item) for item in items}, elsewhere)


def part(root: FakeElement) -> CopiedPart:
    return part_of(whole(root))


def web_page() -> tuple[AppRig, FakeElement, FakeElement]:
    text = element("AXStaticText", AXTitle="hello", AXDOMIdentifier="content-1")
    page = element("AXWebArea", element("AXGroup", text), AXTitle="page")
    host = window("Chat", element("AXButton", AXTitle="Back"), page)
    return app_rig(host), host, page


def test_parts_of_two_processes_become_the_tree_the_slow_way_builds() -> None:
    rig, host, page = web_page()
    outer = part_of([host, host.children[0]], page)
    copier = PartsCopier((host, outer), (page, part(page)))
    copies = rig.backend.copies

    fast = WholeTrees(rig.app, copier).build(host)

    assert rig.backend.copies == copies
    assert copier.asked == [host, page]
    assert outline(fast) == outline(rig.app.snapshot(host))


def test_a_part_that_cannot_be_copied_is_read_the_slow_way() -> None:
    rig, host, page = web_page()
    outer = part_of([host, host.children[0]], page)
    copier = PartsCopier((host, outer), (page, None))

    assert outline(WholeTrees(rig.app, copier).build(host)) == outline(rig.app.snapshot(host))


def test_a_child_the_copy_does_not_describe_is_read_by_itself() -> None:
    rig, host, page = web_page()
    known = part_of([host, host.children[0]])

    tree = WholeTrees(rig.app, PartsCopier((host, known))).build(host)

    assert tree.children[1].handle is page
    assert outline(tree) == outline(rig.app.snapshot(host))


def test_an_element_that_is_listed_again_below_itself_is_placed_once() -> None:
    inner = element("AXGroup")
    host = window("Chat", inner)
    inner.extra_children.append(host)

    tree = WholeTrees(app_rig(host).app, PartsCopier((host, part(host)))).build(host)

    assert [node.role for node in tree.walk()] == ["AXWindow", "AXGroup"]


def test_without_the_system_call_every_tree_is_read_the_slow_way() -> None:
    rig, host, _page = web_page()

    assert system_copier(FakeBackend()) is None
    assert outline(WholeTrees(rig.app, None).build(host)) == outline(rig.app.snapshot(host))


class Described(list[dict[str, dict[str, object]]]):
    def valueForKeyPath_(self, path: str) -> list[object]:
        name, leaf = path.split(".")
        return [item.get(name, {}).get(leaf) for item in self]


class Answer:
    def __init__(self, items: dict[object, dict[str, dict[str, object]]]) -> None:
        self.items = items

    def allKeys(self) -> list[object]:
        return list(self.items)

    def objectsForKeys_notFoundMarker_(self, keys: Sequence[object], _marker: object) -> Described:
        return Described(self.items[key] for key in keys)


def copied(items: dict[object, dict[str, dict[str, object]]], code: int = 0) -> CopiedPart | None:
    def call(*_arguments: object) -> tuple[int, Any]:
        return code, Answer(items)

    return HierarchyCopier(call).copy("root")


def test_the_answer_of_the_system_call_is_split_into_known_and_elsewhere() -> None:
    found = copied(
        {
            "root": {
                "AXRole": {"value": "AXWindow"},
                "AXTitle": {"value": "Chat"},
                "AXChildren": {"value": ["page"], "count": 1},
            },
            "page": {"incmplt": {"value": True}},
        }
    )

    assert found is not None
    assert found.elsewhere == ("page",)
    values = dict(zip(SNAPSHOT_ATTRIBUTES, found.known["root"], strict=True))
    assert (values["AXRole"], values["AXTitle"]) == ("AXWindow", "Chat")
    assert values["AXChildren"] == ["page"]


def test_a_list_of_children_that_was_cut_short_is_not_used() -> None:
    children: dict[str, object] = {"value": ["one"], "count": 2}

    assert copied({"root": {"AXRole": {"value": "AXWindow"}, "AXChildren": children}}) is None


def test_an_error_of_the_system_call_gives_no_part() -> None:
    assert copied({"root": {"AXRole": {"value": "AXWindow"}}}, CANNOT_COMPLETE) is None
