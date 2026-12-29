from __future__ import annotations

from collections.abc import Callable, Iterable, Sequence
from dataclasses import dataclass
from importlib import import_module
from typing import Any, Protocol

from office_mcp.shared.ax import AX_SUCCESS, AxApp, AxBackend, PyObjCBackend, as_int, as_sequence
from office_mcp.shared.node import Node
from office_mcp.shared.snapshot import SNAPSHOT_ATTRIBUTES, node_from_values

HISERVICES = (
    "/System/Library/Frameworks/ApplicationServices.framework/Frameworks/HIServices.framework"
)
COPY_HIERARCHY = "AXUIElementCopyHierarchy"
COPY_SIGNATURE = b"i^{__AXUIElement=}^{__CFArray=}^{__CFDictionary=}^@"
COPY_METADATA = {"arguments": {3: {"type_modifier": b"o", "already_cfretained": True}}}
ROLE = "AXRole"
CHILDREN = "AXChildren"
VALUE_OF = "{}.value"
COUNT_OF = "{}.count"

Values = Sequence[object]


@dataclass(frozen=True)
class CopiedPart:
    known: dict[object, Values]
    elsewhere: tuple[object, ...] = ()


class PartCopier(Protocol):
    def copy(self, element: object) -> CopiedPart | None: ...


class HierarchyCopier:
    def __init__(self, call: Callable[..., tuple[int, Any]]) -> None:
        self._call = call

    def copy(self, element: object) -> CopiedPart | None:
        code, answer = self._call(element, SNAPSHOT_ATTRIBUTES, None, None)
        if code != AX_SUCCESS or answer is None:
            return None
        elements = list(answer.allKeys())
        described = answer.objectsForKeys_notFoundMarker_(elements, {})
        columns = [column(described, VALUE_OF.format(name)) for name in SNAPSHOT_ATTRIBUTES]
        if is_cut_short(columns[-1], column(described, COUNT_OF.format(CHILDREN))):
            return None
        rows = zip(elements, zip(*columns, strict=True), strict=True)
        found = [(item, values, isinstance(values[0], str)) for item, values in rows]
        return CopiedPart(
            known={item: values for item, values, complete in found if complete},
            elsewhere=tuple(item for item, _, complete in found if not complete),
        )


def column(described: Any, path: str) -> list[object]:
    return list(described.valueForKeyPath_(path))


def is_cut_short(children: Iterable[object], counts: Iterable[object]) -> bool:
    return any(
        (total := as_int(count)) is not None and total != len(list(as_sequence(listed)))
        for listed, count in zip(children, counts, strict=True)
    )


def system_copier(backend: AxBackend) -> PartCopier | None:
    if not isinstance(backend, PyObjCBackend):
        return None
    objc = import_module("objc")
    bundle = import_module("Foundation").NSBundle.bundleWithPath_(HISERVICES)
    found: dict[str, Any] = {}
    if bundle is not None:
        wanted = [(COPY_HIERARCHY, COPY_SIGNATURE, "", COPY_METADATA)]
        objc.loadBundleFunctions(bundle, found, wanted, True)
    call = found.get(COPY_HIERARCHY)
    return HierarchyCopier(call) if call is not None else None


class WholeTrees:
    def __init__(self, app: AxApp, copier: PartCopier | None) -> None:
        self._app = app
        self._copier = copier

    def build(self, element: object) -> Node:
        known = self._copied(element)
        if known is None:
            return self._app.snapshot(element)
        return TreeBuilder(known, self._app.snapshot).build(element)

    def _copied(self, root: object) -> dict[object, Values] | None:
        if self._copier is None:
            return None
        known: dict[object, Values] = {}
        waiting = [root]
        while waiting:
            element = waiting.pop()
            if element in known:
                continue
            part = self._copier.copy(element)
            if part is None or element not in part.known:
                return None
            known.update(part.known)
            waiting.extend(part.elsewhere)
        return known


class TreeBuilder:
    def __init__(self, known: dict[object, Values], read: Callable[[object], Node]) -> None:
        self._known = known
        self._read = read
        self._placed: set[object] = set()

    def build(self, element: object) -> Node:
        self._placed.add(element)
        values = self._known.get(element)
        if values is None:
            return self._read(element)
        children = tuple(
            self.build(child) for child in as_sequence(values[-1]) if child not in self._placed
        )
        return node_from_values(values, element, children)
