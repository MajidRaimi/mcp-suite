from __future__ import annotations

from collections import deque
from collections.abc import Callable
from dataclasses import dataclass

from office_mcp.shared.ax import AxApp, as_sequence


@dataclass(frozen=True, eq=False)
class Trail:
    element: object
    above: Trail | None = None

    def holds(self, app: AxApp, element: object) -> bool:
        step: Trail | None = self
        while step is not None:
            if app.same(element, step.element):
                return True
            step = step.above
        return False


def children_off_trail(app: AxApp, children: object, trail: Trail) -> list[object]:
    return [child for child in as_sequence(children) if not trail.holds(app, child)]


def find(
    app: AxApp,
    root: object,
    matches: Callable[[object], bool],
    max_depth: int = 30,
    prune: Callable[[object], bool] | None = None,
) -> object | None:
    found = find_all(app, root, matches, max_depth, prune, limit=1)
    return found[0] if found else None


def find_all(
    app: AxApp,
    root: object,
    matches: Callable[[object], bool],
    max_depth: int = 30,
    prune: Callable[[object], bool] | None = None,
    limit: int = 500,
) -> list[object]:
    found: list[object] = []
    queue: deque[tuple[Trail, int]] = deque([(Trail(root), 0)])
    while queue and len(found) < limit:
        trail, depth = queue.popleft()
        element = trail.element
        if matches(element):
            found.append(element)
        if depth >= max_depth or (prune is not None and prune(element)):
            continue
        children = children_off_trail(app, app.attribute(element, "AXChildren"), trail)
        queue.extend((Trail(child, trail), depth + 1) for child in children)
    return found


def by_role_and_label(app: AxApp, role: str, label: str) -> Callable[[object], bool]:
    def matches(element: object) -> bool:
        if app.text(element, "AXRole") != role:
            return False
        return element_label(app, element) == label

    return matches


def element_label(app: AxApp, element: object) -> str:
    for name in ("AXTitle", "AXDescription", "AXHelp"):
        text = " ".join(app.text(element, name).split())
        if text:
            return text
    return ""
