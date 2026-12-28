from __future__ import annotations

from importlib import import_module
from typing import Any, Protocol

from office_mcp.shared.ax import AX_SUCCESS, AxApp, as_bool
from office_mcp.shared.errors import ActionNotVerifiedError
from office_mcp.shared.waiting import Waiter

SIZE = "AXSize"
WINDOW = "AXWindow"
MAX_CLIMB = 60
FULL_SCREEN = "AXFullScreen"
STEP = 1.0
SETTLE_SECONDS = 0.15
PUT_BACK_WAIT = 2.0
NOT_PUT_BACK = "the Teams window did not go back to its size; it is one point narrower than before"

Size = tuple[float, float]


class SizeCodec(Protocol):
    def decode(self, value: object) -> Size | None: ...

    def encode(self, size: Size) -> object: ...


class QuartzSizes:
    def decode(self, value: object) -> Size | None:
        services = self._services()
        found, size = services.AXValueGetValue(value, services.kAXValueCGSizeType, None)
        return (float(size.width), float(size.height)) if found else None

    def encode(self, size: Size) -> object:
        services = self._services()
        encoded: object = services.AXValueCreate(services.kAXValueCGSizeType, size)
        return encoded

    @staticmethod
    def _services() -> Any:
        return import_module("ApplicationServices")


class WindowNudge(Protocol):
    def nudge(self, element: object) -> bool: ...


class AxWindowNudge:
    def __init__(self, app: AxApp, waiter: Waiter, sizes: SizeCodec) -> None:
        self._app = app
        self._waiter = waiter
        self._sizes = sizes

    def nudge(self, element: object) -> bool:
        window = self._window_of(element)
        if window is None or as_bool(self._app.attribute(window, FULL_SCREEN)) is True:
            return False
        before = self._size(window)
        if before is None:
            return False
        try:
            changed = self._resize(window, (before[0] - STEP, before[1]))
            self._waiter.sleep(SETTLE_SECONDS)
        finally:
            self._put_back(window, before)
        return changed

    def _window_of(self, element: object) -> object | None:
        current: object | None = element
        for _ in range(MAX_CLIMB):
            if current is None or self._app.text(current, "AXRole") == WINDOW:
                return current
            current = self._app.attribute(current, "AXParent")
        return None

    def _size(self, window: object) -> Size | None:
        value = self._app.attribute(window, SIZE)
        return None if value is None else self._sizes.decode(value)

    def _resize(self, window: object, size: Size) -> bool:
        return self._app.backend.set(window, SIZE, self._sizes.encode(size)) == AX_SUCCESS

    def _put_back(self, window: object, size: Size) -> None:
        def is_back() -> bool:
            if self._size(window) == size:
                return True
            self._resize(window, size)
            return self._size(window) == size

        self._waiter.require(is_back, lambda: ActionNotVerifiedError(NOT_PUT_BACK), PUT_BACK_WAIT)
