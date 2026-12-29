from __future__ import annotations

from dataclasses import dataclass, replace
from typing import TYPE_CHECKING

from office_mcp.features.teams.header import chat_header, open_thread_id
from office_mcp.features.teams.patience import Patience
from office_mcp.features.teams.rail import TeamsApp, is_selected, rail_button, selected_app
from office_mcp.features.teams.ready import (
    RENEWAL_GRACE,
    await_rail,
    confirm_enhanced,
    enhanced_now,
    renew_tree,
)
from office_mcp.shared.cleanup import CleanupStack
from office_mcp.shared.errors import ElementNotFoundError, UiTimeoutError
from office_mcp.shared.focus import FocusOutcome, ForegroundSession
from office_mcp.shared.node import Node
from office_mcp.shared.scope import ScopeOptions

if TYPE_CHECKING:
    from office_mcp.features.teams.driver import TeamsDriver

RESTORE_ENHANCED = "restore the Teams accessibility mode"
GIVE_FOCUS_BACK = "give the front back"
RESTORE_VIEW = "restore the Teams view"
CLOSE_POPUPS = "close Teams menus"
NO_RAIL_VIEW = "Teams showed a page before that has no button on the rail; open it again by hand"
NO_CHAT_BEFORE = "no chat was open before, and Teams now shows one"
TURN_WAIT = 2.0
TURN_POLL = 0.03
CHAT_PANE_WAIT = 4.0


@dataclass(frozen=True)
class TeamsView:
    app: TeamsApp | None
    thread_id: str | None
    title: str = ""

    @classmethod
    def of(cls, root: Node) -> TeamsView:
        app = selected_app(root)
        thread_id = open_thread_id(root) if app is TeamsApp.CHAT else None
        return cls(app=app, thread_id=thread_id, title=root.title)

    def shown_in(self, root: Node) -> bool:
        current = TeamsView.of(root)
        if self.app is None:
            return current.app is None and current.title == self.title
        return current.app is self.app and current.thread_id == self.thread_id


class TeamsScope:
    def __init__(self, driver: TeamsDriver, options: ScopeOptions) -> None:
        self._driver = driver
        self._options = options
        self._session: ForegroundSession | None = None
        self._renewed_at: int | None = None
        self.cleanup = CleanupStack()

    def __enter__(self) -> TeamsScope:
        self.cleanup.__enter__()
        try:
            self._enter()
        except BaseException as error:
            self.cleanup.__exit__(type(error), error, error.__traceback__)
            raise
        return self

    def __exit__(self, *exc: object) -> None:
        error = exc[1] if len(exc) > 1 and isinstance(exc[1], BaseException) else None
        self.cleanup.__exit__(type(error) if error is not None else None, error, None)

    def ensure_front(self) -> None:
        if self._session is None:
            self._start_session()
            return
        self._session.ensure_front()

    @property
    def focus(self) -> FocusOutcome:
        return self._session.outcome if self._session is not None else FocusOutcome.NOT_NEEDED

    def show_app(self, app: TeamsApp) -> Node:
        root = self._driver.gateway.snapshot()
        if selected_app(root) is app:
            return root
        return Patience(self._driver.gateway, self._driver.waiter).reach(
            lambda current: self._press_rail(current, app),
            lambda current: current if selected_app(current) is app else None,
            lambda: UiTimeoutError(f"Teams did not switch to {app.name.title()} in time"),
            root,
        )

    def _enter(self) -> None:
        driver = self._driver
        previous = enhanced_now(driver.app)
        self.cleanup.push(RESTORE_ENHANCED, lambda: self._restore_enhanced(previous))
        confirm_enhanced(driver.app, driver.waiter)
        root = self._first_look()
        driver.refuse_unfinished(root)
        self._renewed_at = driver.presses()
        view = TeamsView.of(root)
        driver.gateway.close_popups()
        if self._options.restore_view:
            self.cleanup.push(RESTORE_VIEW, lambda: self._restore(view))
        self.cleanup.push(CLOSE_POPUPS, self._close_popups)

    def _first_look(self) -> Node:
        driver = self._driver
        renew_tree(driver.app, driver.waiter)
        renewed_at = driver.waiter.clock()
        if self._options.foreground:
            self._start_session()
        root = await_rail(driver.app, driver.gateway, driver.waiter)
        header = chat_header(root)
        if header is None:
            return root
        driver.waiter.sleep(max(0.0, renewed_at + RENEWAL_GRACE - driver.waiter.clock()))
        if driver.gateway.look(header).dom_id == header.dom_id:
            return root
        driver.renew_and_wait()
        return driver.gateway.snapshot()

    def _start_session(self) -> None:
        driver = self._driver
        session = ForegroundSession(driver.workspace, driver.app, driver.waiter, driver.focus)
        session.__enter__()
        self._session = session
        self.cleanup.push(GIVE_FOCUS_BACK, session.__exit__)

    def _press_rail(self, root: Node, app: TeamsApp) -> None:
        left = selected_app(root)
        if left is app:
            return
        button = rail_button(root, app)
        if button is None:
            raise ElementNotFoundError(f"the Teams rail has no {app.name.title()} button")
        gateway = self._driver.gateway
        gateway.press(button)
        previous = rail_button(root, left) if left is not None else None
        if previous is not None:
            keen = replace(self._driver.waiter, poll=TURN_POLL)
            keen.until(lambda: not is_selected(gateway.look(previous)), TURN_WAIT)

    def _restore(self, view: TeamsView) -> None:
        self._renew_after_presses()
        if view.shown_in(self._driver.gateway.snapshot()):
            return
        if view.app is None:
            raise ElementNotFoundError(NO_RAIL_VIEW)
        self.show_app(view.app)
        if view.app is not TeamsApp.CHAT:
            return
        shown = self._shown_thread()
        if shown == view.thread_id:
            return
        if view.thread_id is None:
            raise ElementNotFoundError(NO_CHAT_BEFORE)
        row = self._driver.opener.find_self(view.thread_id)
        if row is None:
            raise ElementNotFoundError("the chat that was open before is no longer in the list")
        self._driver.opener.show_row(row)

    def _shown_thread(self) -> str | None:
        return self._driver.waiter.until(
            lambda: open_thread_id(self._driver.gateway.snapshot()), CHAT_PANE_WAIT
        )

    def _renew_after_presses(self) -> None:
        presses = self._driver.presses()
        if presses is None or presses != self._renewed_at:
            self._driver.renew_and_wait()
            self._renewed_at = presses

    def _close_popups(self) -> None:
        if self._driver.presses() is not None:
            self._renew_after_presses()
        self._driver.gateway.close_popups()

    def _restore_enhanced(self, previous: bool) -> None:
        self._driver.app.set_enhanced(previous)
