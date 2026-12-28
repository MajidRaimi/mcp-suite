from __future__ import annotations

import pytest
from fakes.clock import fake_waiter
from fakes.p3_compose import FakeCompose, FakeDraft

from office_mcp.features.outlook.compose.gateway import (
    AlertSheet,
    ComposeSurface,
    RecipientField,
)
from office_mcp.features.outlook.compose.session import AFTER_BODY, FAIL_POINTS, ComposeSession
from office_mcp.shared.errors import (
    ComposeError,
    SendRefusedError,
    UiTimeoutError,
    error_text,
)
from office_mcp.shared.node import Node


def fill(session: ComposeSession) -> None:
    session.require_empty_body()
    session.fill(
        ((RecipientField.TO, ("jane@example.com",)),),
        "[mcp-suite test] abort",
        "This must never be sent.",
    )
    session.commit()


@pytest.mark.parametrize("point", FAIL_POINTS)
def test_fail_at_discards_without_pressing_send(point: str) -> None:
    compose = FakeCompose()

    with (
        pytest.raises(ComposeError, match=point) as caught,
        ComposeSession(compose, compose.open_new, fake_waiter(), fail_at=point) as session,
    ):
        fill(session)

    assert compose.send_presses == 0
    assert compose.discards == 1
    assert compose.open == []
    assert "a copy is in Deleted Items" in error_text(caught.value)


def test_unknown_fail_point_is_refused() -> None:
    compose = FakeCompose()

    with pytest.raises(ComposeError, match="fail_at"):
        ComposeSession(compose, compose.open_new, fake_waiter(), fail_at="halfway")


def test_commit_presses_send_only_once() -> None:
    compose = FakeCompose(close_on_send=False)

    with (
        pytest.raises(ComposeError, match="already pressed"),
        ComposeSession(compose, compose.open_new, fake_waiter()) as session,
    ):
        session.commit()
        session.commit()

    assert compose.send_presses == 1
    assert compose.discards == 0


def test_open_failure_discards_a_late_compose_window() -> None:
    compose = FakeCompose(open_error=UiTimeoutError("no window in time"), stray_on_error=True)

    with (
        pytest.raises(UiTimeoutError) as caught,
        ComposeSession(compose, compose.open_new, fake_waiter()),
    ):
        pytest.fail("the body must not run")

    assert compose.discards == 1
    assert compose.open == []
    assert "a copy is in Deleted Items" in error_text(caught.value)


def test_failed_discard_is_reported() -> None:
    compose = FakeCompose(
        discard_error=UiTimeoutError("the unsent draft did not close after Discard")
    )

    with (
        pytest.raises(ComposeError) as caught,
        ComposeSession(compose, compose.open_new, fake_waiter(), fail_at=AFTER_BODY) as s,
    ):
        fill(s)

    text = error_text(caught.value)
    assert "could not be discarded" in text
    assert "close it in Outlook without sending" in text
    assert compose.send_presses == 0


def test_observe_requires_a_commit() -> None:
    compose = FakeCompose()

    with (
        pytest.raises(ComposeError, match="not pressed"),
        ComposeSession(compose, compose.open_new, fake_waiter()) as session,
    ):
        session.observe()

    assert compose.discards == 1


def test_open_failure_leaves_a_late_compose_that_holds_text() -> None:
    compose = FakeCompose(
        open_error=UiTimeoutError("no window in time"),
        stray_on_error=True,
        stray_subject="Owner draft",
    )

    with (
        pytest.raises(UiTimeoutError) as caught,
        ComposeSession(compose, compose.open_new, fake_waiter()),
    ):
        pytest.fail("the body must not run")

    assert compose.discards == 0
    assert len(compose.open) == 1
    assert "could not be proven" in error_text(caught.value)


def test_open_failure_with_two_late_composes_discards_neither() -> None:
    compose = FakeCompose(open_error=UiTimeoutError("no window in time"), stray_on_error=True)

    def open_two() -> ComposeSurface:
        compose.open.append(ComposeSurface(handle="owner", window="owner", inline=False))
        return compose.open_new()

    with (
        pytest.raises(UiTimeoutError) as caught,
        ComposeSession(compose, open_two, fake_waiter()),
    ):
        pytest.fail("the body must not run")

    assert compose.discards == 0
    assert len(compose.open) == 2
    assert "could not be proven" in error_text(caught.value)


def draft_session(compose: FakeCompose, fail_at: str | None = None) -> ComposeSession:
    return ComposeSession(
        compose,
        lambda: compose.show_draft(FakeDraft()),
        fake_waiter(),
        fail_at=fail_at,
        owned=False,
    )


@pytest.mark.parametrize("point", FAIL_POINTS)
def test_a_draft_that_existed_before_is_never_discarded_on_an_error(point: str) -> None:
    compose = FakeCompose()

    with (
        pytest.raises(ComposeError, match=point) as caught,
        draft_session(compose, fail_at=point) as session,
    ):
        session.fill((), "Office check", "More")
        session.commit()

    assert compose.discards == 0
    assert "should still be in Drafts" in error_text(caught.value)


def test_a_refused_send_of_an_old_draft_only_closes_the_alert() -> None:
    alert = AlertSheet("No label", ("Cancel",), Node(role="AXSheet", handle="alert"))
    compose = FakeCompose(alert_after_send=alert)

    with pytest.raises(SendRefusedError) as caught, draft_session(compose) as session:
        session.commit()
        session.observe()

    assert "alert:Cancel" in compose.calls
    assert compose.discards == 0
    assert "should still be in Drafts" in error_text(caught.value)


def test_a_late_window_is_not_discarded_while_a_draft_is_opened() -> None:
    compose = FakeCompose(open_error=UiTimeoutError("no window in time"), stray_on_error=True)

    with (
        pytest.raises(UiTimeoutError),
        ComposeSession(compose, compose.open_new, fake_waiter(), owned=False),
    ):
        pytest.fail("the draft did not open")

    assert compose.discards == 0


def test_a_saved_mail_is_not_discarded_by_a_later_error() -> None:
    compose = FakeCompose()

    with (
        pytest.raises(ComposeError, match="after saving"),
        ComposeSession(compose, compose.open_new, fake_waiter()) as session,
    ):
        session.save()
        raise ComposeError("after saving")

    assert compose.saves == 1
    assert compose.discards == 0
