from __future__ import annotations

from calendar import monthrange
from collections.abc import Callable
from dataclasses import dataclass, field
from datetime import date, timedelta

from office_mcp.shared.events import Key
from office_mcp.shared.node import Node

DAYS = ("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday")
UNITS = ("day", "week", "month", "year")
MONTHS = (
    "January",
    "February",
    "March",
    "April",
    "May",
    "June",
    "July",
    "August",
    "September",
    "October",
    "November",
    "December",
)


@dataclass
class FakeRepeat:
    start: date = date(2026, 11, 17)
    on: bool = False
    unit: str = "week"
    interval: str = "1"
    days: set[int] = field(default_factory=set)
    until: date = date(2027, 5, 18)
    month: date | None = None
    late_looks: int = 0
    redraws: int = 0
    keeps_until: bool = False

    def turn_on(self, start: date) -> None:
        self.on, self.start, self.days = True, start, {start.weekday()}
        self.until = start + timedelta(days=182)
        self.late_looks = 2

    def pattern(self) -> str:
        if self.unit == "week":
            names = [DAYS[number] for number in sorted(self.days)]
            if len(names) > 2:
                return f"every {', '.join(names[:-1])}, and {names[-1]}"
            return f"every {' and '.join(names)}"
        if self.unit == "month":
            return f"on day {self.start.day} of every month"
        return "every day" if self.unit == "day" else f"every {MONTHS[self.start.month - 1]}"

    def nodes(self) -> list[Node]:
        toggle = Node(
            role="AXCheckBox",
            title="Make recurring",
            value="1" if self.on else "0",
            handle="repeat",
        )
        if not self.on:
            return [toggle]
        if self.late_looks:
            self.late_looks -= 1
            return [toggle]
        return [toggle, *self._boxes(), *self._toggles(), *self._end()]

    def controls(self) -> dict[str, Callable[[], None]]:
        day_controls = {
            f"repeat-day:{number}": self._day_control(number) for number in range(len(DAYS))
        }
        return {
            **day_controls,
            "repeat-until": self._open_month,
            "repeat-next": lambda: self._turn(1),
            "repeat-previous": lambda: self._turn(-1),
        }

    def key(self, key: Key) -> None:
        step = {Key.DOWN: 1, Key.UP: -1}.get(key, 0)
        self.unit = UNITS[min(max(UNITS.index(self.unit) + step, 0), len(UNITS) - 1)]

    def press(self, handle: str) -> None:
        kind, _, target = handle.partition(":")
        if kind == "repeat-pick":
            self.until = self.until if self.keeps_until else date.fromisoformat(target)
            self.month = None
        else:
            self.controls()[handle]()

    def _boxes(self) -> list[Node]:
        return [
            Node(role="AXComboBox", title="Interval", value=self.interval, handle="repeat-count"),
            Node(role="AXComboBox", title="Unit of time", value=self.unit, handle="repeat-unit"),
        ]

    def _toggles(self) -> list[Node]:
        if self.unit != "week":
            return []
        if self.redraws:
            self.redraws -= 1
            return []
        return [
            Node(
                role="AXStaticText",
                value=name[0],
                dom_id=name,
                classes=("is-checked",) if number in self.days else (),
                handle=f"repeat-day:{number}",
            )
            for number, name in enumerate(DAYS)
        ]

    def _end(self) -> list[Node]:
        ends = f"{MONTHS[self.until.month - 1][:3]} {self.until.day}, {self.until.year}"
        shown = [self._button(f"Occurs {self.pattern()} until {ends}", "repeat-until")]
        return [*shown, *self._calendar(self.month)] if self.month is not None else shown

    def _calendar(self, month: date) -> list[Node]:
        name = f"{MONTHS[month.month - 1]} {month.year}"
        days = [
            self._button(
                f"{number}, {MONTHS[month.month - 1]}, {month.year}",
                f"repeat-pick:{month.replace(day=number)}",
            )
            for number in range(1, monthrange(month.year, month.month)[1] + 1)
        ]
        return [
            self._button(f"{name}, select to change the month", "repeat-month"),
            self._button("Go to previous month", "repeat-previous"),
            self._button("Go to next month", "repeat-next"),
            *days,
        ]

    @staticmethod
    def _button(label: str, handle: str) -> Node:
        return Node(role="AXButton", title=label, handle=handle)

    def _day_control(self, number: int) -> Callable[[], None]:
        def act() -> None:
            self.days ^= {number}
            self.redraws = 1

        return act

    def _open_month(self) -> None:
        self.month = self.until.replace(day=1)

    def _turn(self, step: int) -> None:
        assert self.month is not None
        moved = self.month.year * 12 + self.month.month - 1 + step
        self.month = date(moved // 12, moved % 12 + 1, 1)
