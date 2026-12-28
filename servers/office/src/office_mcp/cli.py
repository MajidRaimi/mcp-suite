from __future__ import annotations

import argparse
import functools
import inspect
import io
import json
import operator
import sys
import types
from collections.abc import Callable, Sequence
from dataclasses import dataclass
from enum import Enum
from pathlib import Path
from typing import Any, Literal, NoReturn, Union, get_args, get_origin, get_type_hints

from mcp.server.mcpserver.exceptions import ToolError

from office_mcp.bootstrap import BootstrapRequest, run_bootstrap
from office_mcp.container import Container, all_specs, build_container, require_known_names
from office_mcp.shared.errors import OfficeError, ToolDisabledError
from office_mcp.shared.registry import ToolSpec
from office_mcp.shared.settings import Settings

AddParser = Callable[..., argparse.ArgumentParser]
Convert = Callable[[str], object]
TOOL = "tool"
BOOTSTRAP = "persona-bootstrap"
SCALARS: tuple[type, ...] = (str, int, float)
SWITCH_WORDS = {"true": True, "false": False}
ALIASES = {
    "office_status": "status",
    "outlook_folders": "folders",
    "outlook_conversations": "mail",
    "outlook_read": "read-mail",
    "teams_chats": "chats",
    "teams_read": "read-chat",
    "teams_needs_reply": "needs-reply",
}
LEGACY_FLAGS = {"outlook_read": (("--mark-read", "keep_unread"),)}
OPTIONAL_POSITIONALS = {"outlook_search": ("query",), "outlook_save_attachment": ("name",)}
DISABLED = (
    "{name} is turned off here; enable it with OFFICE_MCP_TOOLS, OFFICE_MCP_EXPERIMENTAL or "
    "OFFICE_MCP_DISABLED_TOOLS (OFFICE_MCP_READ_ONLY=true hides every write tool)"
)


def command_name(spec: ToolSpec) -> str:
    return spec.name.replace("_", "-")


def flag(name: str) -> str:
    return "--" + name.replace("_", "-")


def json_object(text: str) -> dict[str, bool | str]:
    value = json.loads(text)
    if not isinstance(value, dict):
        raise ValueError("not a JSON object")
    if not all(isinstance(part, bool | str) for part in value.values()):
        raise ValueError("not only texts and switches")
    return value


def switch_or_number(text: str) -> bool | int:
    switch = SWITCH_WORDS.get(text.strip().lower())
    return int(text) if switch is None else switch


SPECIAL: dict[object, Convert] = {
    dict[str, bool | str]: json_object,
    bool | int: switch_or_number,
}


@dataclass(frozen=True)
class Reader:
    convert: Convert
    choices: tuple[object, ...] | None = None


def without_none(hint: object) -> object:
    if get_origin(hint) not in (Union, types.UnionType):
        return hint
    members = tuple(member for member in get_args(hint) if member is not type(None))
    return functools.reduce(operator.or_, members)


def reader_for(name: str, hint: object) -> Reader:
    if get_origin(hint) is Literal:
        return literal_reader(hint)
    if isinstance(hint, type) and issubclass(hint, Enum):
        return Reader(hint, tuple(hint))
    if isinstance(hint, type) and hint in SCALARS:
        return Reader(hint)
    if hint in SPECIAL:
        return Reader(SPECIAL[hint])
    raise TypeError(f"unsupported parameter {name}: {hint!r}")


def literal_reader(hint: object) -> Reader:
    choices = get_args(hint)
    kinds = {type(choice) for choice in choices}
    if len(kinds) != 1 or next(iter(kinds)) not in SCALARS:
        raise TypeError(f"unsupported literal {hint!r}")
    return Reader(next(iter(kinds)), choices)


def add_list(
    parser: argparse.ArgumentParser, name: str, hint: object, default: object, required: bool
) -> None:
    (item,) = get_args(hint) or (str,)
    reader = reader_for(name, item)
    parser.add_argument(
        flag(name),
        dest=name,
        action="append",
        type=reader.convert,
        choices=reader.choices,
        required=required,
        default=None if required else default,
        metavar=name.upper(),
    )


def add_bool(parser: argparse.ArgumentParser, name: str, default: object, required: bool) -> None:
    parser.add_argument(
        flag(name),
        dest=name,
        action=argparse.BooleanOptionalAction,
        required=required,
        default=None if required else default,
    )


def add_scalar(
    parser: argparse.ArgumentParser, name: str, reader: Reader, default: object, required: bool
) -> None:
    if required:
        parser.add_argument(name, type=reader.convert, choices=reader.choices)
        return
    parser.add_argument(
        flag(name), dest=name, type=reader.convert, choices=reader.choices, default=default
    )


def add_parameter(
    parser: argparse.ArgumentParser, name: str, hint: object, default: object
) -> None:
    required = default is inspect.Parameter.empty
    base = without_none(hint)
    if base is bool:
        add_bool(parser, name, default, required)
    elif get_origin(base) is list:
        add_list(parser, name, base, default, required)
    else:
        add_scalar(parser, name, reader_for(name, base), default, required)


def add_legacy_flags(parser: argparse.ArgumentParser, spec: ToolSpec) -> None:
    for legacy, dest in LEGACY_FLAGS.get(spec.name, ()):
        parser.add_argument(legacy, dest=dest, action="store_false", help=argparse.SUPPRESS)


def summary(description: str) -> str:
    return description.split(". ")[0].replace("%", "%%")


def add_tool(add_parser: AddParser, spec: ToolSpec) -> None:
    alias = ALIASES.get(spec.name)
    parser = add_parser(
        command_name(spec), aliases=[alias] if alias else [], help=summary(spec.description)
    )
    hints = get_type_hints(spec.function)
    positionals = OPTIONAL_POSITIONALS.get(spec.name, ())
    for name, parameter in inspect.signature(spec.function).parameters.items():
        if name in positionals:
            parser.add_argument(name, nargs="?", default=parameter.default)
            continue
        add_parameter(parser, name, hints[name], parameter.default)
    add_legacy_flags(parser, spec)
    parser.set_defaults(**{TOOL: spec.name})


def add_bootstrap(add_parser: AddParser) -> None:
    parser = add_parser(BOOTSTRAP, help="Collect writing statistics from sent mail and read chats")
    parser.add_argument("--emails", type=int, default=40)
    parser.add_argument("--chats", type=int, default=15)
    parser.add_argument("--per-chat", dest="per_chat", type=int, default=20)
    parser.add_argument("--out", type=Path, default=Path("~/.config/office-mcp"))
    parser.add_argument("--keep-corpus", dest="keep_corpus", action="store_true")
    parser.set_defaults(**{TOOL: BOOTSTRAP})


def build_parser(specs: Sequence[ToolSpec]) -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="office", description="Run the office MCP tools")
    commands = parser.add_subparsers(dest="command", required=True)
    for spec in specs:
        add_tool(commands.add_parser, spec)
    add_bootstrap(commands.add_parser)
    return parser


def owner_address(container: Container) -> Callable[[], str | None]:
    def address() -> str | None:
        return container.settings.owner_email or container.outlook.get().gateway.account()

    return address


def bootstrap(container: Container, arguments: dict[str, Any]) -> object:
    request = BootstrapRequest(
        emails=arguments["emails"],
        chats=arguments["chats"],
        per_chat=arguments["per_chat"],
        out=arguments["out"],
        keep_corpus=arguments["keep_corpus"],
    )
    return run_bootstrap(
        request,
        container.runner,
        container.mail.get,
        container.teams_reading.get,
        owner_address(container),
    )


def run_tool(container: Container, spec: ToolSpec, arguments: dict[str, Any]) -> object:
    if not container.settings.tool_policy.allows(spec):
        raise ToolDisabledError(DISABLED.format(name=spec.name))
    return spec.function(**arguments)


def dispatch(container: Container, specs: Sequence[ToolSpec], arguments: dict[str, Any]) -> object:
    arguments.pop("command")
    name = arguments.pop(TOOL)
    if name == BOOTSTRAP:
        return bootstrap(container, arguments)
    spec = next(spec for spec in specs if spec.name == name)
    return run_tool(container, spec, arguments)


def fail(error: Exception) -> NoReturn:
    print(json.dumps({"error": str(error)}, ensure_ascii=False))
    raise SystemExit(1) from error


def main(argv: list[str] | None = None) -> None:
    if isinstance(sys.stdout, io.TextIOWrapper):
        sys.stdout.reconfigure(errors="backslashreplace")
    try:
        container = build_container(Settings.from_env())
        specs = all_specs(container)
        require_known_names(specs, container)
    except OfficeError as error:
        fail(error)
    arguments = vars(build_parser(specs).parse_args(argv))
    try:
        result = dispatch(container, specs, arguments)
    except (OfficeError, ToolError, OSError) as error:
        fail(error)
    print(json.dumps(result, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
