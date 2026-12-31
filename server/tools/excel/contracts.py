"""Tool registry + docstring-contract enforcement.

Every Excel tool function must be registered via `@excel_tool` and documented with
the contract plan.md section 5 requires: Description / Navigation Flow / Keyboard
Shortcut / Args. This is what turns "a Python function" into something an LLM can
call by name with structured args/kwargs (never by writing code) — the decorator
builds both the human-readable audit-trail text and the OpenAI function-calling
JSON schema straight from the docstring and type hints, so there is exactly one
source of truth per tool.

The contract is enforced at import time (fail fast: a malformed tool should never
even become reachable by the agent) and re-checked in
`tests/test_tool_contract.py` as a CI doc-lint.
"""

from __future__ import annotations

import inspect
import types
import typing
from dataclasses import dataclass
from typing import Any, Callable, get_args, get_origin, get_type_hints

# Every tool module is written with modern `X | None` unions, which
# typing.get_origin() reports as types.UnionType - NOT typing.Union (that's only
# for the old typing.Optional[X]/typing.Union[X, Y] spelling). Missing this was a
# real bug: every Optional parameter's schema silently fell back to "string"
# (confirmed empirically - a live tool-calling run sent a string "true" for a
# `bool | None` parameter because that's what the broken schema told it to send).
_UNION_TYPES = (typing.Union, types.UnionType)

REQUIRED_SECTIONS = ("Description:", "Navigation Flow:", "Keyboard Shortcut:", "Args:")


@dataclass
class ToolSpec:
    name: str
    func: Callable[..., Any]
    group: str
    description: str
    navigation_flow: str
    keyboard_shortcut: str

    @property
    def openai_schema(self) -> dict[str, Any]:
        return {
            "type": "function",
            "function": {
                "name": self.name,
                "description": self.description,
                "parameters": _json_schema_for(self.func),
            },
        }


_REGISTRY: dict[str, ToolSpec] = {}


def excel_tool(*, group: str) -> Callable[[Callable[..., Any]], Callable[..., Any]]:
    """Decorator registering a function as a closed-surface Excel tool."""

    def decorator(func: Callable[..., Any]) -> Callable[..., Any]:
        doc = inspect.getdoc(func) or ""
        missing = [s for s in REQUIRED_SECTIONS if s not in doc]
        if missing:
            raise ValueError(
                f"Tool {func.__name__!r} is missing required docstring sections: {missing}. "
                "Every Excel tool must document Description / Navigation Flow / "
                "Keyboard Shortcut / Args (plan.md section 5)."
            )
        description = _extract_section(doc, "Description:", stop_at=("Navigation Flow:",))
        navigation_flow = _extract_section(doc, "Navigation Flow:", stop_at=("Keyboard Shortcut:",))
        keyboard_shortcut = _extract_section(doc, "Keyboard Shortcut:", stop_at=("Args:", "Returns:"))

        _REGISTRY[func.__name__] = ToolSpec(
            name=func.__name__,
            func=func,
            group=group,
            description=description,
            navigation_flow=navigation_flow,
            keyboard_shortcut=keyboard_shortcut,
        )
        return func

    return decorator


def _extract_section(doc: str, header: str, *, stop_at: tuple[str, ...]) -> str:
    start = doc.index(header) + len(header)
    rest = doc[start:]
    end = len(rest)
    for stop in stop_at:
        idx = rest.find(stop)
        if idx != -1:
            end = min(end, idx)
    return " ".join(rest[:end].split())


_TYPE_MAP: dict[Any, str] = {str: "string", int: "integer", float: "number", bool: "boolean"}


def _json_schema_for(func: Callable[..., Any]) -> dict[str, Any]:
    hints = get_type_hints(func)
    sig = inspect.signature(func)
    properties: dict[str, Any] = {}
    required: list[str] = []
    for param_name, param in sig.parameters.items():
        if param_name == "self":
            continue
        annotation = hints.get(param_name, str)
        properties[param_name] = _schema_for_type(annotation)
        if param.default is inspect.Parameter.empty:
            required.append(param_name)
    return {"type": "object", "properties": properties, "required": required}


def _schema_for_type(annotation: Any) -> dict[str, Any]:
    origin = get_origin(annotation)
    if origin in _UNION_TYPES:
        args = [a for a in get_args(annotation) if a is not type(None)]
        if len(args) == 1:
            return _schema_for_type(args[0])
        return {"anyOf": [_schema_for_type(a) for a in args]}
    if origin in (list, typing.List):
        item_args = get_args(annotation)
        item_type = item_args[0] if item_args else str
        return {"type": "array", "items": _schema_for_type(item_type)}
    if origin in (dict, typing.Dict):
        return {"type": "object"}
    if origin is typing.Literal:
        return {"type": "string", "enum": list(get_args(annotation))}
    return {"type": _TYPE_MAP.get(annotation, "string")}


def get_registry() -> dict[str, ToolSpec]:
    return dict(_REGISTRY)


_TRUE_STRINGS = {"true", "1", "yes"}
_FALSE_STRINGS = {"false", "0", "no"}


def _effective_scalar_type(annotation: Any) -> Any:
    """Unwrap Optional[T] (Union[T, None] or T | None) down to T; leave everything
    else as-is."""
    if get_origin(annotation) in _UNION_TYPES:
        args = [a for a in get_args(annotation) if a is not type(None)]
        if len(args) == 1:
            return _effective_scalar_type(args[0])
    return annotation


def _coerce_value(value: Any, annotation: Any) -> Any:
    if value is None or isinstance(value, bool):
        return value
    scalar_type = _effective_scalar_type(annotation)
    if scalar_type is bool and isinstance(value, str):
        lowered = value.strip().lower()
        if lowered in _TRUE_STRINGS:
            return True
        if lowered in _FALSE_STRINGS:
            return False
        return value
    if scalar_type in (int, float) and isinstance(value, str):
        try:
            return scalar_type(value)
        except ValueError:
            return value
    return value


def coerce_arguments(spec: ToolSpec, arguments: dict[str, Any]) -> dict[str, Any]:
    """Coerce JSON-decoded tool-call arguments to the types the tool function
    actually declares - e.g. a `"true"`/`"false"` string for a `bool` parameter,
    or a numeric string for an `int`/`float` parameter.

    Real tool-calling models do not reliably emit native JSON booleans/numbers for
    every parameter (observed directly: gpt-4.1-mini sent `{"bold": "true"}` for a
    bool parameter - which, uncaught, is a real bug: any non-empty Python string
    is truthy, so `{"bold": "false"}` would have silently set bold=True). This is
    the single chokepoint that closes that gap for every tool, instead of hoping
    each tool body defensively re-validates its own arguments.
    """
    hints = get_type_hints(spec.func)
    return {name: _coerce_value(value, hints.get(name, str)) for name, value in arguments.items()}
