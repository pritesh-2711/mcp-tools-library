"""Excel tools - live LibreOffice UNO operations covering formatting, formulas,
pivots, charts, macros, what-if analysis, and forecasting, plus read-only
profiling primitives the backend's ingestion pipeline calls directly.

Every tool is a plain function registered via `@excel_tool` (contracts.py),
which enforces the Description/Navigation Flow/Keyboard Shortcut/Args docstring
contract and builds the audit-trail metadata. `register_excel_tools()` below
re-registers each of those same functions with FastMCP - one source of truth per
tool, exposed on two registries (the internal contract registry and the MCP
server) rather than two parallel definitions.

This is a deliberate, documented exception to this codebase's "MCP tools are
stateless" principle (docs/agents.md): every Excel tool takes `workbook_id` as
its first argument, and this package's own `runtime.py` resolves that id to a
live LibreOffice session via `WorkbookSessionManager` - so the *caller* never
holds engine state, even though the MCP server process does, internally.
"""

from __future__ import annotations

import functools
from collections.abc import Callable
from typing import Any

from mcp.server.fastmcp import FastMCP

from . import charts, formatting, formulas, forecast, macros, pivots, profiling, whatif  # noqa: F401
from .contracts import ToolSpec, coerce_arguments, get_registry
from .runtime import EXCEL_LOCK


def _one_at_a_time(func: Callable[..., Any]) -> Callable[..., Any]:
    @functools.wraps(func)
    def call(*args: Any, **kwargs: Any) -> Any:
        with EXCEL_LOCK:
            return func(*args, **kwargs)

    return call


def register_excel_tools(mcp: FastMCP) -> None:
    for spec in get_registry().values():
        mcp.tool(name=spec.name)(_one_at_a_time(spec.func))


def list_tool_specs() -> list[dict[str, Any]]:
    """OpenAI-style function-calling schemas for every registered Excel tool -
    useful for testing/debugging a tool in isolation without an MCP client."""
    return [spec.openai_schema for spec in get_registry().values()]


def get_tool(name: str) -> ToolSpec:
    registry = get_registry()
    if name not in registry:
        raise KeyError(f"Unknown tool: {name!r}. Registered tools: {sorted(registry)}")
    return registry[name]


def dispatch(name: str, arguments: dict[str, Any]) -> Any:
    """Call a registered excel tool by name with keyword arguments - the same
    invocation shape any MCP client (or a test) would use."""
    spec = get_tool(name)
    return spec.func(**coerce_arguments(spec, arguments))
