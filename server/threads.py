"""Runs the tools in threads.

FastMCP calls a normal function on its event loop, so one slow search or analysis
would hold up every other caller. Tools of several workers run at the same time.
"""

from __future__ import annotations

import functools
import inspect
from typing import Any

import anyio
from mcp.server.fastmcp import FastMCP


class ThreadedMCP(FastMCP):
    """FastMCP whose synchronous tools do not block each other."""

    def add_tool(self, fn: Any, *args: Any, **kwargs: Any) -> None:
        super().add_tool(fn if inspect.iscoroutinefunction(fn) else _in_thread(fn), *args, **kwargs)


def _in_thread(fn: Any) -> Any:
    @functools.wraps(fn)
    async def call(**kwargs: Any) -> Any:
        return await anyio.to_thread.run_sync(functools.partial(fn, **kwargs))

    return call
