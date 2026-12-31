"""Keeps a false alarm of the MCP package out of the log.

When a client leaves, the package closes the stream that waits for messages to it
and then reports the closed stream as an error, with a long traceback. Nothing is
wrong. Every other error is still logged.
"""

from __future__ import annotations

import logging

import anyio


class _NoFalseAlarm(logging.Filter):
    def filter(self, record: logging.LogRecord) -> bool:
        error = record.exc_info[1] if record.exc_info else None
        return not (isinstance(error, anyio.ClosedResourceError) and "standalone SSE writer" in record.getMessage())


def hide_false_alarms() -> None:
    logging.getLogger("mcp.server.streamable_http").addFilter(_NoFalseAlarm())
