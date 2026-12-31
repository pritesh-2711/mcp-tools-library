"""MCP server definition for the research assistant tools hub."""

from .config import settings
from .quiet import hide_false_alarms
from .threads import ThreadedMCP
from .tools import register_tools

# An uploaded file comes in one message, as base64: the app takes files up to 50 MB
_MAX_REQUEST_BYTES = 72 * 1024 * 1024

hide_false_alarms()
mcp = ThreadedMCP(
    settings.mcp_server_name,
    host=settings.mcp_host,
    port=settings.mcp_port,
    max_request_body_size=_MAX_REQUEST_BYTES,
)
register_tools(mcp)
