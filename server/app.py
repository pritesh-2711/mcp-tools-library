"""MCP server definition for the research assistant tools hub."""

from .config import settings
from .quiet import hide_false_alarms
from .threads import ThreadedMCP
from .tools import register_tools

hide_false_alarms()
mcp = ThreadedMCP(
    settings.mcp_server_name,
    host=settings.mcp_host,
    port=settings.mcp_port,
)
register_tools(mcp)
