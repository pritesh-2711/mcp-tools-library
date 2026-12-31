"""MCP server definition for the research assistant tools hub."""

from .config import settings
from .threads import ThreadedMCP
from .tools import register_tools

mcp = ThreadedMCP(
    settings.mcp_server_name,
    host=settings.mcp_host,
    port=settings.mcp_port,
)
register_tools(mcp)
