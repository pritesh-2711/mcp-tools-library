"""Tools of several callers run at the same time."""

import asyncio
import json
import time

from server.threads import ThreadedMCP


def test_slow_tools_do_not_wait_for_each_other() -> None:
    mcp = ThreadedMCP("test")

    @mcp.tool()
    def slow(seconds: float, note: str = "x") -> dict:
        """Wait."""
        time.sleep(seconds)
        return {"note": note}

    async def run() -> float:
        tool = (await mcp.list_tools())[0]
        assert tool.description == "Wait." and tool.inputSchema["required"] == ["seconds"]
        begun = time.perf_counter()
        results = await asyncio.gather(*(mcp.call_tool("slow", {"seconds": 0.3, "note": str(i)}) for i in range(4)))
        assert "3" in str(results[3]), json.dumps(str(results[3]))
        return time.perf_counter() - begun

    assert asyncio.run(run()) < 0.8
