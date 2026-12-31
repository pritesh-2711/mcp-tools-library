import logging

import anyio

import server.app  # noqa: F401  (sets the filter)


def test_only_the_false_alarm_is_hidden(caplog) -> None:
    log = logging.getLogger("mcp.server.streamable_http")
    for error in (anyio.ClosedResourceError(), ValueError("real")):
        try:
            raise error
        except Exception:
            log.exception("Error in standalone SSE writer")
    log.error("another")
    assert [r.exc_info[0] if r.exc_info else None for r in caplog.records] == [ValueError, None]
