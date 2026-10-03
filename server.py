"""
AlphaCAM MCP Server — entry point.

Usage:
    python server.py                 # stdio transport
    python server.py --port 8080     # SSE transport
    python server.py --progid am5axaps.Application
"""

from __future__ import annotations

import argparse
import logging

from mcp.server import Server, NotificationOptions
from mcp.server.models import InitializationOptions
from mcp.types import CallToolResult
import mcp.server.stdio

from mcp_bridge import TOOLS, handle_tool, set_prog_id
from mcp_bridge.config import get_acPort

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
)
log = logging.getLogger("alphacam-bridge")


def create_server() -> Server:
    server = Server("alphacam-bridge")

    @server.list_tools()
    async def list_tools():
        return TOOLS

    @server.call_tool()
    async def call_tool(name: str, arguments: dict | None) -> CallToolResult:
        return await handle_tool(name, arguments)

    return server


def _init_options(server: Server) -> InitializationOptions:
    """InitializationOptions shared by the stdio and SSE transports."""
    return InitializationOptions(
        server_name="alphacam-bridge",
        server_version="1.1.0",
        capabilities=server.get_capabilities(
            notification_options=NotificationOptions(),
            experimental_capabilities={},
        ),
    )


async def run_stdio():
    server = create_server()
    async with mcp.server.stdio.stdio_server() as (read, write):
        await server.run(read, write, _init_options(server))


def _load_sse_dependencies():
    """Import the SSE-only dependencies, failing with an actionable message.

    These come from ``mcp`` itself, but early releases did not require uvicorn
    (1.0.0 lacks it, 1.9.4 has it) — hence the floor pinned in requirements.txt.
    """
    try:
        import uvicorn
        from starlette.applications import Starlette
        from starlette.routing import Mount, Route
    except ImportError as exc:
        raise SystemExit(
            f"SSE/HTTP mode (--port) is missing a dependency: {exc}\n"
            "These normally come with the 'mcp' package (>= 1.23.0).\n"
            "Install or refresh them with:\n"
            "    pip install -r requirements.txt\n"
            "Or omit --port to run in stdio mode, which needs no web server."
        ) from exc
    return Starlette, Mount, Route, uvicorn


def _make_sse_transport(endpoint: str):
    """Build an SseServerTransport with DNS-rebinding protection enabled.

    The MCP SDK leaves ``enable_dns_rebinding_protection`` off by default for
    backwards compatibility. That default is wrong for this bridge: ``--port``
    exposes all tools over plain HTTP without authentication, so any web page
    the user visits could otherwise reach the session. The allow-lists below
    mirror what the SDK itself applies to localhost servers via FastMCP, so
    loopback web clients keep working while remote origins are rejected.
    """
    from mcp.server.sse import SseServerTransport

    try:
        from mcp.server.transport_security import TransportSecuritySettings
    except ImportError:  # mcp < 1.23.0
        log.warning(
            "mcp is older than 1.23.0 — DNS rebinding protection is "
            "unavailable; upgrade with: pip install -r requirements.txt"
        )
        return SseServerTransport(endpoint)

    settings = TransportSecuritySettings(
        enable_dns_rebinding_protection=True,
        allowed_hosts=["127.0.0.1:*", "localhost:*", "[::1]:*"],
        allowed_origins=["http://127.0.0.1:*", "http://localhost:*", "http://[::1]:*"],
    )
    return SseServerTransport(endpoint, security_settings=settings)


def run_sse(port: int):
    """Serve the MCP protocol over SSE on loopback."""
    Starlette, Mount, Route, uvicorn = _load_sse_dependencies()

    server = create_server()
    sse = _make_sse_transport("/messages/")

    async def handle_sse(request):
        async with sse.connect_sse(
            request.scope, request.receive, request._send,
        ) as (read, write):
            await server.run(read, write, _init_options(server))

    app = Starlette(
        routes=[
            Route("/sse", endpoint=handle_sse),
            Mount("/messages/", app=sse.handle_post_message),
        ],
    )
    log.info(f"Starting SSE server on port {port}")
    uvicorn.run(app, host="127.0.0.1", port=port)


def main():
    parser = argparse.ArgumentParser(
        description="AlphaCAM MCP Bridge Server")
    parser.add_argument("--port", type=int, default=None,
                        help="Port for SSE transport (omit for stdio)")
    parser.add_argument("--progid", type=str, default=None,
                        help="COM ProgID override (e.g. am5axaps.Application)")
    args = parser.parse_args()

    if args.progid:
        set_prog_id(args.progid)

    port = args.port or get_acPort()

    if port:
        run_sse(port)
    else:
        # stdio mode
        import asyncio
        log.info("Starting stdio server")
        asyncio.run(run_stdio())


if __name__ == "__main__":
    main()
