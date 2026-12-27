"""Optional stateful Visio tools, discovered from trusted local MCP installations."""

from __future__ import annotations

from contextlib import AsyncExitStack, asynccontextmanager
from datetime import timedelta
import logging
import os
from pathlib import Path
import sys

import anyio
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client
from mcp.server.fastmcp import FastMCP
from mcp.types import PaginatedRequestParams

from . import mathtype_client as mathtype

log = logging.getLogger(__name__)

VISIO = "VisioMCPServer"
EQUATIONS = "mathtype2visio"
# Only known operations can be routed. A downstream update cannot replace an Office tool.
TOOLS = {
    VISIO: (
        "manage_visio",
        "manage_document",
        "content_search",
        "get_visual_model_schema",
        "create_diagram",
        "read_diagram",
        "update_diagram",
        "validate_diagram",
    ),
    EQUATIONS: (
        "probe_mathtype2visio",
        "inspect_visio_equations",
        "insert_visio_equation",
        "insert_visio_equations",
        "import_visio_equations",
    ),
}
SETTINGS = {VISIO: "OFFICE_MCP_VISIO_DLL", EQUATIONS: "OFFICE_MCP_MATHTYPE2VISIO"}


def _file(key: str, name: str) -> Path:
    value = os.getenv(key, "")
    path = Path(value)
    if (
        value.startswith(("//", "\\\\"))
        or not path.is_absolute()
        or path.name.casefold() != name.casefold()
        or not path.is_file()
    ):
        raise ValueError(f"Set {key} to an absolute local path to {name}.")
    return path


def parameters(provider: str) -> StdioServerParameters:
    # The native Visio service has no equivalent of the Office file restriction.
    if os.getenv("OFFICE_MCP_ROOT"):
        raise ValueError("Visio providers cannot enforce OFFICE_MCP_ROOT. Scoped Office mode stays active.")
    if provider == VISIO:
        dotnet = _file("OFFICE_MCP_DOTNET", "dotnet.exe")
        dll = _file(SETTINGS[VISIO], "VisioMCPServer.dll")
        env = {"VISIO_APP_VISIBLE": "false"}
        if root := os.getenv("VISIO_MCP_ROOT"):
            if not Path(root).is_absolute() or root.startswith(("//", "\\\\")) or not Path(root).is_dir():
                raise ValueError("VISIO_MCP_ROOT must name an existing local directory.")
            env["VISIO_MCP_ROOT"] = root
        return StdioServerParameters(command=str(dotnet), args=[str(dll)], cwd=str(dll.parent), env=env)
    script = _file(SETTINGS[EQUATIONS], "mcp_server.py")
    env = {}
    if mathtype.configured():
        env["MATHTYPE2WORD_HOME"] = str(mathtype.entrypoint().parent.parent)
    return StdioServerParameters(
        command=sys.executable,
        args=["-I", "-B", "-X", "utf8", str(script)],
        cwd=str(script.parent.parent),
        env=env,
    )


async def discover(session: ClientSession, expected: str):
    info = (await session.initialize()).serverInfo
    if info.name != expected:
        raise ValueError(f"Expected {expected}, received {info.name}")
    found = {}
    params = None
    seen = set()
    while True:
        page = await session.list_tools(params=params)
        for tool in page.tools:
            if tool.name in TOOLS[expected]:
                if tool.name in found:
                    raise ValueError(f"Ambiguous {tool.name} definition")
                found[tool.name] = tool
        if not page.nextCursor:
            break
        if page.nextCursor in seen or len(seen) >= 32:
            raise ValueError("Invalid Visio tool pagination")
        seen.add(page.nextCursor)
        params = PaginatedRequestParams(cursor=page.nextCursor)
    missing = set(TOOLS[expected]) - found.keys()
    if missing:
        raise ValueError(f"Missing {expected} tools: {sorted(missing)}")
    return info.version, found


@asynccontextmanager
async def connect(app, provider):
    if not os.getenv(SETTINGS[provider]):
        yield
        return
    async with AsyncExitStack() as stack:
        try:
            read, write = await stack.enter_async_context(stdio_client(parameters(provider)))
            session = await stack.enter_async_context(ClientSession(read, write))
            with anyio.fail_after(8):
                version, tools = await discover(session, provider)
        except Exception as exc:
            await stack.aclose()
            app.provider_status[provider] = {"ready": False, "error": str(exc)[:300] or type(exc).__name__}
            log.warning("Cannot initialize %s: %s", provider, exc)
            yield
            return
        app.provider_status[provider] = {"ready": True, "version": version, "tools": len(tools)}
        app.visio_tools.update(tools)
        app.sessions[provider] = session
        try:
            yield
        finally:
            if provider == VISIO and app.visio_used:
                # Native close preflights unsaved drawings. Never request discard or kill Visio.
                with anyio.move_on_after(5, shield=True):
                    try:
                        await session.call_tool("manage_visio", {"action": "close"})
                    except Exception:
                        log.warning("Could not confirm Visio shutdown.")
            for name in tools:
                app.visio_tools.pop(name, None)
            app.sessions.pop(provider, None)
            app.provider_status.pop(provider, None)


@asynccontextmanager
async def lifespan(app):
    app.visio_lock = anyio.Lock()
    app.visio_used = False
    app.provider_status.clear()
    async with connect(app, VISIO), connect(app, EQUATIONS):
        yield {}


class OfficeMCP(FastMCP):
    """Retain the same native Visio session and its diagram IDs for each stdio client."""

    def __init__(self, name, **kwargs):
        self.visio_tools = {}
        self.sessions = {}
        self.provider_status = {}
        super().__init__(name, lifespan=lifespan, **kwargs)

    def visio_status(self):
        status = {}
        for provider, key in SETTINGS.items():
            configured = bool(os.getenv(key))
            status[provider] = {"configured": configured, **self.provider_status.get(provider, {})}
        return {
            "providers": status,
            "app_visible_setting": False,
            "default_output_directory": os.getenv("VISIO_MCP_ROOT"),
            "save": "Explicit manage_document save. Use a fresh outputPath to preserve the original.",
        }

    async def list_tools(self):
        return [*await super().list_tools(), *self.visio_tools.values()]

    async def call_tool(self, name, arguments):
        if name not in self.visio_tools:
            return await super().call_tool(name, arguments)
        provider = VISIO if name in TOOLS[VISIO] else EQUATIONS
        async with self.visio_lock:
            if provider == VISIO:
                self.visio_used = True
            # Preserve all content blocks, metadata, structured output and protocol errors.
            # A timed-out edit may already have happened. Never retry a mutation automatically.
            try:
                return await self.sessions[provider].call_tool(
                    name, arguments, read_timeout_seconds=timedelta(seconds=1100)
                )
            except (anyio.BrokenResourceError, anyio.ClosedResourceError, anyio.EndOfStream) as exc:
                self.provider_status[provider].update(ready=False, error="Connection closed")
                raise RuntimeError(
                    f"{provider} disconnected. Restart the MCP session and check saved files before retrying."
                ) from exc


def example():
    return {
        "workflow": [
            {"tool": "manage_document", "arguments": {"action": "create"}},
            {"tool": "get_visual_model_schema", "arguments": {}},
            {"tool": "content_search", "arguments": {"stencil": "BASFLO_M.VSSX", "type": "shape"}},
            {
                "tool": "create_diagram",
                "arguments": {
                    "diagramId": "<returned id>",
                    "page": "1",
                    "visualModelJson": '{"SchemaVersion":"1.0","Shapes":[{"ID":"step","NameU":"<masterId>","Text":"Input","PinX":2,"PinY":3}],"Relationships":{}}',
                },
            },
            {"tool": "validate_diagram", "arguments": {"diagramId": "<returned id>"}},
            {
                "tool": "manage_document",
                "arguments": {
                    "action": "save",
                    "diagramId": "<returned id>",
                    "outputPath": "<new absolute .vsdx path>",
                },
            },
            {"tool": "manage_document", "arguments": {"action": "close", "diagramId": "<returned id>"}},
            {"tool": "manage_visio", "arguments": {"action": "close"}},
        ],
        "notes": "Use the actual returned diagramId and suitable masterId. Save and close before importing equations into a copy.",
    }
