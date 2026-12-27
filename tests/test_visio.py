"""Visio MCP protocol, session recovery and optional-provider tests without COM."""

import asyncio
from contextlib import asynccontextmanager
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from unittest.mock import AsyncMock, patch

import anyio
from mcp.types import CallToolResult, ImageContent, TextContent, Tool, ToolAnnotations

from office_desktop_mcp import visio
from office_desktop_mcp.server import office_examples

V, E = visio.VISIO, visio.EQUATIONS


def remote(kind):
    tools = [
        Tool(
            name=n,
            description=n,
            inputSchema={"type": "object", "properties": {"key": {"type": "string"}}},
            annotations=ToolAnnotations(readOnlyHint=True),
        )
        for n in visio.TOOLS[kind]
    ]
    session = AsyncMock()
    session.initialize.return_value = SimpleNamespace(serverInfo=SimpleNamespace(name=kind, version="test"))
    session.list_tools.side_effect = [
        SimpleNamespace(tools=tools[:1], nextCursor="next"),
        SimpleNamespace(tools=tools[1:], nextCursor=None),
    ]
    return session, tools


class VisioConfig(unittest.TestCase):
    def test_hidden_and_explicit(self):
        with TemporaryDirectory() as directory, patch.dict(os.environ, clear=True):
            base = Path(directory)
            for name, key in [
                ("dotnet.exe", "OFFICE_MCP_DOTNET"),
                ("VisioMCPServer.dll", visio.SETTINGS[V]),
                ("mcp_server.py", visio.SETTINGS[E]),
            ]:
                (base / name).touch()
                os.environ[key] = str(base / name)
            os.environ.update(VISIO_MCP_ROOT=directory, VISIO_APP_VISIBLE="true")
            native = visio.parameters(V)
            self.assertEqual(native.args, [str(base / "VisioMCPServer.dll")])
            self.assertEqual(native.env, {"VISIO_APP_VISIBLE": "false", "VISIO_MCP_ROOT": directory})
            self.assertEqual(visio.parameters(E).args[-1], str(base / "mcp_server.py"))
            os.environ[visio.SETTINGS[V]] = "relative.dll"
            with self.assertRaises(ValueError):
                visio.parameters(V)
            os.environ["OFFICE_MCP_ROOT"] = directory
            for provider in [V, E]:
                with self.assertRaisesRegex(ValueError, "OFFICE_MCP_ROOT"):
                    visio.parameters(provider)

    def test_sample_contains_save_before_close(self):
        actions = [w["arguments"].get("action") for w in office_examples("visio")["workflow"]]
        self.assertLess(actions.index("save"), actions.index("close"))


class BridgeTests(unittest.IsolatedAsyncioTestCase):
    async def test_discovery(self):
        session, tools = remote(V)
        tools.append(Tool(name="word_document", inputSchema={"type": "object"}))
        version, definitions = await visio.discover(session, V)
        self.assertEqual(version, "test")
        self.assertEqual(list(definitions), list(visio.TOOLS[V]))
        self.assertEqual(session.list_tools.await_args.kwargs["params"].cursor, "next")
        self.assertIs(definitions["manage_visio"], tools[0])
        self.assertTrue(definitions["manage_visio"].annotations.readOnlyHint)

    async def test_reject_mismatch_or_incomplete(self):
        session, _ = remote(V)
        with self.assertRaisesRegex(ValueError, "Expected"):
            await visio.discover(session, E)
        session.list_tools.side_effect = [SimpleNamespace(tools=[], nextCursor=None)]
        with self.assertRaisesRegex(ValueError, "Missing"):
            await visio.discover(session, V)
        session.list_tools.side_effect = [SimpleNamespace(tools=[], nextCursor="p")] * 2
        with self.assertRaisesRegex(ValueError, "pagination"):
            await visio.discover(session, V)

    async def test_scoped_office_still_works_if_unavailable(self):
        office = visio.OfficeMCP("test")

        @office.tool()
        def ping() -> str:
            return "ok"

        with patch.dict(os.environ, {visio.SETTINGS[V]: "missing", visio.SETTINGS[E]: ""}):
            with self.assertLogs("office_desktop_mcp.visio", level="WARNING"):
                async with visio.lifespan(office):
                    self.assertEqual([t.name for t in await office.list_tools()], ["ping"])
                    self.assertFalse(office.visio_status()["providers"][V]["ready"])
                    self.assertIn("ok", str(await office.call_tool("ping", {})))

    async def test_stateful_routing_shutdown_and_errors(self):
        office = visio.OfficeMCP("test")
        sessions = {p: remote(p)[0] for p in [V, E]}

        @asynccontextmanager
        async def transport(provider):
            yield provider, None

        @asynccontextmanager
        async def client(provider, _):
            yield sessions[provider]

        env = {k: "test" for k in visio.SETTINGS.values()}
        with (
            patch.dict(os.environ, env),
            patch.object(visio, "parameters", lambda x: x),
            patch.object(visio, "stdio_client", transport),
            patch.object(visio, "ClientSession", client),
        ):
            async with visio.lifespan(office):
                self.assertEqual(len(await office.list_tools()), 13)
                image = CallToolResult(
                    content=[ImageContent(type="image", data="AA==", mimeType="image/png")],
                    structuredContent={"diagramId": "test"},
                )
                error = CallToolResult(isError=True, content=[TextContent(type="text", text="bad")])
                sessions[V].call_tool.return_value = image
                sessions[E].call_tool.return_value = error
                self.assertIs(await office.call_tool("manage_document", {"action": "create"}), image)
                self.assertIs(await office.call_tool("read_diagram", {"diagramId": "test"}), image)
                self.assertIs(await office.call_tool("insert_visio_equations", {}), error)
                self.assertEqual(sessions[E].call_tool.await_count, 1)
                self.assertEqual(sessions[V].call_tool.await_count, 2)
            self.assertEqual(sessions[V].call_tool.await_args.args, ("manage_visio", {"action": "close"}))
            self.assertEqual(office.sessions, {})
            self.assertFalse(await office.list_tools())

    async def test_serialization_and_no_write_replay(self):
        office = visio.OfficeMCP("test")
        office.visio_lock = anyio.Lock()
        native, _ = remote(V)
        office.sessions[V] = native
        office.provider_status[V] = {"ready": True}
        office.visio_tools["create_diagram"] = True
        calls = []

        async def slow(name, arguments, **kw):
            calls.append("begin")
            await asyncio.sleep(0.01)
            calls.append("end")

        native.call_tool.side_effect = slow
        await asyncio.gather(*(office.call_tool("create_diagram", {}) for i in range(2)))
        self.assertEqual(calls, ["begin", "end", "begin", "end"])
        native.call_tool.side_effect = anyio.EndOfStream
        with self.assertRaisesRegex(RuntimeError, "disconnected"):
            await office.call_tool("create_diagram", {})
        self.assertEqual(native.call_tool.await_count, 3)
        self.assertFalse(office.provider_status[V]["ready"])
