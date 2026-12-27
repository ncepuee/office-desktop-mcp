"""Exercise the installed stdio server. Use --office only on a licensed desktop."""

import argparse
import asyncio
import json
import os
from pathlib import Path
import sys
import tempfile
from zipfile import ZipFile

from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

TOOLS = {"word": "word_document", "excel": "excel_workbook", "powerpoint": "powerpoint_presentation"}


async def call(client, name, arguments):
    result = await client.call_tool(name, arguments)
    if result.isError:
        raise RuntimeError(str(result.content[0])[:1000])
    return result.structuredContent or json.loads(result.content[0].text)


async def test(folder, office):
    params = StdioServerParameters(
        command=sys.executable,
        args=["-I", "-m", "office_desktop_mcp.server"],
        env={**os.environ, "OFFICE_MCP_ROOT": str(folder)},
    )
    async with stdio_client(params) as (read, write), ClientSession(read, write) as client:
        await client.initialize()
        names = {tool.name for tool in (await client.list_tools()).tools}
        if names != set(TOOLS.values()) | {"office_status", "office_examples"}:
            raise RuntimeError("Unexpected tool inventory")
        status = await call(client, "office_status", {})
        print("Connected to", status["version"], sorted(names))
        for app, tool in TOOLS.items():
            example = await call(client, "office_examples", {"app": app})
            if not office:
                continue
            created = await call(client, tool, dict(example["create"], pdf=app + ".pdf"))
            checked = await call(client, tool, example["verify"])
            for result in (created, checked):
                info = result["runtime"]
                if not info["instance_exited"] or info["window_observed"] is not False:
                    raise RuntimeError(str(info))
            with ZipFile(created["output"]) as z:
                if z.testzip():
                    raise RuntimeError("Invalid Office file")
            if not Path(created["pdf"]).read_bytes().startswith(b"%PDF-"):
                raise RuntimeError("Invalid PDF")
            data = checked["results"]
            if app == "word":
                ok = data[0]["equations"] == 1 and data[1]["rows"][1] == ["A", "17"]
            elif app == "excel":
                ok = data[0]["sheets"][0]["charts"] == 1 and data[1]["values"][4][1] == 60
            else:
                ok = data[0]["slides"][0]["shape_count"] == 10
            if not ok:
                raise RuntimeError(f"{app} readback mismatch")
            print(f"{app} saved and verified")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--office", action="store_true", help="Create and read temporary Office documents")
    args = parser.parse_args()
    with tempfile.TemporaryDirectory(prefix="office-mcp-smoke-") as directory:
        asyncio.run(test(Path(directory), args.office))
