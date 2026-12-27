"""Optional local MCP-to-MCP bridge. No private renderer is bundled."""

from __future__ import annotations

import asyncio
import json
import os
from pathlib import Path
import sys
import tempfile
import uuid

from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client


def entrypoint() -> Path:
    setting = os.environ.get("OFFICE_MCP_MATHTYPE2WORD", "")
    script = Path(setting)
    if (
        setting.startswith(("\\\\", "//"))
        or not script.is_absolute()
        or script.name != "mcp_server.py"
        or not script.is_file()
    ):
        raise ValueError("Set OFFICE_MCP_MATHTYPE2WORD to the trusted local MathType2Word MCP entrypoint.")
    return script


def configured() -> bool:
    try:
        entrypoint()
    except (ValueError, OSError):
        return False
    return True


def plan(actions):
    """Lower block insertions to uniquely identified body paragraphs in the first pass."""
    ordinary, blocks, slots, markers = [], [], [], set()
    for action in actions:
        if action["op"] != "mathtype":
            slots.append(len(ordinary))
            ordinary.append(action)
            continue
        marker = action.get("marker")
        if marker is None:
            marker = "{{MT:" + uuid.uuid4().hex + "}}"
            ordinary.append({"op": "append_paragraph", "text": marker})
        refs = action.get("references", [])
        for token in [marker, *refs]:
            if token in markers:
                raise ValueError("Each MathType marker must be unique across the entire request.")
            markers.add(token)
        slots.append({"op": "mathtype", "numbered": action["numbered"], "references": len(refs)})
        blocks.append(
            dict(latex=action["latex"], marker=marker, numbered=action["numbered"], references=refs)
        )
    if len(markers) > 24:
        raise ValueError("At most 24 formulas plus references per batch. Divide into smaller requests.")
    return ordinary, blocks, slots


async def _render(script: Path, source: Path, output: Path, blocks: list[dict]) -> dict:
    params = StdioServerParameters(
        command=sys.executable, args=["-I", "-B", "-X", "utf8", str(script)], cwd=str(script.parent.parent)
    )
    async with stdio_client(params) as (read, write), ClientSession(read, write) as session:
        hello = await session.initialize()
        if hello.serverInfo.name != "mathtype2word":
            raise RuntimeError("Unexpected downstream MCP server")

        async def call(tool, **kwargs):
            reply = await session.call_tool(tool, kwargs)
            text = reply.content[0].text
            if reply.isError:
                raise ValueError(text[:700])
            data = json.loads(text)
            if not data.get("ok"):
                raise RuntimeError(f"{tool} failed")
            return data

        before = await call("inspect_word_equations", path=str(source))
        report = await call(
            "insert_mathtype_blocks",
            input_path=str(source),
            output_path=str(output),
            equations=blocks,
            overwrite=False,
        )
        after = await call("inspect_word_equations", path=str(output))
        verify(blocks, before, after, report)
        return {
            **{k: report[k] for k in ("inserted", "numbered", "references_added", "layout")},
            "counts": after["counts"],
            "quality": after["quality"],
            "renderer": hello.serverInfo.name,
        }


def verify(blocks, before, after, report):
    numbered = sum(b["numbered"] for b in blocks)
    refs = sum(len(b["references"]) for b in blocks)
    old, new = before["counts"], after["counts"]
    quality = after["quality"]
    if (
        not quality["native_checked"]
        or report["inserted"] != len(blocks)
        or report["numbered"] != numbered
        or report["references_added"] != refs
        or new["mathtype"] != old["mathtype"] + len(blocks)
        or new["word_equations"] != old["word_equations"]
        or new["mathtype_native_numbers"] != old["mathtype_native_numbers"] + numbered
        or quality["objects"] != before["quality"]["objects"] + len(blocks)
        or quality["references"] != before["quality"]["references"] + refs
    ):
        raise RuntimeError("MathType verification failed. Output withheld.")


def render(script, source, output, blocks):
    try:
        return asyncio.run(_render(script, source, output, blocks))
    except Exception as exc:
        cause = exc
        while isinstance(cause, ExceptionGroup) and cause.exceptions:
            cause = cause.exceptions[0]
        # Keep a failed renderer's recovery state outside the disposable DOCX workspace.
        for journal in output.parent.glob(".mathtype2word-*/request.json.recovery.json"):
            saved = Path(tempfile.mkdtemp(prefix="office-mcp-recovery-")) / journal.name
            journal.rename(saved)
            raise RuntimeError(f"MathType recovery state saved to {saved}. {cause}") from exc
        raise RuntimeError(f"MathType2Word: {cause}") from exc
