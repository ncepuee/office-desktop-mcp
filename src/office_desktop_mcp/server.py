"""Typed stdio interface for Office Desktop MCP."""

from __future__ import annotations

import argparse
from importlib.metadata import version
import json
import os
from pathlib import Path
import subprocess
import sys
from typing import Annotated, Literal

from mcp.types import ToolAnnotations
from pydantic import Field

from . import excel, mathtype_client, powerpoint, visio, word
from .files import FORMATS, local_path

SERVER = "office-desktop-mcp"
READ = {"word": {"inspect", "read_table"}, "excel": {"read", "inspect", "markdown"}, "powerpoint": {"read"}}
mcp = visio.OfficeMCP(
    SERVER,
    instructions=(
        "Local Windows Office. Work only with trusted files. Select word_document, excel_workbook "
        "or powerpoint_presentation. Batch actions in order. Use an absolute path and a fresh "
        "filename for each output. When Visio is available, use manage_document, retain its diagramId and save "
        "explicitly to a fresh outputPath. Close saved documents then manage_visio close. "
        "Apply Visio equation tools to closed files with a separate output_path. "
        "Call office_examples for examples."
    ),
)
safe = ToolAnnotations(readOnlyHint=True, openWorldHint=False)
write = ToolAnnotations(readOnlyHint=False, destructiveHint=False, openWorldHint=False)


@mcp.tool(annotations=safe)
def office_status() -> dict:
    """Report the installed version, COM registrations and path policy. Does not launch Office."""
    installed = {}
    if sys.platform == "win32":
        import winreg

        for name in ("Word", "Excel", "PowerPoint", "Visio"):
            try:
                with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, name + r".Application\CLSID"):
                    installed[name] = True
            except OSError:
                installed[name] = False
    return {
        "version": version(SERVER),
        "windows": sys.platform == "win32",
        "com_registered": installed,
        "mathtype2word_configured": mathtype_client.configured(),
        "visio": mcp.visio_status(),
        "root": os.getenv("OFFICE_MCP_ROOT"),
        "cwd": str(Path.cwd()),
        "existing_files": "Word, Excel and PowerPoint require new destinations. Visio uses native save semantics.",
        "powerpoint": "requires no running PowerPoint instance",
    }


@mcp.tool(annotations=safe)
def office_examples(app: Literal["word", "excel", "powerpoint", "visio"]) -> dict:
    """Get example actions to create and then read a document. Does not touch files."""
    if app == "visio":
        return visio.example()
    module = {"word": word, "excel": excel, "powerpoint": powerpoint}[app]
    filename = "example" + FORMATS[app][0]
    return {
        "create": {"output": filename, "actions": module.EXAMPLE},
        "verify": {"source": filename, "actions": module.READBACK},
    }


def request(kind, actions, source, output, pdf):
    if not 1 <= len(actions) <= 100:
        raise ValueError("Supply 1 to 100 ordered actions.")
    if not source and not output:
        raise ValueError("Supply a source to read, or an output for a new document.")
    if not output and any(a.op not in READ[kind] for a in actions):
        raise ValueError("Mutations require a new output path.")
    ext = FORMATS[kind][0]
    paths = {
        "source": str(local_path(source, ext, source=True)) if source else None,
        "output": str(local_path(output, ext)) if output else None,
        "pdf": str(local_path(pdf, ".pdf")) if pdf else None,
    }
    data = json.dumps(
        {"kind": kind, "actions": [a.model_dump(mode="json") for a in actions], **paths},
        ensure_ascii=False,
        allow_nan=False,
    )
    if len(data.encode("utf-8")) > 4 * 1024**2:
        raise ValueError("Request exceeds 4 MiB")
    return data


def run(kind, actions, source, output, pdf) -> dict:
    if sys.platform != "win32":
        raise RuntimeError("This server needs an interactive Windows desktop.")
    payload = request(kind, actions, source, output, pdf)
    # communicate() creates separate pipes. Never inherit the MCP client's stdin.
    try:
        proc = subprocess.run(
            [sys.executable, "-I", "-B", "-X", "utf8", "-m", "office_desktop_mcp.worker"],
            input=payload,
            capture_output=True,
            encoding="utf-8",
            errors="replace",
            creationflags=subprocess.CREATE_NO_WINDOW,
            timeout=1080 if any(a.op == "mathtype" for a in actions) else 120,
        )
    except subprocess.TimeoutExpired as exc:
        raise RuntimeError(
            "Office timed out. Check for an Office prompt or a completed file "
            "before retrying. No Office process was forcibly closed."
        ) from exc
    if proc.returncode:
        raise RuntimeError(proc.stderr.strip()[-1250:] or "Office worker failed")
    return json.loads(proc.stdout)


@mcp.tool(annotations=write)
def word_document(
    actions: Annotated[list[word.WordAction], Field(min_length=1, max_length=100)],
    source: str | None = None,
    output: str | None = None,
    pdf: str | None = None,
) -> dict:
    """Read or create a DOCX. Edit paragraphs, ranges, tables, comments and native equations.
    Omit source for a blank document. Provide a new output path for writes. Optional pdf path.
    With a configured external MathType2Word provider use op=mathtype and latex to insert editable
    MathType OLE. Check office_status.mathtype2word_configured first. Omit marker to append here,
    or supply an existing paragraph marker. Use op=equation for Word UnicodeMath. MathType
    rendering is a final pass. Inspect the saved output in a second call for final counts.
    Read with inspect or read_table. Word offsets are zero-based. Other indices start at 1."""
    return run("word", actions, source, output, pdf)


@mcp.tool(annotations=write)
def excel_workbook(
    actions: Annotated[list[excel.ExcelAction], Field(min_length=1, max_length=100)],
    source: str | None = None,
    output: str | None = None,
    pdf: str | None = None,
) -> dict:
    """Read or create an XLSX. Work with sheets, A1 ranges, literal values, formulas and charts.
    Omit source for a blank workbook. Provide a new output path for writes. Optional pdf path.
    Read with inspect, read or markdown. Sheet names are exact. Indices start at 1."""
    return run("excel", actions, source, output, pdf)


@mcp.tool(annotations=write)
def powerpoint_presentation(
    actions: Annotated[list[powerpoint.PowerPointAction], Field(min_length=1, max_length=100)],
    source: str | None = None,
    output: str | None = None,
    pdf: str | None = None,
) -> dict:
    """Read or create a PPTX with native slides, shapes, connectors, text and tables.
    Omit source for an empty deck. Start it with add_slide after any page_size action.
    Use read for inspection. Writes require a new output. Optional pdf. Units are points.
    PowerPoint must be closed before the call."""
    return run("powerpoint", actions, source, output, pdf)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--version", action="version", version=version(SERVER))
    parser.add_argument("--doctor", action="store_true", help="print COM registration status and exit")
    args = parser.parse_args()
    if args.doctor:
        print(json.dumps(office_status(), ensure_ascii=True, indent=2))
    else:
        mcp.run(transport="stdio")


if __name__ == "__main__":
    main()
