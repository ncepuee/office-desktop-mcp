"""Check an Office Desktop MCP wheel against its exact public payload."""

from __future__ import annotations

import argparse
import hashlib
from pathlib import Path
import tomllib
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
VERSION = tomllib.loads((ROOT / "pyproject.toml").read_text("utf-8"))["project"]["version"]
STEM = f"office_desktop_mcp-{VERSION}"
MODULES = ("__init__", "excel", "files", "mathtype_client", "powerpoint", "server", "visio", "word", "worker")
LICENSES = ("LICENSE", "LICENSE.UFO", "NOTICE.md")
METADATA = ("METADATA", "RECORD", "WHEEL", "entry_points.txt", "top_level.txt")


def validate(wheel: Path) -> None:
    if wheel.name != f"{STEM}-py3-none-any.whl":
        raise ValueError("Unexpected distribution name or version")
    info = f"{STEM}.dist-info"
    sources = {
        f"office_desktop_mcp/{name}.py": ROOT / "src" / "office_desktop_mcp" / f"{name}.py"
        for name in MODULES
    }
    sources.update({f"{info}/licenses/{name}": ROOT / name for name in LICENSES})
    expected = set(sources) | {f"{info}/{name}" for name in METADATA}
    with ZipFile(wheel) as z:
        names = z.namelist()
        if len(names) != len(expected) or set(names) != expected or z.testzip():
            raise ValueError(f"Unexpected, missing, duplicate or corrupt files: {set(names) ^ expected}")
        for entry, source in sources.items():
            if z.read(entry).replace(b"\r\n", b"\n") != source.read_bytes().replace(b"\r\n", b"\n"):
                raise ValueError(f"Source mismatch for {entry}")
    print(f"{hashlib.sha256(wheel.read_bytes()).hexdigest()}  {wheel.name}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("wheel", type=Path)
    validate(parser.parse_args().wheel)
