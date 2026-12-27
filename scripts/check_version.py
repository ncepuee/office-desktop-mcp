"""Match project metadata, installed wheel and a release tag if present."""

import os
from importlib.metadata import version
from pathlib import Path
import tomllib

expected = tomllib.loads(Path("pyproject.toml").read_text("utf-8"))["project"]["version"]
if version("office-desktop-mcp") != expected:
    raise SystemExit("Wheel version does not match pyproject.toml")
if os.getenv("GITHUB_REF_TYPE") == "tag" and os.getenv("GITHUB_REF_NAME") != "v" + expected:
    raise SystemExit("Tag version does not match pyproject.toml")
print("Validated Office Desktop MCP", expected)
