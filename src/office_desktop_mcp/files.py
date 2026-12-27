"""Validate Office inputs and publish a new file without overwriting anything."""

import os
from pathlib import Path
import shutil
import tempfile
import zipfile

from defusedxml import ElementTree as xml

FORMATS = {
    "word": (".docx", "word/document.xml"),
    "excel": (".xlsx", "xl/workbook.xml"),
    "powerpoint": (".pptx", "ppt/presentation.xml"),
}
MAX_BYTES = 128 * 1024**2


def local_path(name: str, suffix: str, *, source=False) -> Path:
    if not name.strip() or "\0" in name or name.startswith(("//", "\\\\")):
        raise ValueError("Expected a local file path")
    base = os.getenv("OFFICE_MCP_ROOT")
    root = Path(base).resolve(strict=True) if base else Path.cwd()
    raw = Path(name)
    if raw.drive and not raw.is_absolute() or any(":" in part for part in raw.parts if part != raw.anchor):
        raise ValueError("Drive-relative paths and alternate data streams are not supported")
    candidate = root / raw
    if candidate.is_symlink():
        raise ValueError("A file symlink is not accepted")
    path = candidate.resolve()
    if str(path).startswith(("//", "\\\\")) or (base and not path.is_relative_to(root)):
        raise ValueError("Expected a local file inside the configured workspace")
    if os.name == "nt":
        import win32api
        import win32file

        if win32file.GetDriveType(path.anchor) != win32file.DRIVE_FIXED:
            raise ValueError("Use a local fixed drive")
        if win32api.GetFullPathName(str(path)) != str(path):
            raise ValueError("Ambiguous Windows path")
    if path.suffix.lower() != suffix or not path.parent.is_dir():
        raise ValueError(f"Use an existing directory and a {suffix} file")
    if source:
        if not path.is_file() or path.stat().st_size > MAX_BYTES:
            raise ValueError("Source must be a regular file up to 128 MiB")
        if os.name == "nt" and Path(str(path) + ":Zone.Identifier").exists():
            raise ValueError("Internet-zone file. Review it in Office before using this tool.")
    elif path.exists():
        raise FileExistsError("Destination exists. Choose a new filename.")
    return path


def check_package(path: Path, kind: str):
    """Conservative structural checks for trusted, macro-free Office files."""
    with zipfile.ZipFile(path) as z:
        infos = z.infolist()
        names = [f.filename.lower() for f in infos]
        if (
            len(infos) > 15000
            or len(set(names)) != len(names)
            or sum(f.file_size for f in infos) > MAX_BYTES * 4
            or FORMATS[kind][1].lower() not in names
            or "[content_types].xml" not in names
        ):
            raise ValueError("Unexpected, ambiguous or oversized Office package")
        for f, lower in zip(infos, names):
            if (
                f.flag_bits & 1
                or "\\" in lower
                or ".." in lower.split("/")
                or any(
                    x in lower
                    for x in (
                        "vbaproject",
                        "/activex/",
                        "/externallinks/",
                        "/macrosheets/",
                        "/querytables/",
                        "/connections.xml",
                    )
                )
            ):
                raise ValueError("Active, encrypted or linked content is unsupported")
            if lower == "[content_types].xml" or lower.endswith(".rels"):
                if f.file_size > 4 * 1024**2:
                    raise ValueError("Oversized package metadata")
                tree = xml.fromstring(z.read(f))
                for child in tree:
                    content_type = child.get("ContentType", "").lower()
                    if "macroenabled" in content_type or "vbaproject" in content_type:
                        raise ValueError("Macro-enabled documents are unsupported")
                    if child.get("TargetMode", "").lower() == "external":
                        if not (
                            child.get("Type", "").endswith("/hyperlink")
                            and child.get("Target", "").lower().startswith(("https:", "http:", "mailto:"))
                        ):
                            raise ValueError("External linked resources are unsupported")


def publish(staged: Path, target: Path):
    """Copy on the destination volume then commit with a no-replace operation."""
    with tempfile.NamedTemporaryFile(dir=target.parent, suffix=".tmp", delete=False) as f:
        tmp = Path(f.name)
    try:
        shutil.copyfile(staged, tmp)
        if os.name == "nt":
            os.rename(tmp, target)  # On Windows rename refuses to replace an existing file.
        else:
            os.link(tmp, target)
    finally:
        tmp.unlink(missing_ok=True)
