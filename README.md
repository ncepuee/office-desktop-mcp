<p align="center"><img src="https://raw.githubusercontent.com/ncepuee/office-desktop-mcp/main/assets/logo.svg" width="104" height="104" alt="Office Desktop MCP"></p>
<h1 align="center">Office Desktop MCP</h1>
<p align="center">English · <a href="README_CN.md">简体中文</a></p>
<p align="center">One local MCP server for Word, Excel, PowerPoint and optional Visio on Windows.</p>
<p align="center">
  <a href="https://github.com/ncepuee/office-desktop-mcp/releases/tag/v1.1.0"><img alt="Release v1.1.0" src="https://img.shields.io/badge/release-v1.1.0-1670c4"></a>
  <a href="https://github.com/ncepuee/office-desktop-mcp/actions/workflows/ci.yml"><img alt="Windows CI" src="https://github.com/ncepuee/office-desktop-mcp/actions/workflows/ci.yml/badge.svg?branch=main"></a>
  <a href="https://www.python.org/downloads/windows/"><img alt="Python 3.11+" src="https://img.shields.io/badge/python-3.11%2B-3776ab"></a>
  <a href="LICENSE"><img alt="MIT License" src="https://img.shields.io/badge/license-MIT-197765"></a>
  <a href="https://github.com/ncepuee/office-desktop-mcp/stargazers"><img alt="GitHub stars" src="https://img.shields.io/github/stars/ncepuee/office-desktop-mcp?style=flat"></a>
</p>
<p align="center"><a href="#install">Install</a> · <a href="#usage">Examples</a> · <a href="SECURITY.md">Security</a> · <a href="CONTRIBUTING.md">Contribute</a></p>

[Download the wheel](https://github.com/ncepuee/office-desktop-mcp/releases/download/v1.1.0/office_desktop_mcp-1.1.0-py3-none-any.whl) · [SHA-256](https://github.com/ncepuee/office-desktop-mcp/releases/download/v1.1.0/SHA256SUMS.txt) · [Release v1.1.0](https://github.com/ncepuee/office-desktop-mcp/releases/tag/v1.1.0)

Use a local stdio client such as Codex to create editable Office files. Word, Excel and PowerPoint work on copies and require fresh output paths. **Visio keeps a drawing open across calls.** Save it explicitly to a new path before closing it.

| Setup | Tools available | What you can do |
|---|---:|---|
| Base installation | 5 | [Word](docs/word.md) paragraphs, tables and native equations, [Excel](docs/excel.md) formulas and charts, [PowerPoint](docs/powerpoint.md) slides and connectors, plus status and examples |
| Add [Microsoft Visio Desktop MCP](docs/visio.md) | 13 | Search stencils, create and edit native shapes, inspect connections, validate layouts, save VSDX and export pages |
| Also connect a compatible external Visio equation provider | 18 | Check prerequisites, insert single or batched equations, import Word equations and inspect the result |

**The wheel ships the Office tools and connectors.** Install licensed desktop apps and optional providers separately. A compatible Word equation provider enables the `mathtype` action inside `word_document`. Native Word equations work on their own. Neither external MathType provider is distributed here.

<a id="install"></a>
## Install on Windows

Use a signed-in desktop account, licensed Office, Python 3.11+ and a local MCP client. Finish the applications’ first-run setup. Run the following in PowerShell with the Codex CLI and a supported Python on PATH.

```powershell
$envPath = Join-Path $env:LOCALAPPDATA "Programs\office-desktop-mcp"
python -m venv $envPath
$python = Join-Path $envPath "Scripts\python.exe"
& $python -m pip install "https://github.com/ncepuee/office-desktop-mcp/releases/download/v1.1.0/office_desktop_mcp-1.1.0-py3-none-any.whl"
$server = Join-Path $envPath "Scripts\office-desktop-mcp.exe"
& $server --doctor
codex mcp add office-desktop-mcp -- $server
codex mcp get office-desktop-mcp
```

Start a new Codex session. Call `office_status` to see which applications and providers are available. Other stdio clients can use the absolute path of the launcher without arguments. Allow 30 seconds for startup and 150 seconds for ordinary document jobs. For longer integrations set `tool_timeout_sec = 1200` in the existing server section.

**Upgrade from 1.0.0** by installing the linked wheel with the existing environment’s Python and restarting your client. Keep your current registration. For rollback, reinstall the [previous wheel](https://github.com/ncepuee/office-desktop-mcp/releases/tag/v1.0.0) and restore your previous client settings.

## Enable Visio

Follow the [Visio setup and tool guide](docs/visio.md) to install the Microsoft preview with .NET 10 and configure its local entry point. No private equation provider is required for drawing. After `office_status` reports the eight Visio tools ready, disable any duplicate `visio-local` registration.

<a id="usage"></a>
## Try it

Ask for “a three-step Visio flowchart with two connectors, a validation pass, a PNG and an editable VSDX saved to new paths.” Call `office_examples` with `{"app":"visio"}` for a workflow. Use the returned `diagramId` within the same session. See [Microsoft's documentation](https://microsoft.github.io/Visio-Desktop-MCP-Server/tools/manage-document/) for native save behavior.

Without Visio, try this `excel_workbook` request in a writable folder.

```json
{
  "output": "counts.xlsx",
  "pdf": "counts.pdf",
  "actions": [
    {"op": "write", "values": [["Item", "Count"], ["Blue", 5], ["Green", 7]]},
    {"op": "formula", "cell": "B4", "formula": "=SUM(B2:B3)"},
    {"op": "chart", "range": "A1:B3", "anchor": "D2", "title": "Item counts"}
  ]
}
```

Read back the sum with `{"source":"counts.xlsx","actions":[{"op":"read","range":"B4"}]}`. Expect **12**. Choose new filenames to run it again.

## Limits and safety

- Use trusted local files. The base tools accept unencrypted DOCX, XLSX and PPTX up to 128 MiB. They process up to 100 ordered actions in one job. Close PowerPoint before presentation jobs.
- `OFFICE_MCP_ROOT` restricts base file paths and disables both Visio providers. `VISIO_MCP_ROOT` sets only the default drawing directory. Read the [file and session policy](SECURITY.md).
- Visio can briefly display a startup window. Check exported PDFs with multiple equations for horizontal distortion. The [validation report](docs/validation.md) distinguishes CI checks from desktop tests.

## License and provenance

This independent community project is [MIT licensed](LICENSE) and builds on experiments with [Microsoft UFO](https://github.com/microsoft/UFO). External software retains its own terms. [Notices](NOTICE.md) · [Changelog](CHANGELOG.md) · [Contributing](CONTRIBUTING.md)
