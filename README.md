<p align="center"><img src="https://raw.githubusercontent.com/ncepuee/office-desktop-mcp/main/assets/logo.svg" width="104" height="104" alt="Office Desktop MCP"></p>
<h1 align="center">Office Desktop MCP</h1>
<p align="center">English · <a href="README_CN.md">简体中文</a></p>
<p align="center">Create and edit native Word, Excel and PowerPoint files in the background on Windows.</p>
<p align="center">
  <a href="https://github.com/ncepuee/office-desktop-mcp/releases/tag/v1.0.0"><img alt="Release v1.0.0" src="https://img.shields.io/badge/release-v1.0.0-1670c4"></a>
  <a href="https://github.com/ncepuee/office-desktop-mcp/actions/workflows/ci.yml"><img alt="Windows CI" src="https://github.com/ncepuee/office-desktop-mcp/actions/workflows/ci.yml/badge.svg?branch=main"></a>
  <a href="https://www.python.org/downloads/windows/"><img alt="Python 3.11+" src="https://img.shields.io/badge/python-3.11%2B-3776ab"></a>
  <a href="LICENSE"><img alt="MIT License" src="https://img.shields.io/badge/license-MIT-197765"></a>
  <a href="https://github.com/ncepuee/office-desktop-mcp/stargazers"><img alt="GitHub stars" src="https://img.shields.io/github/stars/ncepuee/office-desktop-mcp?style=flat"></a>
</p>
<p align="center"><a href="#install">Install</a> · <a href="#usage">Examples</a> · <a href="SECURITY.md">Security</a> · <a href="CONTRIBUTING.md">Contribute</a></p>

This independent community server connects a local MCP client to the Windows Office COM APIs. A single request can create a file, apply a batch of edits and export a PDF. Edits go to a new file. You can keep editing the result in the desktop app.

| Tool | Native objects and operations |
|---|---|
| [word_document](docs/word.md) | Read and replace text, style ranges, append headings, create three-line tables, add comments and Word equations |
| [excel_workbook](docs/excel.md) | Read and write ranges, manage worksheets, compute simple formulas, build charts and return Markdown |
| [powerpoint_presentation](docs/powerpoint.md) | Build slides, text boxes, shapes, connectors and tables. Inspect and reposition named objects |
| `office_status` | Inspect COM registration, installed package version and path settings |
| `office_examples` | Return a ready-to-use creation request and a readback request for one application |

<a id="install"></a>
## Install on Windows

Use a signed-in desktop session with licensed desktop Office, Python 3.11+ and a local stdio client. Finish Office first-run setup and close PowerPoint. Run the following in PowerShell with Python 3.13 and Codex CLI. For another Python installation, adjust the launcher version.

```powershell
$envPath = Join-Path $env:LOCALAPPDATA "Programs\office-desktop-mcp"
py -3.13 -m venv $envPath
$python = Join-Path $envPath "Scripts\python.exe"
& $python -m pip install "https://github.com/ncepuee/office-desktop-mcp/releases/download/v1.0.0/office_desktop_mcp-1.0.0-py3-none-any.whl"
$server = Join-Path $envPath "Scripts\office-desktop-mcp.exe"
& $server --doctor
codex mcp add office-desktop-mcp -- $server
codex mcp get office-desktop-mcp
```

Start a new Codex session and call `office_status`. For other clients, set the stdio command to the full path of the installed launcher and leave arguments empty. Allow 30 seconds for startup and 150 seconds per job. For source installs, see [Contributing](CONTRIBUTING.md).

<a id="usage"></a>
## Try it

Ask the agent to “Create a Word report with a heading and a three-line table, export a PDF, then reopen the DOCX and check the table.” Or request `office_examples` with `{"app":"excel"}`. Here is one `excel_workbook` call.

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

Read the result with `{"source":"counts.xlsx","actions":[{"op":"read","range":"B4"}]}`. The expected value is 12. Use a different filename for a second run. The application guides above include more JSON examples.

- Use absolute paths to existing local folders, or paths relative to the server's working directory. To restrict paths to one directory, set `OFFICE_MCP_ROOT` on the server. Its value must refer to an existing folder.
- Omit `source` to create a blank file. Specify a **new** `output` path for any change. Provide `source` alone with read actions for inspection. Optional `pdf` must also be a new path. Actions run in order, up to 100 per request.
- Each job works on a temporary copy and closes its own document. The result includes per-action data, output paths and runtime diagnostics. The native document and PDF are published separately. If publishing the PDF fails, check for a completed native file before retrying.

## Limitations

Use trusted, local, unencrypted DOCX, XLSX and PPTX files up to 128 MiB. Review [file restrictions](SECURITY.md). PowerPoint calls stop if PowerPoint is already running. Avoid launching an Office app during a job. Add-ins and first-run dialogs can interrupt background automation. This release targets a signed-in Windows desktop, not a Windows service. CI checks packaging and offline tests. See [validation](docs/validation.md) for the scope of live tests.

## Attribution

Distributed under the [MIT License](LICENSE). Based on experiments with [Microsoft UFO](https://github.com/microsoft/UFO). See [third-party notices](NOTICE.md) and [changes](CHANGELOG.md). This community project is independent of Microsoft.
