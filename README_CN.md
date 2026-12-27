<p align="center"><img src="https://raw.githubusercontent.com/ncepuee/office-desktop-mcp/main/assets/logo.svg" width="104" height="104" alt="Office Desktop MCP"></p>
<h1 align="center">Office Desktop MCP</h1>
<p align="center"><a href="README.md">English</a> · 简体中文</p>
<p align="center">在 Windows 后台操作 Word、Excel 和 PowerPoint，生成可继续编辑的 Office 原生文件。</p>
<p align="center">
  <a href="https://github.com/ncepuee/office-desktop-mcp/releases/tag/v1.0.0"><img alt="Release v1.0.0" src="https://img.shields.io/badge/release-v1.0.0-1670c4"></a>
  <a href="https://github.com/ncepuee/office-desktop-mcp/actions/workflows/ci.yml"><img alt="Windows CI" src="https://github.com/ncepuee/office-desktop-mcp/actions/workflows/ci.yml/badge.svg?branch=main"></a>
  <a href="https://www.python.org/downloads/windows/"><img alt="Python 3.11+" src="https://img.shields.io/badge/python-3.11%2B-3776ab"></a>
  <a href="LICENSE"><img alt="MIT License" src="https://img.shields.io/badge/license-MIT-197765"></a>
  <a href="https://github.com/ncepuee/office-desktop-mcp/stargazers"><img alt="GitHub stars" src="https://img.shields.io/github/stars/ncepuee/office-desktop-mcp?style=flat"></a>
</p>
<p align="center"><a href="#install">安装</a> · <a href="#usage">使用</a> · <a href="SECURITY.md">安全</a> · <a href="CONTRIBUTING.md">贡献</a></p>

这是独立开发的开源 MCP 服务，通过本机 Office COM 接口工作。一次调用可以依次完成新建、编辑和 PDF 导出。修改已有文档时会生成新副本，原件保留。

| 工具 | 支持的功能 |
|---|---|
| [word_document](docs/word.md) | 读取、查找替换、标题、范围格式、三线表、批注和 Word 原生公式 |
| [excel_workbook](docs/excel.md) | 工作表、区域读写、基础公式、样式、原生图表、Markdown 和列重排副本 |
| [powerpoint_presentation](docs/powerpoint.md) | 幻灯片、背景、文本框、图形、连接线、表格与按名称定位编辑 |
| `office_status` | 查看版本、COM 注册状态和目录设置 |
| `office_examples` | 获取新建与回读文件的示例参数 |

<a id="install"></a>
## 安装到 Codex

需要已登录的 Windows 桌面、已激活的桌面版 Office、Python 3.11 或以上版本和 Codex CLI。先完成 Office 首次启动设置，关闭 PowerPoint。以下 PowerShell 命令以 Python 3.13 为例，其他版本请调整启动器参数。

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

新开 Codex 会话并调用 `office_status`。其他支持 stdio 的客户端可直接使用启动程序的完整路径，无需参数。建议将启动超时设为 30 秒，工具调用超时设为 150 秒。[源码安装与开发说明](CONTRIBUTING.md)。

<a id="usage"></a>
## 使用示例

可以直接提出“用 Word 写一份带标题、三线表和公式的报告，同时导出 PDF，重开文档核对表格”。也可以用 `office_examples` 获取示例，参数 `app` 可选 `word`、`excel`、`powerpoint`。下面的 `excel_workbook` 请求会生成带公式和图表的工作簿。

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

用 `{"source":"counts.xlsx","actions":[{"op":"read","range":"B4"}]}` 读回 B4，结果应为 12。再次运行时请更换输出文件名。

- 建议使用已存在本地目录的绝对路径。相对路径从服务工作目录解析。可为服务设置环境变量 `OFFICE_MCP_ROOT`，将文件读写限定在指定的现有目录内。
- 省略 `source` 可新建文档。修改已有文件要给出新的 `output` 路径。只读操作可仅传 `source` 和 `actions`。可选的 `pdf` 也必须是新路径。每批最多执行 100 个操作。
- 每次调用使用独立的工作进程和文档副本，返回操作结果、输出路径和运行诊断。原生文件与 PDF 分别写入，如果 PDF 写入失败，重试前请检查是否已生成原生文件。

## 适用边界

限可信、本地、未加密的 DOCX、XLSX 和 PPTX 文件，输入最大 128 MiB。详见[安全说明](SECURITY.md)。已有 PowerPoint 进程时，演示文稿操作会停止以保护现有会话。操作期间避免同时启动对应程序。加载项、首次运行或授权对话框可能打断后台操作。仅面向已登录的 Windows 桌面。CI 验证安装包及离线测试，[实机验证范围](docs/validation.md)另列。

## 开源与来源

采用 [MIT 许可](LICENSE)。项目源自对 [Microsoft UFO](https://github.com/microsoft/UFO) 的本地验证，由社区独立维护，与微软官方无隶属关系。[第三方声明](NOTICE.md) · [版本记录](CHANGELOG.md)
