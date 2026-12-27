<p align="center"><img src="https://raw.githubusercontent.com/ncepuee/office-desktop-mcp/main/assets/logo.svg" width="104" height="104" alt="Office Desktop MCP"></p>
<h1 align="center">Office Desktop MCP</h1>
<p align="center"><a href="README.md">English</a> · 简体中文</p>
<p align="center">一个本地 MCP 入口，连接 Word、Excel、PowerPoint 和可选的 Visio。</p>
<p align="center">
  <a href="https://github.com/ncepuee/office-desktop-mcp/releases/tag/v1.1.0"><img alt="Release v1.1.0" src="https://img.shields.io/badge/release-v1.1.0-1670c4"></a>
  <a href="https://github.com/ncepuee/office-desktop-mcp/actions/workflows/ci.yml"><img alt="Windows CI" src="https://github.com/ncepuee/office-desktop-mcp/actions/workflows/ci.yml/badge.svg?branch=main"></a>
  <a href="https://www.python.org/downloads/windows/"><img alt="Python 3.11+" src="https://img.shields.io/badge/python-3.11%2B-3776ab"></a>
  <a href="LICENSE"><img alt="MIT License" src="https://img.shields.io/badge/license-MIT-197765"></a>
  <a href="https://github.com/ncepuee/office-desktop-mcp/stargazers"><img alt="GitHub stars" src="https://img.shields.io/github/stars/ncepuee/office-desktop-mcp?style=flat"></a>
</p>
<p align="center"><a href="#install">安装</a> · <a href="#usage">使用</a> · <a href="SECURITY.md">安全</a> · <a href="CONTRIBUTING.md">贡献</a></p>

[下载 Windows 安装包](https://github.com/ncepuee/office-desktop-mcp/releases/download/v1.1.0/office_desktop_mcp-1.1.0-py3-none-any.whl) · [SHA-256](https://github.com/ncepuee/office-desktop-mcp/releases/download/v1.1.0/SHA256SUMS.txt) · [Release v1.1.0](https://github.com/ncepuee/office-desktop-mcp/releases/tag/v1.1.0)

通过 Codex 等本地 stdio 客户端生成可继续编辑的 Office 文件。Word、Excel 和 PowerPoint 操作副本，修改结果写入新路径。**Visio 会跨调用保留图纸**，请在关闭前显式另存到新路径。

| 配置 | 可用工具数 | 功能 |
|---|---:|---|
| 基础安装 | 5 | [Word](docs/word.md) 段落、三线表与原生公式，[Excel](docs/excel.md) 公式与图表，[PowerPoint](docs/powerpoint.md) 幻灯片与连接线，以及状态查询和调用示例 |
| 接入[微软 Visio Desktop MCP](docs/visio.md) | 13 | 检索模具，创建与编辑原生形状，读取连接关系，检查布局，保存 VSDX 并导出页面 |
| 再接入兼容的外部 Visio 公式服务 | 18 | 环境探测、单条和批量插入公式、从 Word 导入公式、检查嵌入对象 |

**安装包包含 Office 基础工具和连接器。** 桌面软件和可选服务需要另行获得授权并安装。接入兼容的 Word 公式服务后，`word_document` 可使用 `mathtype` 操作。Word 原生公式可独立使用。本仓库不分发两个外部 MathType 服务的实现。

<a id="install"></a>
## 在 Windows 上安装

使用已登录的 Windows 桌面、已授权的 Office、Python 3.11+ 和本地 MCP 客户端。请先完成所需应用的首次启动设置。以下命令使用 PowerShell、Codex CLI 和 PATH 中的 Python。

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

新开 Codex 会话，调用 `office_status` 查看应用和服务状态。其他 stdio 客户端可将启动程序的绝对路径设为命令，参数留空。建议启动超时 30 秒，常规文档作业超时 150 秒。长时间联动任务可在现有服务配置节中设置 `tool_timeout_sec = 1200`。

**从 1.0.0 升级**时，用原虚拟环境的 Python 安装上方的新版 wheel，保留现有注册并重启客户端。回退时重新安装[上一版安装包](https://github.com/ncepuee/office-desktop-mcp/releases/tag/v1.0.0)，并恢复原客户端设置。

## 启用 Visio

按 [Visio 配置与工具指南](docs/visio.md) 使用 .NET 10 安装微软预览版，再指定本机服务入口。绘图功能无需私有公式服务。`office_status` 确认 8 个 Visio 工具就绪后，可停用重复的 `visio-local` 注册。

<a id="usage"></a>
## 使用示例

可直接提出“绘制一张含三个步骤和两条连接线的 Visio 流程图，检查布局，导出 PNG，另存为可编辑的 VSDX，使用新文件名”。用 `office_examples` 和参数 `{"app":"visio"}` 查看调用流程。请在同一会话中沿用返回的 `diagramId`。保存行为见[微软文档](https://microsoft.github.io/Visio-Desktop-MCP-Server/tools/manage-document/)。

没有 Visio 也可在可写目录中试用下面的 `excel_workbook` 请求。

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

用 `{"source":"counts.xlsx","actions":[{"op":"read","range":"B4"}]}` 读回 B4，结果应为 **12**。再次运行时请换用新的输出文件名。

## 使用边界与安全

- 只处理可信本地文件。基础工具支持未加密、最大 128 MiB 的 DOCX、XLSX、PPTX，每次最多执行 100 个有序操作。操作演示文稿前请先关闭 PowerPoint。
- `OFFICE_MCP_ROOT` 限定基础工具的路径，同时停用两个 Visio 服务。`VISIO_MCP_ROOT` 仅指定图纸的默认输出目录。详见[文件与会话安全说明](SECURITY.md)。
- Visio 冷启动时可能短暂显示窗口。导出含多个公式的 PDF 时，请检查公式是否出现横向变形。[验证报告](docs/validation.md)分别记录 CI 和桌面实测范围。

## 许可与来源

社区独立维护，采用 [MIT 许可](LICENSE)，源自对 [Microsoft UFO](https://github.com/microsoft/UFO) 的本地验证。外部软件各自适用其许可条款。[第三方声明](NOTICE.md) · [版本记录](CHANGELOG.md) · [贡献指南](CONTRIBUTING.md)
