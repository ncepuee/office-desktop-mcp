# Visio Desktop MCP · Visio 绘图与公式

## Set up Microsoft Visio · 接入微软 Visio

Use a licensed desktop installation of Visio, .NET 10 SDK and a signed-in Windows session. The [Microsoft provider](https://microsoft.github.io/Visio-Desktop-MCP-Server/setup/clients/) is a separately licensed preview for evaluation. Check its NuGet license before installing. This guide pins the version tested with this release. The eight drawing tools work without equation services.

使用已授权的桌面 Visio、.NET 10 SDK 和已登录的 Windows 会话。微软服务为单独授权的评估用预览版，请先查看 NuGet 包内许可。本例固定使用实测版本，八个绘图工具均可独立运行。

Run in PowerShell with a fresh tool directory. The script prints a configuration block and leaves client settings untouched. 在 PowerShell 中运行，使用新目录安装。命令仅输出配置片段，不会修改客户端设置。

```powershell
$tools = Join-Path $env:LOCALAPPDATA "Programs\office-visio-provider"
dotnet tool install Microsoft.Visio.Mcp --version 1.0.0-preview.60663490 --tool-path $tools
if ($LASTEXITCODE) { throw "Provider installation failed" }
$dll = @(Get-ChildItem -LiteralPath $tools -Recurse -Force -File -Filter VisioMCPServer.dll)
if ($dll.Count -ne 1) { throw "Expected one Visio MCP entry point" }
$dotnet = (Get-Command dotnet.exe).Source
"[mcp_servers.office-desktop-mcp.env]"
"OFFICE_MCP_DOTNET = '$dotnet'"
"OFFICE_MCP_VISIO_DLL = '$($dll[0].FullName)'"
```

Merge the printed keys into the server’s existing environment in `~/.codex/config.toml`. Use one table header. Keep the entire tool directory. Restart the client and check that `office_status.visio.providers.VisioMCPServer` reports `ready=true` and `tools=8`. The combined server now exposes 13 tools. Only then disable a duplicate standalone `visio-local` entry. Recheck the path after a provider upgrade.

把输出的键值合并到 Codex 用户配置中已有的服务环境节，不要重复创建表头。保留完整的工具目录。重启客户端，确认服务已就绪且合计提供 13 个工具，再停用原有的独立 Visio 入口。升级服务后请复核路径。

Use a fresh path for each drawing. Call `manage_document` with `action="create"`, keep the returned `diagramId`, and look up a suitable `masterId` using `content_search`. Use `get_visual_model_schema` before sending JSON strings to `create_diagram` or `update_diagram`. Read and validate the result. Export first, save explicitly to a new `outputPath`, close the drawing and finally call `manage_visio` with `action="close"`. A native export may mark a drawing as modified. A request for confirmation means unsaved changes remain. Never retry a write blindly after disconnection.

## Optional equation providers · 可选外部公式服务

These services are separate installations. The following settings apply only to users who already have authorized copies. Add each applicable key to the same environment table. Use the trusted provider's absolute path in place of each placeholder. The `visio-equations` extra installs the Python dependency `lxml` for the Visio equation provider. It does not install a provider. Use the Office server's own Python environment for provider dependencies.

本项目仅提供连接器。已获授权并安装外部服务的用户，可按需把下面的键加入同一环境节，替换为可信脚本的实际绝对路径。用 Office 服务所在的 Python 环境安装所需依赖。源码安装选项 `python -m pip install ".[visio-equations]"` 可为外部 Visio 公式服务安装 `lxml`。使用 wheel 安装时也可单独安装 `lxml>=4.9`。

```toml
OFFICE_MCP_MATHTYPE2VISIO = '<absolute path to the Visio equation provider>/scripts/mcp_server.py'
OFFICE_MCP_MATHTYPE2WORD = '<absolute path to the Word equation provider>/scripts/mcp_server.py'
```

- 绘图服务直接运行指定版本的本地入口。请保留完整的 NuGet 安装目录。清理缓存或升级包后，核实路径、工具定义及许可证。配置文件不接受工具调用方传来的可执行路径。
- 绘图服务始终接收 `VISIO_APP_VISIBLE=false`。[微软运行配置](https://microsoft.github.io/Visio-Desktop-MCP-Server/configuration/runtime/)说明了隐藏模式的桌面要求。本机冷启动可能短暂显示 Visio 启动画面和窗口，文档操作期间隐藏。同一批操作复用实例。
- `VISIO_MCP_ROOT` 是默认输出目录。它不会限制文件访问范围。请始终使用可信文件和新输出路径。启用基础 Office 的 `OFFICE_MCP_ROOT` 目录限制时，两个 Visio 服务均不加载。
- 通过 MCP 调用 `office_status`，检查 `visio.providers` 中各项的 `ready` 和 `tools`，正常分别为 8 和 5。缺少任意可选服务时，其他服务仍能工作。`--doctor` 只检查配置和 COM 注册。公式工具的依赖状态由 `probe_mathtype2visio` 检查。

## 工具清单

| 工具 | 用途 |
|---|---|
| `manage_visio` | 按需打开、关闭本会话的实例，更新模具索引 |
| `manage_document` | 新建、打开、保存、关闭、导出，管理页面和主题 |
| `content_search` | 检索本机已安装的形状、模具和模板 |
| `get_visual_model_schema` | 读取绘图模型和编辑操作的 JSON 定义 |
| `create_diagram` | 按模型在已有页面中创建原生图形与连接线 |
| `read_diagram` | 读取结构、几何、格式和连接关系，支持按块读取 |
| `update_diagram` | 批量更新节点、边、图层及容器 |
| `validate_diagram` | 检查文字溢出、连接线遮挡等问题 |
| `probe_mathtype2visio` | 分别检查 DOCX 公式导入和 LaTeX 转换环境 |
| `inspect_visio_equations` | 核对图纸中的公式、原生数据、预览与字号 |
| `insert_visio_equation` | 在新图或已有图纸副本中插入一条 LaTeX 公式 |
| `insert_visio_equations` | 按列表批量插入 LaTeX 公式 |
| `import_visio_equations` | 依次导入 Word 正文中已有的 MathType 公式 |

## 示例工作流

1. 调用 `office_examples`，传入 `{"app":"visio"}` 获取步骤。用 `manage_document` 和 `{"action":"create"}` 新建图纸，记录实际返回的 `diagramId`。为现有图纸工作时，先制作副本，再用 `open` 打开目标副本。
2. 用 `content_search` 检索本机流程图模具。比如传入 `{"stencil":"BASFLO_M.VSSX","type":"shape"}`，在结果中选取合适的 `masterId`。使用 `get_visual_model_schema` 返回的结构构造模型。`create_diagram.visualModelJson` 和 `update_diagram.operations` 都传 JSON 字符串。页序号用字符串 `"1"`。
3. 调用 `read_diagram`，提供 `diagramId` 与 `target={"kind":"document"}`。若有多个数据块，按返回的 `nextChunkOffset` 继续读取。完成修改后用 `validate_diagram` 检查版面。
4. 在 `manage_document` 中先 `export` 再 `save`，两次均显式填写全新的 `outputPath`。导出 PDF 不传页码，导出单页 PNG 时传 `pages=["1"]`。部分导出会使图纸再次处于未保存状态。遇到 `requiresConfirmation=true` 请核对修改并保存到新文件，不要自动丢弃。
5. 对每张已保存的图调用 `manage_document` 的 `close`。再把已关闭的 VSDX 传给公式工具。导入三个 Word 公式的参数示例如下。坐标是以页面左下角为原点、单位为毫米的中心点，按正文公式顺序一一对应。此例适用于 243.84 × 71.12 mm 的单页框图。

```json
{
  "docx_path": "D:/Drawings/formulas.docx",
  "input_path": "D:/Drawings/blocks.vsdx",
  "output_path": "D:/Drawings/blocks-with-formulas.vsdx",
  "placements": [
    {"x_mm": 43.18, "y_mm": 27.686},
    {"x_mm": 121.92, "y_mm": 27.686},
    {"x_mm": 200.66, "y_mm": 27.686}
  ]
}
```

6. 调用 `inspect_visio_equations` 检查新文件。可再用 `manage_document` 打开副本、导出 PDF 并另存。完成后先关闭图纸，再调用 `manage_visio` 和 `{"action":"close"}`。断线后需重新打开已保存的文件并取得当前会话的 ID。不要自动重放写入请求。

## 本机验证与导出注意事项

在此构建中，新 Codex 会话已分别调用 18 个工具。验证包括创建三节点、两连接线图纸，按逻辑 ID 修改标签，保存后重开并读回，随后把 Word 中的三个 MathType 对象导入图纸副本。Visio 再次另存后，三个公式仍有独立的原生数据和 EMF 预览。没有进行交互式双击检查。

本机测试中，带有多个不同宽度 MathType 对象的图纸直接导出 PDF 时，`print` 和 `screen` 均出现部分公式横向缩放异常。核对 PDF 的实际显示效果。若文字重叠，可按页导出 300 dpi PNG 并以图片形式放入 PDF 供预览，保留原 VSDX 用于编辑。

微软接口的完整参数和保存语义见[官方工具文档](https://microsoft.github.io/Visio-Desktop-MCP-Server/tools/manage-document/)。
