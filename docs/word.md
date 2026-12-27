# Word 文档

`word_document` 按顺序执行 `actions` 中的操作。省略 `source` 可从空白文档开始。要编辑已有文件，请指定本地 `.docx` 源文件和一个尚不存在的 `output` 路径。读回内容时只传 `source` 与读取操作即可。

## 创建一页研究记录

以下 JSON 是一次工具调用的参数。所有路径的父目录须已存在。

```json
{
  "output": "study-notes.docx",
  "pdf": "study-notes.pdf",
  "actions": [
    {"op": "append_paragraph", "text": "测量结果", "heading": 1},
    {"op": "append_paragraph", "text": "试验组 A 的测量值为 17。"},
    {"op": "format", "text": "试验组 A", "bold": true, "font_east_asia": "宋体", "size_pt": 12},
    {"op": "equation", "linear": "x^2+y^2=z^2"},
    {"op": "add_table", "rows": [["组别", "测量值"], ["A", "17"], ["B", "29"]], "three_line": true},
    {"op": "format", "table": 1, "alignment": "center"}
  ]
}
```

## 编辑副本

```json
{
  "source": "study-notes.docx",
  "output": "study-notes-reviewed.docx",
  "actions": [
    {"op": "replace", "find": "测量结果", "replacement": "测量结果与复核"},
    {"op": "format", "paragraph": 1, "alignment": "center"},
    {"op": "comment", "text": "试验组 A", "occurrence": 1, "comment": "请复核仪器编号。"}
  ]
}
```

批注由当前 Word 用户创建，文件可能包含 Office 账户的作者信息。对外共享前请检查文档属性和批注。

## 读回内容

```json
{
  "source": "study-notes-reviewed.docx",
  "actions": [
    {"op": "inspect", "start": 0, "max_chars": 4000},
    {"op": "read_table", "table": 1, "start_row": 1, "max_rows": 30}
  ]
}
```

## 操作参数

| 操作 | 用法 |
|---|---|
| `inspect` | 返回正文片段 `text`、位置 `start` 与 `end`、正文长度 `length`，以及段落、表格、批注、原生公式数量。每次最多返回 32,000 个 Word 位置。以本次 `end` 作为下一次 `start`，直到 `end == length`。 |
| `append_paragraph` | 追加一段纯文本 `text`。省略 `heading` 或设为 0 时使用 Word 正文样式，1 至 9 对应内置标题级别。多段文字请分多次操作。 |
| `replace` | 从正文开头按大小写精确查找 `find`，默认只替换首处。设置 `limit` 可替换最多 500 处不重叠的匹配。把 `replacement` 设为空字符串可删除匹配文本。未命中时报告错误。 |
| `format` | 选择一个目标，并指定至少一项样式。目标可为 `text` 加可选的 `occurrence`、`paragraph`、`table`，或同时指定 `start` 和 `end`。 |
| `add_table` | 在文末创建原生表格。`rows` 为列数相同的二维字符串数组，每个表格最多 500 行、63 列、2,000 个单元格。默认显示边框，首行加粗并作为跨页重复标题。可设 `borders` 或 `header` 为 `false`。 |
| `read_table` | 读取指定序号的规则表格，返回 `rows`、`total_rows`、`columns`、`end_row`。每次最多 100 行。下一页从 `end_row + 1` 开始。合并、嵌套或不规则单元格不在支持范围内。 |
| `comment` | 将 `comment` 作为原生批注锚定到第 `occurrence` 次出现的 `text`。 |
| `equation` | 从 `linear` 追加 [Word 原生公式](https://learn.microsoft.com/en-us/office/vba/api/word.omaths.add)。请使用 Word 支持的 UnicodeMath 线性输入，复杂表达式请打开副本检查排版。 |
| `mathtype` | 接入外部服务后，接收 `latex` 并插入可编辑的 MathType OLE 对象。读回时 `inspect.mathtype` 统计正文中的 MathType 对象，`inspect.equations` 统计 Word 原生公式。 |

### 在后台插入 MathType 公式

安装并配置外部公式服务后，`word_document` 支持独立成段的 MathType 公式。需要桌面 Word、已加载的 MathType Commands 模板、PowerShell 7 和单独安装的 MathType2Word MCP。本项目通过本地 stdio 调用该服务，安装包不含 MathType2Word。使用前在 Office Desktop MCP 的环境中设置 `OFFICE_MCP_MATHTYPE2WORD`，指向可信的 `scripts/mcp_server.py` 绝对路径。该路径由本机配置指定，文档请求无法传入脚本路径。`office_status.mathtype2word_configured` 仅检查入口路径，实际渲染依赖本机 Word 与 MathType 环境。

```json
{
  "output": "response.docx",
  "pdf": "response.pdf",
  "actions": [
    {"op": "append_paragraph", "text": "一阶系统的传递函数见式{{ref-a}}。"},
    {"op": "mathtype", "latex": "H(s)=\\frac{K}{1+sT}", "references": ["{{ref-a}}"]},
    {"op": "append_paragraph", "text": "另一个不带编号的公式如下。"},
    {"op": "mathtype", "latex": "y=2x", "numbered": false}
  ]
}
```

- 省略 `marker` 时按动作顺序在文末插入。修改已有文档时，可指定 `source` 和新 `output`，用 `marker` 指向正文中唯一且独占一段的占位符。正文中的每个交叉引用占位符也须唯一。每批公式和引用合计最多 24 个。
- 公式默认带 MathType 原生右编号，`numbered: false` 可省略编号。每个公式最多 12 处 `references`。无编号公式不接受引用。
- Word 先完成常规操作并写入占位符，再由 MathType2Word 成批转换和核查，最后通过 Word 重开检查并按需生成 PDF。同批次的 `inspect` 和位置结果来自转换前的草稿。要获取最终位置，请对输出副本再次调用 `inspect`。
- 成功时检查返回的 `mathtype.counts`、`mathtype.quality.native_checked`、`mathtype.quality.references` 和 `mathtype.quality.issues`。公式渲染阶段的 `any_word_or_mathtype_window_observed` 覆盖本次采样时桌面上的全部 Word 和 MathType 进程，包含已打开的窗口。采样失败时返回 `null`。
- 此功能用于插入公式。原生 Word 公式继续使用 `equation` 和 `linear`。若 MathType 转换失败，工具会报错并保留源文档，不会把公式改成图片或换用其他公式类型。

### 定位与格式

- 科研三线表可在 `add_table` 中设置 `three_line: true`。上、下边线各 1.5 磅，表头下方分隔线 0.75 磅，不绘制竖线。此模式需要表头、至少一行数据，并保持 `header` 和 `borders` 为默认的 `true`。
- 段落、表格、行号以及文本出现次数均从 1 开始。段落计数包含空段和表格单元格里的段落。文本匹配支持前 500 次出现，匹配词最长 120 个字符。
- `start` 和 `end` 是 Word 正文的零基位置，包含起点、不包含终点。正文片段可能带有段落符和单元格结束标记。遇到域、公式或扩展字符时，直接使用 Word 返回的位置，避免按导出的纯文本长度推算。插入、替换后位置可能改变。
- 字体属性包括 `font`、`font_east_asia`、`size_pt`、`bold`、`italic`。对齐属性 `alignment` 支持 `left`、`center`、`right`、`justify`，影响目标所在的整段。省略的样式属性保持原值。
- 查找、替换和格式化使用文档的 [Range 对象](https://learn.microsoft.com/en-us/office/vba/api/word.range)，不移动桌面光标。搜索范围为主文档正文，不涵盖页眉、页脚、浮动文本框等其他区域。处理复杂域、公式和混合格式时请核对输出副本。
