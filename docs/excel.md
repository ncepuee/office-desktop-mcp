# Excel 工作簿

使用 `excel_workbook` 一次提交一组按顺序执行的 `actions`。省略 `source` 时新建工作簿。已有工作簿请用 `source` 指定受信任的本地 `.xlsx` 文件，修改结果写入新的 `output`。如需 PDF，在同一请求中提供新的 `pdf` 路径。下列相对路径基于服务工作目录或已配置的 `OFFICE_MCP_ROOT`。再次运行前请换用未占用的输出名。

## 生成包含公式和图表的工作簿

```json
{
  "output": "measurements.xlsx",
  "pdf": "measurements.pdf",
  "actions": [
    {"op": "rename_sheet", "sheet": 1, "name": "测量结果"},
    {"op": "write", "sheet": "测量结果", "start": "A1", "values": [
      ["样本", "功率 (W)"],
      ["A", 10], ["B", 20], ["C", 30], ["合计", null]
    ]},
    {"op": "format", "range": "A1:B1", "bold": true, "font_color": "#FFFFFF", "fill": "#185882"},
    {"op": "formula", "cell": "B5", "formula": "=SUM(B2:B4)"},
    {"op": "format", "range": "B2:B5", "number_format": "0.00"},
    {"op": "format", "range": "A1:B5", "autofit": true},
    {"op": "chart", "range": "A1:B4", "anchor": "D2", "kind": "column", "title": "样本功率"}
  ]
}
```

单元格 B5 的计算结果为 60。图表使用 Excel 原生对象，数据源排除了合计行。

## 读取数据和公式

```json
{
  "source": "measurements.xlsx",
  "actions": [
    {"op": "inspect"},
    {"op": "read", "sheet": "测量结果", "range": "A1:B5", "include_formulas": true},
    {"op": "markdown", "sheet": 1, "range": "A1:B5"}
  ]
}
```

`inspect` 返回各工作表的编号、名称、已用区域的行列数和嵌入图表数。`read` 返回二维数组 `values`，单个单元格也保留二维结构。启用 `include_formulas` 后，`formulas_or_constants` 另行返回公式表达式和常量。日期按 Excel 序列值读取。Markdown 用第一行作表头，竖线和换行会转义。

## 调整列顺序并保留原表

```json
{
  "source": "measurements.xlsx",
  "output": "reordered.xlsx",
  "actions": [
    {"op": "project_columns", "sheet": "测量结果", "range": "A1:B5", "name": "按功率列在前", "order": [2, 1]}
  ]
}
```

`order` 的列序号从所选区域的第一列开始计数，须包含全部列，且每个序号只出现一次。结果值从新工作表 A1 开始写入。原表保留公式、样式和图表，新工作表仅保留值。

## 操作约束

- 除 `inspect`、`add_sheet` 外，`sheet` 可填从 1 开始的工作表序号，默认 1，也可填大小写精确匹配的名称。找不到时请求失败。`add_sheet` 使用 `name` 命名新工作表，`rename_sheet` 用来给指定工作表改名。
- `range` 使用如 `B2`、`B2:E40` 的本表 A1 地址，单次操作最多 10,000 个单元格。文本总量上限为 200,000 个字符。请按需分块读取。
- `write` 接受矩形二维数组，`start` 默认为 `A1`。数值使用 JSON 数字，`null` 清空对应单元格。字符串按照文本写入。长编号和带前导零的编号应使用字符串。
- `formula` 支持单个本表区域上的 `SUM`、`AVERAGE`、`COUNT`、`MIN`、`MAX`、`STDEV.S`，或两个本表单元格或数值之间的一次加减乘除，如 `=B2*C2`。不接受嵌套、跨工作表、外部链接或任意 Excel 表达式。避免循环引用。
- `format` 支持 `bold`、`font_size`、`font_color`、`fill`、`autofit` 和 `number_format`。颜色为六位 RGB，可带 #。可用数字格式为 `General`、`0`、`0.00`、`0.000`、`0.00%`、`0.00E+00` 和 `yyyy-mm-dd`。
- `chart` 按列取数。`anchor` 是左上角单元格，`kind` 可取 `column`、`bar`、`line`、`scatter` 或 `pie`。`width` 和 `height` 的单位为磅，默认为 360 × 220。
