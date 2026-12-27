# PowerPoint 原生编辑

使用 `powerpoint_presentation`，按列表顺序执行 `actions`。程序直接访问 PowerPoint 的演示文稿对象，无需选中窗口、进入放映模式或模拟鼠标。新建时从零页开始。编辑已有文件时用 `source` 指定输入文件，`output` 指定新的 PPTX 文件名。输出目录应已存在，输出文件名不得与现有文件重名。需要同时导出 PDF 时提供 `pdf`。

## 新建流程图

以下示例创建一张宽屏幻灯片。两端使用 PowerPoint 连接点，日后在 PowerPoint 中移动节点时，箭头仍与图形连接。

```json
{
  "output": "study-flow.pptx",
  "pdf": "study-flow.pdf",
  "actions": [
    {"op": "page_size", "width": 960, "height": 540},
    {"op": "add_slide", "background": "#F5F8F9"},
    {"op": "text_box", "slide": 1, "name": "title", "x": 70, "y": 65, "width": 820, "height": 66, "text": "模型验证流程", "font": "Microsoft YaHei", "size": 34, "bold": true},
    {"op": "shape", "slide": 1, "name": "train", "kind": "rounded", "x": 70, "y": 220, "width": 340, "height": 104, "fill": "#173A55", "text": "参数辨识", "font": "Microsoft YaHei", "size": 23, "color": "#FFFFFF"},
    {"op": "shape", "slide": 1, "name": "test", "kind": "rounded", "x": 550, "y": 220, "width": 340, "height": 104, "fill": "#14746F", "text": "独立样本验证", "font": "Microsoft YaHei", "size": 23, "color": "#FFFFFF"},
    {"op": "connect", "slide": 1, "name": "flow", "source": "train", "target": "test", "weight": 2.5}
  ]
}
```

## 读取并另存为新版本

先核实页码、对象名与画布尺寸。返回值中的 `slide_count` 是总页数，`slides[].shapes` 包含对象名称、坐标、尺寸，以及文本、表格预览或连接关系。

```json
{
  "source": "study-flow.pptx",
  "actions": [{"op": "read", "slide": 1}]
}
```

按名称替换文本，修改布局，再追加一页带有原生表格的幻灯片。表格中的数值仅供演示。

```json
{
  "source": "study-flow.pptx",
  "output": "study-flow-v2.pptx",
  "actions": [
    {"op": "set_text", "slide": 1, "name": "test", "text": "留出样本验证", "bold": true},
    {"op": "move", "slide": 1, "name": "title", "x": 70, "y": 80, "width": 820, "height": 66},
    {"op": "background", "slide": 1, "color": "#FFFFFF"},
    {"op": "add_slide"},
    {"op": "text_box", "slide": 2, "name": "title", "text": "样本划分", "font": "Microsoft YaHei", "bold": true, "size": 34, "x": 70, "y": 80, "width": 820, "height": 66},
    {"op": "table", "slide": 2, "name": "groups", "x": 70, "y": 185, "width": 820, "height": 185, "font": "Microsoft YaHei", "size": 20, "rows": [["组别", "样本量"], ["训练组", "80"], ["验证组", "20"]]}
  ]
}
```

## 参数约定

- 页码和连接点编号从 1 开始。对象名在同一页内应唯一，匹配时不区分大小写。无法匹配或出现重名时会报错。只能按名称访问顶层对象。
- 坐标以左上角为原点，向右和向下为正。尺寸、位置、字号和线宽以磅为单位，72 磅等于 1 英寸。颜色使用 `RRGGBB` 或 `#RRGGBB`。
- `page_size` 仅用于还没有幻灯片的文稿。新页默认追加到末尾，也可在 `add_slide` 中用 `position` 插入，后面页面的编号将相应移动。
- `text_box` 和 `shape` 支持 `font`、`size`、`bold`、`color` 和 `align`。对齐方式为 `left`、`center`、`right`。图形 `kind` 支持 `rectangle`、`rounded`、`ellipse`、`diamond`、`arrow`。可选 `outline` 描边色，`fill` 设为 `null` 时无填充。长文本可能溢出，请核对版面。
- `connect` 的 `style` 支持 `straight`、`elbow`、`curve`。默认自动寻找连接点。若需固定位置，同时提供 `source_site` 和 `target_site`。`arrow` 设为 `false` 可去掉箭头。修改连接线位置时移动端点图形。
- `table` 需要等宽的字符串行，每张表最多 75 行、30 列。设置 `header: false` 可取消首行强调。
- `set_text` 整体替换文本框或自选图形中的文本，不保留所有行内混排。编辑表格单元格或组合内部对象不属于此操作。
- `read` 省略 `slide` 时可用 `start` 和 `limit` 分页，默认从第 1 页开始读取 5 页，每次最多 20 页。每页默认读取前 50 个对象，可用 `max_shapes` 调高到 200。每个文本对象预览最多 2000 字符，表格预览最多 5 行 8 列，每格 120 字符。
