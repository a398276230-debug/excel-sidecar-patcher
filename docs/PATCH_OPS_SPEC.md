# `excel_sidecar_patcher.py` 权威规范（CLI & JSON Patch Ops Spec）

> **注意**：本文档是 `excel_sidecar_patcher.py` 的唯一真实接口规范，逐项对齐源码实现。同目录下的 `CLI_BATCH_WRITE_SKILL.md`、`EXPLORE_SKILL.md`、`SAFE_EDITING_SKILL.md` 仅为 `PSU3D0/agent-spreadsheet`（`asp` CLI）的设计参考资料，不适用于本脚本。

---

## 1. 运行依赖与设计边界

- **运行环境**：Python `>= 3.9`，仅依赖 `openpyxl >= 3.1.0`（纯 Python，无二进制外部依赖）。
- **无损公式铁律**：`sidecar` 与 `patch` 固定以 `openpyxl.load_workbook(..., data_only=False)` 加载工作簿，确保未触碰的公式（如 `=SUM(B2:B10)`）、合并单元格与工作表结构在回写后完整保留。
- **数据读取回退**：`clean-table` 默认以 `data_only=True` 读取缓存计算值；若某公式单元格尚未在 Excel 中生成缓存值（读出为 `None`），会自动回退读取 `data_only=False` 中的原始公式文本（如 `=SUM(...)`），避免空白丢失。

---

## 2. CLI 子命令与参数规范

入口命令：

```bash
python excel_sidecar_patcher.py <subcommand> [options]
# 或通过 pip / uv 安装后：
excel-sidecar-patcher <subcommand> [options]
```

### 2.1 `sidecar` — 提取压缩样式与结构旁路 JSON

将工作表的有效维度、合并区域、单元格底色与字体特征提取并压缩为 2D 连续矩形区间（例如 `["B3:C5", "E10"]`）。

```bash
python excel_sidecar_patcher.py sidecar <xlsx> [--sheet SHEET] [--out OUT_JSON]
```

| 参数 | 必填 | 默认值 | 说明 |
| :--- | :---: | :--- | :--- |
| `xlsx` | 是 | — | 输入 `.xlsx` 文件路径 |
| `--sheet` | 否 | 当前活动工作表 | 指定工作表名称；未指定时优先取活动表，若活动指针为空则回退首个可见工作表 |
| `--out` | 否 | 标准输出 (`stdout`) | 将 JSON 结果写入指定文件（自动创建父目录，UTF-8 编码） |

**输出 JSON 结构**：

```json
{
  "sheet": "Sheet1",
  "dimensions": "A1:E20",
  "merges": ["A2:A3"],
  "fills": {
    "黄荧光": ["D3"],
    "灰底": ["A1:E1"]
  },
  "fonts": {
    "加粗": ["A1:E1"],
    "红字": ["D4:D6"]
  }
}
```

**颜色与字体识别规则**：
- **Office 主题色（DrawingML `theme1.xml`）还原**：优先解析工作簿内嵌 `xl/theme/theme1.xml`（缺失时回退标准 Office 默认 0~11 号主题调色板），并按微软 HLS `tint` 算法还原真实 RGB 后再归类；因此主题灰底（如“白色，背景 1，深色 15%” → `#D9D9D9`）和主题灰字（`#808080`）可准确归类为 `灰底` / `灰字`。
- **未着色 `solid` 过滤**：`openpyxl` 默认空 `Color(rgb="00000000")`（Alpha `00`）不会误判为黑色底纹；显式黑底 `FF000000` 输出为 `#000000`。
- **底色语义标签**：`黄荧光`、`绿底`、`红底`、`蓝底`、`橙底`、`灰底`；未命中语义色相区间的非白实心填充输出为 `#RRGGBB`。近白背景（`L >= 0.98` 且 `S <= 0.05`）忽略不输出。
- **字体语义标签**：`加粗`、`斜体`、`删除线`、`红字`、`绿字`、`蓝字`、`黄字`、`灰字`；其余非黑自定义字色输出为 `#RRGGBB字`。近黑默认字色（`L <= 0.18` 且 `S <= 0.20`）忽略不输出。

---

### 2.2 `clean-table` — 导出纯净无样式文本表格

```bash
python excel_sidecar_patcher.py clean-table <xlsx> [--sheet SHEET] [--format {markdown,tsv,csv}] [--no-fill-merges] [--out OUT_FILE]
```

| 参数 | 必填 | 默认值 | 说明 |
| :--- | :---: | :--- | :--- |
| `xlsx` | 是 | — | 输入 `.xlsx` 文件路径 |
| `--sheet` | 否 | 当前活动工作表 | 指定工作表名称 |
| `--format` | 否 | `markdown` | 输出格式：`markdown`、`tsv` 或 `csv` |
| `--no-fill-merges` | 否 | `False`（默认开启前向填充） | 关闭合并单元格值前向填充，仅保留左上角锚点单元格值 |
| `--out` | 否 | 标准输出 (`stdout`) | 输出文件路径（自动创建父目录，UTF-8 编码，Windows 下 CSV 保证无 `\r\r\n` 空行） |

**格式细节**：
- 完全空白工作表（无数据且无合并单元格）返回空字符串 `""`。
- 整数值浮点数（如 `42.0`）自动简化为 `"42"`，其余浮点数按 `:.6g` 格式化。
- `markdown` 模式自动转义 `|` 为 `\|`，并将单元格内换行符转为 `<br>`。
- `tsv` 模式将单元格内的制表符 `\t` 与换行符替换为空格。
- `csv` 模式遵循标准 RFC 4180 引号转义，统一使用 `\n` 行分隔符。

---

### 2.3 `patch` — 执行声明式 JSON Patch Ops

```bash
python excel_sidecar_patcher.py patch <xlsx> --ops <OPS_JSON_OR_FILE> [--out OUT_XLSX] [--sheet DEFAULT_SHEET]
```

| 参数 | 必填 | 默认值 | 说明 |
| :--- | :---: | :--- | :--- |
| `xlsx` | 是 | — | 源 `.xlsx` 文件路径 |
| `--ops` | 是 | — | 补丁文件路径（支持 `patches.json` 或 `@patches.json`，兼容 UTF-8 与 UTF-8 BOM），或内联 JSON 字符串 |
| `--out` | 否 | 覆盖源 `xlsx` | 修改后的输出 `.xlsx` 路径（自动创建父目录） |
| `--sheet` | 否 | 当前活动工作表 | 当单条 op 未指定 `"sheet"` 时使用的默认工作表名 |

**`--ops` 支持的 3 种顶层 JSON 形态**：
1. **标准数组（推荐）**：`[ { "op": "..." }, { "op": "..." } ]`
2. **包裹对象**：`{ "ops": [ { "op": "..." } ] }`
3. **单条操作对象**：`{ "op": "..." }`

**执行成功输出（`stdout` JSON）**：

```json
{
  "success": true,
  "applied_count": 2,
  "output_path": "output.xlsx",
  "log": [
    { "index": 0, "op": "set_value", "cell": "D3", "value": "已完成" },
    { "index": 1, "op": "set_style", "cell": "D3", "fill": "绿底", "font": "加粗" }
  ]
}
```

---

## 3. JSON Patch Ops 原子操作详解

所有涉及目标单元格的操作均同时兼容 `"cell"` 与 `"range"` 字段名（二选一即可），支持单格（如 `"F4"`）或有界矩形区间（如 `"B3:C5"`）；不支持无界整列/整行引用（如 `"A:B"`）。每条 op 均可通过可选字段 `"sheet"` 指定目标工作表。

### 3.1 `set_value` — 写入单元格值（可选附带样式）

| 字段 | 类型 | 必填 | 说明 |
| :--- | :--- | :---: | :--- |
| `op` | `"set_value"` | 是 | 操作类型 |
| `cell` / `range` | `string` | 是 | 目标单元格或有界区域（如 `"D3"`、`"B2:B10"`） |
| `value` | `any` | 是 | 要写入的值（字符串、数值、布尔、`null` 或以 `"="` 开头的公式字符串） |
| `sheet` | `string` | 否 | 目标工作表名称 |
| `style` / `fill` / `font` | `object \| string` | 否 | 可选：写入值的同时设置或清除底色/字体（规则同 `set_style`） |

示例：
```json
{
  "op": "set_value",
  "sheet": "推进表",
  "range": "D3",
  "value": "已整改完毕",
  "style": { "fill": "clear" }
}
```

### 3.2 `set_style` — 仅修改或清除单元格样式（保留原值与公式）

| 字段 | 类型 | 必填 | 说明 |
| :--- | :--- | :---: | :--- |
| `op` | `"set_style"` | 是 | 操作类型 |
| `cell` / `range` | `string` | 是 | 目标单元格或有界区域 |
| `sheet` | `string` | 否 | 目标工作表名称 |
| `fill` | `string \| null` | 否 | 底色预设名、`#RRGGBB` / `AARRGGBB`，或 `"clear"` / `"none"` / `null` / `""` 清除底色 |
| `font` | `string \| object \| null` | 否 | 字体预设字符串（支持 `+` / `,` / `/` / 空格组合，如 `"红字+加粗"`）、字体字典，或 `"clear"` / `"none"` 重置字体 |
| `style` | `object \| string` | 否 | 等价样式容器（如 `{"fill": "灰底", "font": "加粗"}` 或简写 `"灰底+加粗"`） |

字体字典（`font` 为 `object` 时）支持字段：
- `bold` (`bool`)、`italic` (`bool`)、`strike` (`bool`)
- `color` (`string | null`)：预设字色名、`#RRGGBB`，或 `"clear"` / `"none"` / `null` 清除字色
- `name` (`string`)：字体名称
- `size` (`number`)：字号大小

示例：
```json
{
  "op": "set_style",
  "range": "B2:E2",
  "fill": "黄荧光",
  "font": { "bold": true, "color": "红字" }
}
```

### 3.3 `batch_update` — 批量同时更新值与样式

支持省略 `"value"`（仅改样式）或省略样式（仅改值），同时支持 `style` 简写字符串（如 `"黄荧光"`、`"绿底+蓝字+加粗"`、`"clear"`）或字典对象。

| 字段 | 类型 | 必填 | 说明 |
| :--- | :--- | :---: | :--- |
| `op` | `"batch_update"` | 是 | 操作类型 |
| `cell` / `range` | `string` | 是 | 目标单元格或有界区域 |
| `value` | `any` | 否 | 若包含 `"value"` 键则写入该值（含 `null` 清空值）；未包含 `"value"` 键则保留原单元格值 |
| `style` / `fill` / `font` | `object \| string` | 否 | 底色与字体设置或清除（支持 `"clear"` / `"none"` / `null`） |
| `sheet` | `string` | 否 | 目标工作表名称 |

示例：
```json
{
  "op": "batch_update",
  "range": "F4:F10",
  "value": "待核查",
  "style": "黄荧光+红字+加粗"
}
```

### 3.4 `append_row` — 在工作表末尾追加整行数据

| 字段 | 类型 | 必填 | 说明 |
| :--- | :--- | :---: | :--- |
| `op` | `"append_row"` | 是 | 操作类型 |
| `values` | `array` | 是 | 按列顺序排列的一维数组（列表） |
| `sheet` | `string` | 否 | 目标工作表名称 |

示例：
```json
{
  "op": "append_row",
  "values": ["东南片区", "15号", 1800, "=C15*0.1"]
}
```

### 3.5 `merge_cells` — 合并单元格区域

| 字段 | 类型 | 必填 | 说明 |
| :--- | :--- | :---: | :--- |
| `op` | `"merge_cells"` | 是 | 操作类型 |
| `range` / `cell` | `string` | 是 | 要合并的有界矩形坐标（如 `"A6:A7"`） |
| `sheet` | `string` | 否 | 目标工作表名称 |

示例：
```json
{
  "op": "merge_cells",
  "range": "A6:A7"
}
```

---

## 4. 内置样式预设颜色映射表

### 4.1 底色预设 (`STYLE_PRESET_FILLS`)

| 预设名称 | ARGB 值 | RGB 十六进制 |
| :--- | :--- | :--- |
| `黄荧光` / `黄底` / `黄色` | `FFFFFF00` | `#FFFF00` |
| `红底` | `FFFFC7CE` | `#FFC7CE` |
| `红色` | `FFFF0000` | `#FF0000` |
| `绿底` | `FFC6EFCE` | `#C6EFCE` |
| `绿色` | `FF00B050` | `#00B050` |
| `蓝底` | `FFBDD7EE` | `#BDD7EE` |
| `蓝色` | `FF4472C4` | `#4472C4` |
| `橙底` | `FFF8CBAD` | `#F8CBAD` |
| `橙色` | `FFED7D31` | `#ED7D31` |
| `灰底` | `FFF2F2F2` | `#F2F2F2` |
| `灰色` | `FFD9D9D9` | `#D9D9D9` |
| `clear` / `none` / `null` / `""` | — | 清除填充（恢复无底色） |

### 4.2 字体预设 (`STYLE_PRESET_FONTS` & 字形标记)

| 预设名称 | ARGB 值 / 行为 | 说明 |
| :--- | :--- | :--- |
| `红字` / `红色` | `FFFF0000` (`#FF0000`) | 红色字体 |
| `绿字` / `绿色` | `FF00B050` (`#00B050`) | 绿色字体 |
| `蓝字` | `FF002060` (`#002060`) | 深蓝字体 |
| `蓝色` | `FF0000FF` (`#0000FF`) | 标准蓝字体 |
| `黄字` / `黄色` | `FFFFC000` (`#FFC000`) | 琥珀黄字体 |
| `黑字` / `黑色` | `FF000000` (`#000000`) | 黑色字体 |
| `白字` / `白色` | `FFFFFFFF` (`#FFFFFF`) | 白色字体 |
| `灰字` | `FF808080` (`#808080`) | 灰色字体 |
| `加粗` | `font.bold = True` | 粗体 |
| `斜体` | `font.italic = True` | 斜体 |
| `删除线` | `font.strike = True` | 删除线 |
| `clear` / `none` | 重置为默认 `Font()` | 清除自定义字体格式 |

---

## 5. Python 函数级调用接口

除 CLI 外，可直接 `import excel_sidecar_patcher` 调用核心函数：

- `extract_sidecar(xlsx_path, sheet_name=None) -> dict[str, Any]`
- `extract_all_sidecars(xlsx_path) -> dict[str, dict[str, Any]]`
- `export_clean_table(xlsx_path, sheet_name=None, format="markdown", fill_merges=True, data_only=True) -> str`
- `apply_patch_ops(xlsx_path, ops, output_path=None, default_sheet=None) -> dict[str, Any]`
- `compress_cells_to_ranges(cells) -> list[str]`
- `load_theme_palette(wb) -> dict[int, str]`

---

## 6. CLI 退出码约定（Exit Codes）

| 退出码 | 触发场景 | 输出流 |
| :---: | :--- | :--- |
| `0` | 命令成功执行完毕 | 结果输出至 `stdout` 或 `--out` 指定文件 |
| `1` | 运行期输入或业务校验错误（文件不存在、工作表不存在、JSON 解析失败、未知 `op`、非法坐标或未知颜色预设） | `Error: <具体原因>` 输出至 `stderr` |
| `2` | CLI 参数语法错误（缺少必填参数、未知子命令或非法 `--format` 枚举，由 `argparse` 抛出） | 用法提示输出至 `stderr` |
