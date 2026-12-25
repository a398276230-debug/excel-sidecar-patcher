# `excel_sidecar_patcher.py` 权威规范（CLI & JSON Patch Ops Spec）

> **注意**：本文档是 `excel_sidecar_patcher.py` 的唯一真实接口规范，逐项对齐源码实现。同目录下的 `CLI_BATCH_WRITE_SKILL.md`、`EXPLORE_SKILL.md`、`SAFE_EDITING_SKILL.md` 仅为 `PSU3D0/agent-spreadsheet`（`asp` CLI）的设计参考资料，不适用于本脚本。

---

## 1. 运行依赖与设计边界

- **运行环境**：Python `>= 3.9`，仅依赖 `openpyxl >= 3.1.0`（纯 Python，无二进制外部依赖）。
- **无损公式与折叠状态铁律**：`sidecar` 与 `patch` 固定以 `openpyxl.load_workbook(..., data_only=False)` 加载工作簿，确保未触碰的公式（如 `=SUM(B2:B10)`）、合并单元格、工作表隐藏状态（`hidden` / `veryHidden`）以及行列分组折叠属性在回写后完整保留。
- **数据读取回退**：`clean-table` 默认以 `data_only=True` 读取缓存计算值；若某公式单元格尚未在 Excel 中生成缓存值（读出为 `None`），会自动回退读取 `data_only=False` 中的原始公式文本（如 `=SUM(...)`），避免空白丢失。

---

## 2. CLI 子命令与参数规范

入口命令：

```bash
python excel_sidecar_patcher.py <subcommand> [options]
# 或通过 pip / uv 安装后：
excel-sidecar-patcher <subcommand> [options]
```

### 2.1 `sidecar` — 提取压缩样式、结构与折叠/隐藏旁路 JSON

将工作表的有效维度、合并区域、单元格底色、字体特征，以及**非默认的折叠/隐藏/筛选状态**提取并压缩为紧凑 JSON。

```bash
python excel_sidecar_patcher.py sidecar <xlsx> [--sheet SHEET | --all-sheets] [--no-visibility] [--out OUT_JSON]
```

| 参数 | 必填 | 默认值 | 说明 |
| :--- | :---: | :--- | :--- |
| `xlsx` | 是 | — | 输入 `.xlsx` 文件路径 |
| `--sheet` | 否 | 当前活动工作表 | 指定单个工作表名称（与 `--all-sheets` 互斥） |
| `--all-sheets` | 否 | `False` | 一次性提取工作簿内**全部**工作表（含 `hidden` / `veryHidden` 表），返回 `{sheet_name: sidecar_dict}` |
| `--no-visibility` | 否 | `False` | 关闭折叠/隐藏/筛选元数据检测，仅输出样式与合并单元格 |
| `--out` | 否 | 标准输出 (`stdout`) | 将 JSON 结果写入指定文件（自动创建父目录，UTF-8 编码） |

**零噪声原则**：
当工作表完全正常（`sheet_state == "visible"`，无隐藏行/列、无分组 `outlineLevel`、无 `collapsed` 标记、默认 `outlinePr`、无 `auto_filter`）时，输出 JSON **完全省略 `"visibility"` 键**，不产生任何多余 Token：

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

**存在折叠 / 隐藏 / 筛选状态时的 `"visibility"` 结构**（仅包含实际存在的非默认子键）：

```json
{
  "sheet": "Budget",
  "dimensions": "A1:F10",
  "merges": [],
  "fills": {},
  "fonts": {},
  "visibility": {
    "sheet_state": "hidden",
    "hidden_rows": ["2-5", "9"],
    "hidden_cols": ["B-E", "H-XFD"],
    "row_outline_levels": {
      "1": ["2", "4"],
      "2": ["3"]
    },
    "col_outline_levels": {
      "1": ["C-E"]
    },
    "collapsed_rows": ["1"],
    "collapsed_cols": ["B"],
    "outlinePr": {
      "summaryBelow": false,
      "summaryRight": false
    },
    "auto_filter": {
      "ref": "B1:F10",
      "filtered_cols": ["B", "C"]
    }
  }
}
```

**折叠/隐藏字段说明与 `openpyxl` 边界**：
- `sheet_state`：工作表可见性，仅在非 `"visible"` 时输出（`"hidden"` 或 `"veryHidden"`）。
- `hidden_rows` / `hidden_cols`：1D 连续区间压缩后的隐藏行（如 `["2-5", "9"]`）与隐藏列（如 `["C-E"]`）。
- **`ColumnDimension.min..max` 区间展开保障**：Excel 在 XML 中常将连续多列合并为单条 `<col min="3" max="5" hidden="1" outlineLevel="1"/>`，`openpyxl` 加载后 `ws.column_dimensions` 字典中仅有 `'C'` 键而无 `'D'`、`'E'` 键（对隐藏到表尾的 `H:XFD` 则是 `min=8, max=16384`）。本脚本通过离散区间断点压缩算法精确还原 `min..max` 全覆盖区间，既不漏掉 `'D'`/`'E'`，也不会因展开 `16384` 列产生性能损耗。
- `row_outline_levels` / `col_outline_levels`：按分组层级（`"1"` ~ `"7"`）聚合的行列区间。
- `collapsed_rows` / `collapsed_cols`：带 `collapsed=True` 折叠状态标记的汇总行/列或分组区间。
- `outlinePr`：仅当存在分组/折叠活动，或 `sheet_properties.outlinePr` 偏离 Excel 默认值（`summaryBelow=True, summaryRight=True`）时输出，指明汇总行/列位于明细下方/右侧还是上方/左侧。
- `auto_filter`：读取 `ws.auto_filter.ref` 及定义了过滤条件的列（自动将相对 `ref` 起始列的 0 基 `colId` 换算为真实 Excel 列字母）。
  - *`openpyxl` 真实能力边界说明*：当工作簿由 Excel 保存筛选状态时，被筛选隐藏的行已在底层写入 `<row hidden="1">`，会同时体现在 `hidden_rows` 中；若工作簿仅由外部代码写入 `auto_filter` 条件而未经 Excel 计算保存行级 `hidden="1"`，`openpyxl` 本身不内置筛选公式求值引擎，仅输出 `auto_filter` 范围与筛选列元数据。

**颜色与字体识别规则**：
- **Office 主题色（DrawingML `theme1.xml`）还原**：优先解析工作簿内嵌 `xl/theme/theme1.xml`（缺失时回退标准 Office 默认 0~11 号主题调色板），并按微软 HLS `tint` 算法还原真实 RGB 后再归类；主题灰底（`#D9D9D9` 等）和主题灰字（`#808080` 等）准确归类为 `灰底` / `灰字`。
- **未着色 `solid` 过滤**：`openpyxl` 默认空 `Color(rgb="00000000")`（Alpha `00`）不会误判为黑色底纹；显式黑底 `FF000000` 输出为 `#000000`。
- **底色语义标签**：`黄荧光`、`绿底`、`红底`、`蓝底`、`橙底`、`灰底`；其余非白实心填充输出为 `#RRGGBB`。
- **字体语义标签**：`加粗`、`斜体`、`删除线`、`红字`、`绿字`、`蓝字`、`黄字`、`灰字`；其余非黑自定义字色输出为 `#RRGGBB字`。

---

### 2.2 `clean-table` — 导出纯净无样式文本表格（支持折叠/隐藏感知与过滤）

```bash
python excel_sidecar_patcher.py clean-table <xlsx> \
  [--sheet SHEET] \
  [--format {markdown,tsv,csv}] \
  [--no-fill-merges] \
  [--visibility-mode {auto,skip,mark,raw} | --skip-hidden | --show-hidden-state | --include-hidden] \
  [--out OUT_FILE]
```

| 参数 | 必填 | 默认值 | 说明 |
| :--- | :---: | :--- | :--- |
| `xlsx` | 是 | — | 输入 `.xlsx` 文件路径 |
| `--sheet` | 否 | 当前活动工作表 | 指定工作表名称 |
| `--format` | 否 | `markdown` | 输出格式：`markdown`、`tsv` 或 `csv` |
| `--no-fill-merges` | 否 | `False`（默认开启前向填充） | 关闭合并单元格值前向填充，仅保留左上角锚点单元格值 |
| `--visibility-mode` | 否 | `auto` | 折叠/隐藏处理模式：`auto`、`skip`、`mark`、`raw`（详见下表） |
| `--skip-hidden` | 否 | `False` | `--visibility-mode skip` 的快捷别名：直接过滤隐藏表、隐藏行与隐藏列 |
| `--show-hidden-state` | 否 | `False` | `--visibility-mode mark` 的快捷别名：保留全部行列并内联标注行列坐标与隐藏/折叠标签 |
| `--include-hidden` | 否 | `False` | `--visibility-mode raw` 的快捷别名：保留全部行列且不输出 `# [visibility]` 摘要头 |
| `--out` | 否 | 标准输出 (`stdout`) | 输出文件路径（自动创建父目录，UTF-8 编码） |

**4 种可见性模式行为对比**：

| 模式 | 快捷参数 | 普通表（无隐藏/折叠）表现 | 含隐藏/折叠/筛选表表现 |
| :--- | :--- | :--- | :--- |
| `auto`（**默认**） | *(无需传参)* | **零噪声**：纯表格原样输出，无任何附加行 | 首行输出 1 行紧凑摘要 `# [visibility] range=... \| hidden_rows=... \| hidden_cols=...`，下方保留完整表格 |
| `skip`（过滤隐藏） | `--skip-hidden` | 纯表格原样输出 | 若整个工作表为 `hidden` / `veryHidden` 则返回空串 `""`；否则剔除所有隐藏行与隐藏列（**先执行合并单元格前向填充再过滤**，确保合并区首行被隐藏时其余可见行不丢值） |
| `mark`（保留并标记） | `--show-hidden-state` | 增加列字母表头与 `_row` 行号列（`R1`, `R2`...） | 首行输出 `# [visibility] ...` 摘要，并在列头（如 `C [hidden,L1]`）与行号列（如 `R2 [hidden,L1]`、`R4 [collapsed]`）内联标注精确坐标和折叠/隐藏状态 |
| `raw`（纯原始） | `--include-hidden` | 纯表格原样输出 | 纯表格原样输出全部单元格，不附加 `# [visibility]` 摘要，也不做过滤 |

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

### 3.2 `set_style` — 仅修改或清除单元格样式（保留原值与公式）

| 字段 | 类型 | 必填 | 说明 |
| :--- | :--- | :---: | :--- |
| `op` | `"set_style"` | 是 | 操作类型 |
| `cell` / `range` | `string` | 是 | 目标单元格或有界区域 |
| `sheet` | `string` | 否 | 目标工作表名称 |
| `fill` | `string \| null` | 否 | 底色预设名、`#RRGGBB` / `AARRGGBB`，或 `"clear"` / `"none"` / `null` / `""` 清除底色 |
| `font` | `string \| object \| null` | 否 | 字体预设字符串（支持 `+` / `,` / `/` / 空格组合，如 `"红字+加粗"`）、字体字典，或 `"clear"` / `"none"` 重置字体 |
| `style` | `object \| string` | 否 | 等价样式容器（如 `{"fill": "灰底", "font": "加粗"}` 或简写 `"灰底+加粗"`） |

字体字典（`font` 为 `object` 时）支持字段：`bold` (`bool`)、`italic` (`bool`)、`strike` (`bool`)、`color` (`string | null`)、`name` (`string`)、`size` (`number`)。

### 3.3 `batch_update` — 批量同时更新值与样式

| 字段 | 类型 | 必填 | 说明 |
| :--- | :--- | :---: | :--- |
| `op` | `"batch_update"` | 是 | 操作类型 |
| `cell` / `range` | `string` | 是 | 目标单元格或有界区域 |
| `value` | `any` | 否 | 若包含 `"value"` 键则写入该值（含 `null` 清空值）；未包含 `"value"` 键则保留原单元格值 |
| `style` / `fill` / `font` | `object \| string` | 否 | 底色与字体设置或清除（支持 `"clear"` / `"none"` / `null` 及组合简写 `"黄荧光+红字+加粗"`） |
| `sheet` | `string` | 否 | 目标工作表名称 |

### 3.4 `append_row` — 在工作表末尾追加整行数据

| 字段 | 类型 | 必填 | 说明 |
| :--- | :--- | :---: | :--- |
| `op` | `"append_row"` | 是 | 操作类型 |
| `values` | `array` | 是 | 按列顺序排列的一维数组（列表） |
| `sheet` | `string` | 否 | 目标工作表名称 |

### 3.5 `merge_cells` — 合并单元格区域

| 字段 | 类型 | 必填 | 说明 |
| :--- | :--- | :---: | :--- |
| `op` | `"merge_cells"` | 是 | 操作类型 |
| `range` / `cell` | `string` | 是 | 要合并的有界矩形坐标（如 `"A6:A7"`） |
| `sheet` | `string` | 否 | 目标工作表名称 |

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

- `extract_sidecar(xlsx_path, sheet_name=None, include_visibility=True) -> dict[str, Any]`
- `extract_all_sidecars(xlsx_path, include_visibility=True) -> dict[str, dict[str, Any]]`
- `export_clean_table(xlsx_path, sheet_name=None, format="markdown", fill_merges=True, data_only=True, visibility_mode="auto", skip_hidden=False) -> str`
- `clean_table(...)`：`export_clean_table` 的同义函数别名
- `apply_patch_ops(xlsx_path, ops, output_path=None, default_sheet=None) -> dict[str, Any]`
- `compress_cells_to_ranges(cells) -> list[str]`
- `compress_row_indices(rows) -> list[str]`
- `compress_col_indices(cols) -> list[str]`
- `load_theme_palette(wb) -> dict[int, str]`

---

## 6. CLI 退出码约定（Exit Codes）

| 退出码 | 触发场景 | 输出流 |
| :---: | :--- | :--- |
| `0` | 命令成功执行完毕 | 结果输出至 `stdout` 或 `--out` 指定文件 |
| `1` | 运行期输入或业务校验错误（文件不存在、工作表不存在、JSON 解析失败、未知 `op`、互斥可见性参数冲突、非法坐标或未知颜色预设） | `Error: <具体原因>` 输出至 `stderr` |
| `2` | CLI 参数语法错误（缺少必填参数、未知子命令或非法枚举值，由 `argparse` 抛出） | 用法提示输出至 `stderr` |
