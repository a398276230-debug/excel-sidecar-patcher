# Excel Sidecar Patcher（大模型 Excel 高效读写与声明式补丁引擎）

专为 AI Coding Agent（Claude Code / Codex / Gemini / Hermes 等）打造的高性能、低 Token、无损 Excel 读写与修改工具库，基于纯 Python + `openpyxl` 构建。

## 核心特性与设计理念

1. **拒绝 Markdown 逆向回写**：
   - Markdown / CSV / TSV 仅用于人类审阅与大模型宏观阅读。
   - 逆向将纯文本表转回 `.xlsx` 会彻底破坏合并单元格、折叠分组、原始排版与单元格计算公式（`=SUM`, `=VLOOKUP` 等）。
2. **样式与折叠状态旁路化（Style & Visibility Sidecar）大幅降维**：
   - 将数据网格与视觉/可见性元数据物理分离：纯数据通过 `clean-table` 导出为干净表格，视觉样式与折叠/隐藏状态通过 2D/1D 区间压缩算法由 `sidecar` 导出为紧凑 JSON 清单，节省 90%+ Token。
   - **零噪声设计**：完全正常的普通工作表不会输出多余的 `visibility` 字段或可见性提示头。
3. **Excel 折叠分组 / 隐藏状态精准识别**：
   - 自动识别工作表级可见性（`visible` / `hidden` / `veryHidden`）、隐藏行与隐藏列区间（如 `["2-5", "9"]`、`["B-E"]`）、行列大纲层级 `outlineLevel`、折叠按钮 `collapsed`、`outlinePr`（`summaryBelow` / `summaryRight`）及 `auto_filter` 自动筛选元数据。
   - 完整解决 `openpyxl` 对 XML `<col min="3" max="5" hidden="1"/>` 仅挂在首列键 `'C'` 下导致后续列 `'D'`/`'E'` 漏检的经典区间列陷阱，同时支持一键过滤所有隐藏项（`--skip-hidden`）或内联坐标标记（`--show-hidden-state`），让 Agent 一眼识别哪些历史/折叠数据无需处理。
4. **Office 主题色（Theme Color）全解析**：
   - 优先解析工作簿自带的 `xl/theme/theme1.xml`（缺失时回退标准 Office 默认主题调色板），并按微软 HLS 亮度公式（`tint > 0 → L = L*(1-tint)+tint`；`tint < 0 → L = L*(1+tint)`）还原真实色彩，准确识别“白色，背景 1，深色 15%”(`#D9D9D9` → `灰底`) 与“黑色，文字 1，淡色 50%”(`#808080` → `灰字`)。
5. **声明式原子打补丁（JSON Patch Ops）**：
   - 借鉴开源社区 [`PSU3D0/agent-spreadsheet`](https://github.com/PSU3D0/agent-spreadsheet) 与 Google Sheets `batchUpdate` 的“先探索、再原子补丁”设计理念。
   - 底层强制以 `data_only=False` 无损写回，保证未改动区域的公式链、隐藏工作表与行列折叠结构毫发无损。

## 安装与环境要求

- Python `>= 3.9`
- `openpyxl >= 3.1.0`

```bash
pip install -e .
# 或直接运行单文件脚本（需已安装 openpyxl）：
python excel_sidecar_patcher.py --help
```

## CLI 命令快速参考

```bash
# 1. 提取单个工作表或全工作簿（--all-sheets）的样式与折叠/隐藏旁路清单
python excel_sidecar_patcher.py sidecar <input.xlsx> [--sheet SHEET | --all-sheets] [--no-visibility] [--out sidecar.json]

# 2. 导出纯净数据表格
# - 默认（auto）：普通表零噪声；存在隐藏/折叠时首行附带 1 行 # [visibility] 摘要
python excel_sidecar_patcher.py clean-table <input.xlsx> [--sheet SHEET] [--format markdown|tsv|csv]

# - 直接过滤隐藏表、隐藏行与隐藏列（只看需要处理的可见有效数据）
python excel_sidecar_patcher.py clean-table <input.xlsx> --skip-hidden

# - 保留全部行列并内联标注 Excel 行列坐标与 [hidden,L1] / [collapsed] 状态
python excel_sidecar_patcher.py clean-table <input.xlsx> --show-hidden-state

# 3. 声明式原子打补丁（支持 patches.json / @patches.json / 内联 JSON）
python excel_sidecar_patcher.py patch <input.xlsx> --ops <patches.json> [--out <output.xlsx>] [--sheet SHEET]
```

## 折叠与隐藏读取输出示例

### 1. `sidecar` 压缩输出（仅在存在非默认可见性/分组状态时出现 `"visibility"`）

```json
{
  "sheet": "推进表",
  "dimensions": "A1:D10",
  "merges": ["A2:A3"],
  "fills": { "黄荧光": ["D3"] },
  "fonts": { "加粗": ["A1:D1"] },
  "visibility": {
    "hidden_rows": ["2"],
    "hidden_cols": ["C"],
    "row_outline_levels": { "1": ["2"] },
    "collapsed_rows": ["4"],
    "outlinePr": { "summaryBelow": true, "summaryRight": true }
  }
}
```

### 2. `clean-table` 默认 / 过滤 / 标记三种典型输出

- **默认（`--visibility-mode auto`）**：
  ```markdown
  # [visibility] range=A1:D4 | hidden_rows=2 | hidden_cols=C | row_outline=L1:2 | collapsed_rows=4
  | 片区 | 子项 | 内部底稿 | 金额 |
  | --- | --- | --- | --- |
  | 华东区 | 历史旧项 | 废弃 | 10 |
  | 华东区 | 当前有效项 | 内部注记 | 90 |
  | 小计 |  |  | =SUM(D2:D3) |
  ```
- **过滤隐藏（`--skip-hidden`）**（先做合并单元格前向填充再剔除隐藏行列，第 3 行不会丢失合并值 `华东区`）：
  ```markdown
  | 片区 | 子项 | 金额 |
  | --- | --- | --- |
  | 华东区 | 当前有效项 | 90 |
  | 小计 |  | =SUM(D2:D3) |
  ```
- **保留并标记（`--show-hidden-state`）**：
  ```markdown
  # [visibility] range=A1:D4 | hidden_rows=2 | hidden_cols=C | row_outline=L1:2 | collapsed_rows=4
  | _row | A | B | C [hidden] | D |
  | --- | --- | --- | --- | --- |
  | R1 | 片区 | 子项 | 内部底稿 | 金额 |
  | R2 [hidden,L1] | 华东区 | 历史旧项 | 废弃 | 10 |
  | R3 | 华东区 | 当前有效项 | 内部注记 | 90 |
  | R4 [collapsed] | 小计 |  |  | =SUM(D2:D3) |
  ```

## 标准 JSON Patch Ops 速览

完整字段说明、预设色值表、Python API、`auto_filter` 边界说明与退出码规范请参阅 **[`docs/PATCH_OPS_SPEC.md`](./docs/PATCH_OPS_SPEC.md)**。

```json
[
  {
    "op": "set_value",
    "sheet": "推进表",
    "range": "D3",
    "value": "已整改完毕",
    "style": { "fill": "clear" }
  },
  {
    "op": "set_style",
    "sheet": "推进表",
    "range": "D2",
    "fill": "黄荧光",
    "font": "红字+加粗"
  },
  {
    "op": "batch_update",
    "sheet": "推进表",
    "range": "F4:F10",
    "value": "待核查",
    "style": { "fill": "黄荧光", "font": "加粗" }
  },
  {
    "op": "append_row",
    "sheet": "推进表",
    "values": ["东南片区", "15号", 1800, "新申报待核验"]
  },
  {
    "op": "merge_cells",
    "sheet": "推进表",
    "range": "A6:A7"
  }
]
```

## 文档说明（重要区分）

请参阅 [`docs/README.md`](./docs/README.md)：
- **[`docs/PATCH_OPS_SPEC.md`](./docs/PATCH_OPS_SPEC.md)**：**本项目 `excel_sidecar_patcher.py` 的真实权威规范**。
- `docs/CLI_BATCH_WRITE_SKILL.md`、`docs/EXPLORE_SKILL.md`、`docs/SAFE_EDITING_SKILL.md`：引自 / 参考开源项目 **[`PSU3D0/agent-spreadsheet`](https://github.com/PSU3D0/agent-spreadsheet)** 的设计参考资料（其中 `asp` CLI 命令并非本脚本接口，请勿混淆）。

## 测试

```bash
python -m unittest discover -s tests -v
# 或使用 pytest：
python -m pytest -v
```

## License

[MIT](./LICENSE) © `a398276230-debug`
