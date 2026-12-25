# Excel Sidecar Patcher（大模型 Excel 高效读写与声明式补丁引擎）

专为 AI Coding Agent（Claude Code / Codex / Gemini / Hermes 等）打造的高性能、低 Token、无损 Excel 读写与修改工具库，基于纯 Python + `openpyxl` 构建。

## 核心痛点与设计理念

1. **拒绝 Markdown 逆向回写**：
   - Markdown / CSV / TSV 仅用于人类审阅与大模型宏观阅读。
   - 逆向将纯文本表转回 `.xlsx` 会彻底破坏合并单元格、原始排版与单元格计算公式（`=SUM`, `=VLOOKUP` 等）。
2. **样式旁路化（Style Sidecar）大幅降维**：
   - 若将单元格背景色、字体颜色硬编码在每个格子里，Token 会暴增 5~10 倍且干扰模型语义理解。
   - 本工具将数据网格与视觉样式物理分离：纯数据通过 `clean-table` 导出为干净表格，视觉样式通过 2D 连续矩形贪心压缩算法由 `sidecar` 导出为紧凑 JSON 清单，节省 90%+ Token。
3. **Office 主题色（Theme Color）全解析**：
   - Excel 预设主题色在底层存储为 `theme` 索引（0~11）+ `tint` 亮度偏移，`rgb` 为空，朴素 RGB 读取器会漏掉整表主题灰底纹。
   - 本工具优先解析工作簿自带的 `xl/theme/theme1.xml`（缺失时回退标准 Office 默认主题调色板），并按微软 HLS 亮度公式（`tint > 0 → L = L*(1-tint)+tint`；`tint < 0 → L = L*(1+tint)`）还原真实色彩，准确识别“白色，背景 1，深色 15%”(`#D9D9D9` → `灰底`) 与“黑色，文字 1，淡色 50%”(`#808080` → `灰字`)。
4. **声明式原子打补丁（JSON Patch Ops）**：
   - 借鉴开源社区 [`PSU3D0/agent-spreadsheet`](https://github.com/PSU3D0/agent-spreadsheet) 与 Google Sheets `batchUpdate` 的“先探索、再原子补丁”设计理念。
   - 模型无需手写易出错的临时脚本，仅需输出结构化 JSON 补丁，底层强制以 `data_only=False` 无损写回，保证未改动区域的公式链毫发无损。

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
# 1. 提取样式旁路清单（自动压缩连续区域为 B3:C5、D4:D20）
python excel_sidecar_patcher.py sidecar <input.xlsx> [--sheet SHEET] [--out sidecar.json]

# 2. 导出纯净数据表格（默认开启合并单元格前向填充，防行属误判）
python excel_sidecar_patcher.py clean-table <input.xlsx> [--sheet SHEET] [--format markdown|tsv|csv] [--no-fill-merges] [--out table.md]

# 3. 声明式原子打补丁（原地修改或输出到新文件，支持 patches.json / @patches.json / 内联 JSON）
python excel_sidecar_patcher.py patch <input.xlsx> --ops <patches.json> [--out <output.xlsx>] [--sheet SHEET]
```

## 标准 JSON Patch Ops 速览

完整字段说明、预设色值表、Python API 与退出码规范请参阅 **[`docs/PATCH_OPS_SPEC.md`](./docs/PATCH_OPS_SPEC.md)**。

补丁支持 JSON 数组 `[{"op": ...}]`、包裹对象 `{"ops": [...]}` 或单条操作对象：

### 1. `set_value`：修改单元格内容（可选附带样式）
```json
{
  "op": "set_value",
  "sheet": "推进表",
  "range": "D3",
  "value": "已整改完毕",
  "style": { "fill": "clear" }
}
```

### 2. `set_style`：仅修改或清除单元格样式（保留原有数值/公式）
```json
{
  "op": "set_style",
  "sheet": "推进表",
  "range": "D2",
  "fill": "黄荧光",
  "font": "红字+加粗"
}
```

### 3. `batch_update`：批量同时修改值与样式
```json
{
  "op": "batch_update",
  "sheet": "推进表",
  "range": "F4:F10",
  "value": "待核查",
  "style": { "fill": "黄荧光", "font": "加粗" }
}
```

### 4. `append_row`：在工作表末尾追加整行数据
```json
{
  "op": "append_row",
  "sheet": "推进表",
  "values": ["东南片区", "15号", 1800, "新申报待核验"]
}
```

### 5. `merge_cells`：合并单元格
```json
{
  "op": "merge_cells",
  "sheet": "推进表",
  "range": "A6:A7"
}
```

## AI Agent 协同三步工作流

1. **读取**：执行 `clean-table` 与 `sidecar`，将纯净文本表格与压缩样式旁路清单一并提供给大模型。
2. **决策**：大模型对照数据与旁路清单，生成最小修改范围的声明式 `patches.json`。
3. **回填与校验**：执行 `python excel_sidecar_patcher.py patch source.xlsx --ops patches.json --out out.xlsx`，再回读目标坐标确认修改生效且公式完好。

## 文档说明（重要区分）

请参阅 [`docs/README.md`](./docs/README.md)：
- **[`docs/PATCH_OPS_SPEC.md`](./docs/PATCH_OPS_SPEC.md)**：**本项目 `excel_sidecar_patcher.py` 的真实权威规范**。
- `docs/CLI_BATCH_WRITE_SKILL.md`、`docs/EXPLORE_SKILL.md`、`docs/SAFE_EDITING_SKILL.md`：引自 / 参考开源项目 **[`PSU3D0/agent-spreadsheet`](https://github.com/PSU3D0/agent-spreadsheet)** 的设计参考资料（其中 `asp` CLI 命令并非本脚本接口，请勿混淆）。

## 关键避坑与安全铁律

1. **严禁 `data_only=True` 存盘**：`openpyxl.load_workbook(..., data_only=True)` 保存时会把公式永久覆盖为静态值。本工具在 `patch` 模式下强制使用 `data_only=False`。
2. **样式别名与清除机制**：清除底色可传入 `"fill": "clear"`、`"fill": "none"` 或 `"fill": null`；预设样式覆盖常见报表色彩（黄荧光 `#FFFF00`、红底 `#FFC7CE`、绿底 `#C6EFCE`、灰底 `#F2F2F2`、红字 `#FF0000`、灰字 `#808080` 等）。
3. **坐标字段兼容**：全面兼容 `range` 与 `cell` 字段别名，支持单格（`"D3"`）与有界矩形区域（`"B2:E10"`）。

## 测试

```bash
python -m unittest discover -s tests -v
# 或使用 pytest：
python -m pytest -v
```

## License

[MIT](./LICENSE) © `a398276230-debug`
