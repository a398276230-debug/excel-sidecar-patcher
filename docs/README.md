# 文档导航与规范说明 (`docs/`)

本目录包含 **本项目的真实权威规范** 以及开发设计阶段参考的 **外部开源项目设计资料**。请在使用或集成 Skill 时严格区分二者，避免将外部 `asp` CLI 命令误当作 `excel_sidecar_patcher.py` 的接口。

## 1. 本项目真实规范（权威执行契约）

| 文档 | 状态 | 说明 |
| :--- | :--- | :--- |
| [`PATCH_OPS_SPEC.md`](./PATCH_OPS_SPEC.md) | **本项目真实规范** | `excel_sidecar_patcher.py` 的完整 CLI 子命令（`sidecar` / `clean-table` / `patch`）、参数、JSON Patch Ops 协议、样式别名表、Python API 与退出码规范。集成 AI Skill（如 `references/patch_ops_spec.md`）时**必须使用此文件**。 |

## 2. 外部设计参考资料（非本脚本 CLI 规范）

以下 3 份文档引自 / 参考开源项目 **[`PSU3D0/agent-spreadsheet`](https://github.com/PSU3D0/agent-spreadsheet)**，仅作为「探索优先、无损原子补丁、先读后改」工作流的设计理念参考。其中出现的 `asp ...` 命令、`--session`、`transform.write_matrix` 等属于 `agent-spreadsheet` 的 CLI 协议，**并非 `excel_sidecar_patcher.py` 支持的命令**：

| 文档 | 来源 | 用途定位 |
| :--- | :--- | :--- |
| [`CLI_BATCH_WRITE_SKILL.md`](./CLI_BATCH_WRITE_SKILL.md) | 参考 `PSU3D0/agent-spreadsheet` | 外部参考：`asp` 无状态批量写入工作流设计参考（**非本脚本命令规范**） |
| [`EXPLORE_SKILL.md`](./EXPLORE_SKILL.md) | 参考 `PSU3D0/agent-spreadsheet` | 外部参考：电子表格结构探索与布局映射理念参考（**非本脚本命令规范**） |
| [`SAFE_EDITING_SKILL.md`](./SAFE_EDITING_SKILL.md) | 参考 `PSU3D0/agent-spreadsheet` | 外部参考：安全编辑检查清单与会话式校验设计参考（**非本脚本命令规范**） |
