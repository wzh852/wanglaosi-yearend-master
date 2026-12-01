---
name: wanglaosi-yearend-ppt
description: 原生可编辑汇报 PPT 制作子技能（通常由总控主入口 wanglaosi-yearend-master 调度，也可在用户已有 ppt_handoff.md 且明确“只做 PPT”时独立触发）。直出内置三套高审美视觉主题的可编辑 .pptx 与 HTML 演讲者预览，或克隆用户自有 .pptx 模板。
license: AGPL-3.0
---

# 王老思年终述职大师 · 汇报型 PPT 引擎（PPT）

承接 `wanglaosi-yearend-writer` 终审后的 `ppt_handoff.md`，直接生成**在 PowerPoint / WPS 里原生可编辑的 `.pptx` 演示文稿**（无需本机安装 Node.js、Chrome 或 PowerPoint），并可选附带单文件 HTML 演讲者视图（`←/→` 翻页、`ESC` 宫格总览、`P` 键计时备注）。
> **环境与运行器**：macOS / Linux 统一通过 `bash "<SKILL_DIR>/scripts/run_py.sh"` 调用脚本（Windows 使用 `"<SKILL_DIR>\scripts\run_py.cmd"`）；会自动复用本机已有 Python 3.8+，无 Python 时自动离线解压 `offline_runtime/` 零联网运行。

## 四条不可突破的安全底线

1. **上游写作目录与原文件只读不动**：Inspect 上游 Writer 工作区全程零写入、零锁；绝不篡改 `ppt_handoff.md` 与原资料目录。
2. **输出工作区严格隔离**：
   - 沿用同一总工作区需传 `--reuse-writer`；若未传 `--output`，默认在当前 Agent 工作目录下新建 `年度总结工作区`。
   - 所有成稿统一原子发布到 `<工作区>/PPT交付/版本_vN/`，绝不覆盖旧版 PPT。
3. **不丢事实限定词、无数据不乱画图**：不得为了标题简短删掉“预计”“参与试点”“团队完成”等限定词；仅当存在 `>= 2` 组同口径可比数据时使用 `data_chart` 页型，否则用 `project_cards` 或 `comparison_table`。
4. **长标题拆页换版，不缩字强塞**：QA 检查一旦发现文字出框风险或单页过挤，直接拦截并要求拆页，报错不清零不交付。

## 启动前继承与默认值（避免打断一条龙流程）

- **同一任务自动串联**：若刚由 `wanglaosi-yearend-writer` 生成了 `ppt_handoff.md`（或用户直接一口气要求“整理+写稿+做 PPT”），直接传 `--writer-dir "<Writer工作区>" --reuse-writer` 同区发布到 `PPT交付/版本_vN/`，自动继承上游的 `doc_kind`（`final`/`draft`）和风格，不再重复弹窗询问。
- **独立使用或有外部模板时**：先确认 `ppt_handoff.md` 路径与 `.pptx` 模板路径（有模板则 `--template` 只读克隆保留母版与原生图表）；无外部模板时默认自动从三套主力主题中**随机抽取 1 套**——`dashi_research_light`（冷白调研风，`theme07`）、`dashi_atlas_dark`（深色图谱风，`theme06`）、`dashi_cobalt_magazine`（深蓝杂志风，`theme09`）；也支持在 `prepare-workspace` 传 `--theme <主题ID>` 或在 `deck.json` 传具体 `"theme"` 显式点名（含兼容传统 `workplace_clean`、`gov_formal`、`executive_dark`）。

## 执行主线

### 第 1 步：只读锁定上游交接稿并初始化工作区

```bash
bash "<SKILL_DIR>/scripts/run_py.sh" "<SKILL_DIR>/scripts/ppt_guard.py" prepare-workspace --writer-dir "<Writer工作区>" --writer-release "<可选，精确锁定v1/release_id或指定ppt_handoff.md>" --reuse-writer --template "<可选PPT模板.pptx>" --theme "<可选，默认auto从3套主力主题随机选1套>" --output "<可选独立输出目录，若传--reuse-writer可省略>"
```
（若独立使用 `ppt_handoff.md`，改用 `--handoff "<路径>"`；也可先运行 `<SKILL_DIR>/scripts/ppt_guard.py inspect-template --template "<路径>"` 只读读取模板各页槽位与图表结构。）

- 若上游 Writer 交付已被涉密撤销（`UPSTREAM_WRITER_REVOKED`），立即停下并提示用户先回 Writer 出干净新版。
- 传入 `--template` 时，脚本会只读扫描原 `.pptx` 并把槽位结构写入 `.cache/pptx_template_inspect.json`，同时将原模板登记为只读受保护输入，绝不修改或覆盖。
- 获得回执后向用户确认一行路径：**`已确认：上游工作稿与原资料（及模板）只读不动；本次 PPT 将保存在 <actual_output_dir>/PPT交付/`**。

### 第 2 步：读取最新 `handoff_path`，按模式编排生成方案

- **无外部模板（默认模式）**：阅读 [主题色板与受控版式规范](references/themes-and-layouts.md)，编排结构化 `deck.json`（严格执行**12 种通用构图 + 8 条排版铁律**，所有内容块均动态算高并在画布黄金区光学垂直居中）：
  - 第 1 页用 `cover`（居中焦点封面）；长汇报可用 `section_divider` 分段；核心指标用 `overview_kpi`（去框居中 KPI 横条 + 摘要）；工作板块按内容结构搭配 `split_focus`（左锚点居中 + 右条列）、`timeline_steps`（阶段推进流）、`quadrant_grid`（2×2 矩阵）、`ledger_list`（去框极细线横向清单）、`project_cards`（2~3 卡明确 `role_tag`）；有 `>= 2` 组同口径可比数字时用 `data_chart`；精确多列对比用 `comparison_table`（三线表）；不足与计划对比用 `reflection_plan`；核心收口用 `statement`（居中金句页）。
  - **正文零代码噪音**：建议把 `[F-xxx]` 统一填在每页 `citations` 与 `notes` 中；即便正文句尾带有 `[F-xxx]`，渲染引擎也会自动剥离正文中内联标签并上收到页脚 `事实依据`（不丢失任何 `fact_store` 审计溯源）。若上游仅为工作稿（`draft`），PPT 不得标为 `final`。
- **有外部 `.pptx` 模板（模板套用模式）**：读取 `.cache/pptx_template_inspect.json`（含槽位 `align`/`valign` 对齐线索），编排 `template_plan`（`slides`: `[{"source_slide": 1, "edits": {"S01_001": "..."}, "table_updates": [{"table_id": "S05_TBL1", "headers": [...], "rows": [[...]], "cells": [{"row": 1, "col": 2, "text": "..."}]}], "chart_updates": [...], "notes": "...", "citations": ["F-001"]}]`）：
  - 支持从数十页母版中选择/重排/克隆需要页面，自动保留原母版与对齐轴线、深层组合 `p:grpSp`、所选页备注与有效回链，并支持同步刷新原生表格单元格/增删数据行（`table_updates` 按 `table_id`/`table_index` 保留原单元格样式并按新行高重新居中）以及 `c:chart` XML 缓存、公式范围与内嵌 Excel 数据；
  - `fact_store` 模式下每一页含图表、更新表格或量化数字都必须带有效的 `[F-xxx]`（优先写在每页 `citations` 列表或 `notes` 中以保持页面整洁），严禁引用已排除事实或在 `final` 中残留 `【待补`。

### 第 3 步：硬质检、生成原生可编辑 `.pptx` 与 HTML 预览并交付

默认 `deck.json` 模式传入 `{"theme": "auto", "meta": ..., "slides": [...]}`（省略 `"theme"` 或传 `"auto"` 时自动沿用 `prepare-workspace` 抽中的主题；仅当用户明确点名某种风格时才填写具体主题 ID）；模板套用模式传入 `{"meta": {"title": "...", "doc_kind": "final"}, "template_plan": {...}}`：

```bash
bash "<SKILL_DIR>/scripts/run_py.sh" "<SKILL_DIR>/scripts/ppt_guard.py" build-and-deliver --output "<actual_output_dir>" --stdin <<'EOF'
{
  "theme": "auto",
  "meta": {"title": "2026 年度个人工作述职汇报", "doc_kind": "final"},
  "slides": [...]
}
EOF
```

交付本次 `release_dir` 中的文件：`年终述职汇报.pptx`（原生可编辑标题、正文、表格、数据图表与演讲者备注）、`述职演示_演讲者预览.html` 与 `deck.json`（模板模式为 `template_plan.json`）。后续可用 `ppt_guard.py check-status --output "<actual_output_dir>"` 核对上游是否发生涉密撤销（只标台账失效，不删不改已交付 PPT）。
