# 汇报型 PPT 通用构图体系、排版铁律与受控主题

本规范提炼自专业汇报型 PPT Skill 的跨风格底层骨架（与具体配色主题解耦，无论无模板直出还是模板套用均通用）：

## 一、八条通用排版铁律（Theme-Agnostic Layout Engineering）

1. **画布黄金区 + 动态算高垂直居中（消灭底部大段留白）**：16:9 画布切分为“页眉 + 中部黄金区 + 页脚”。引擎先根据实际行数估算区块真实紧凑高度，再将其放在黄金区光学中心（略高于几何中心约 4%），绝不硬拉满框制造空壳。
2. **明确居中 vs 左对齐边界**：封面、章节幕封（`section_divider`）、金句收口（`statement`）、KPI 核心数字、流程节点序号与单行标签居中；多行正文/要点统一左对齐并共用同一垂直网格基线。
3. **容器紧缩 + 内文字垂直居中**：横条、表格、数据区先紧缩到内容真实高度，再对单/短块内部文字启用垂直居中（长多行段落保持顶对齐）。
4. **三级字号阶梯 + 自动短语加粗**：核心数字/主标题 ≫ 页结论标题（23–25.5pt）≫ 块标题（14.5–17.5pt）≫ 正文（12–14pt）≫ 页脚溯源（9.5pt）；自动加粗 `引导短语：正文` 的前缀。
5. **去框化与克制留白**：KPI 横条与纵向清单（`ledger_list`）去掉重外框和灰阴影，改用 1px 极细分割线与局部着重条，保持页面 30%–45% 呼吸感。
6. **主画面零 `[F-xxx]` 代码噪音**：正文可见文字中不直接堆砌 `[F-001][F-003]`（`ppt_builder.py` 会自动剥离正文中内联 `[F-xxx]` 并上收到页面底部 `事实依据：...` 小字与演讲者备注 `notes`），既保视觉干净，又 100% 满足 `fact_store` 事实红线校验。
7. **跨页构图节奏**：相邻两页换用不同构图骨架；每 2–3 页用 `section_divider`、`statement`、`overview_kpi`、`split_focus` 或 `timeline_steps` 切换视线节奏。
8. **模板套用结构自适配**：识别外接 `.pptx` 模板时自动采集槽位 `align`/`valign` 对齐线索；原生表格 `table_updates` 调整行数后同步回算整表高度并居中对齐原槽位。

---

## 二、三套主力内置视觉模板（无模板时随机三选一，改编自 `chuspeeism/dashi-ppt-skill`）及经典配色

> 以下前三套主力视觉主题引用并适配自开源项目 **Dashi PPT Skill（大师的 AI 小灶）**（`https://github.com/chuspeeism/dashi-ppt-skill`，AGPL-3.0）。无外部 `.pptx` 模板且用户未点名风格时，引擎会在 `prepare-workspace` 自动从以下 3 套主力主题中**等概率随机抽取 1 套**；若用户指定具体风格，可直接显式传入对应主题 ID：

| 主题 ID | 适用场景 | 视觉特征（源自 Dashi 对应主题） | 配色基调 |
| --- | --- | --- | --- |
| `dashi_research_light`（主力随机池） | 通用职场述职 / 产品与科研调研汇报 | 源自 `theme07` 冷白调研风：炭黑精装封面 + 米白纸感正文 + 右上淡绿洗条 + 底部彩色微条码 | 暖米纸 `#FAFAF6` / 炭黑主色 `#0E110B` / 草绿 `#4E8A12` + 荧光绿 `#86D62B` |
| `dashi_atlas_dark` | 高管述职 / 高密度指标与工程图谱 | 源自 `theme06` 深色图谱风：纯黑细线建筑框 + 方括号序号索引 + 霓虹酸绿高亮 + 深色暗金卡片 | 墨黑 `#0C0C0C` / 象牙白 `#F6F6F3` / 酸绿 `#C8F135` + 电蓝 `#3CA0FF` |
| `dashi_cobalt_magazine` | 个人年度复盘 / 品牌与视频演示出片 | 源自 `theme09` 深蓝杂志风：深海钴蓝底色 + 杂志刊号前缀 + 右上角圆角玻璃方标 + 薄荷亮线 | 深钴蓝 `#050B22` / 纯白 `#FFFFFF` / 亮薄荷 `#46E3C6` + 电光蓝 `#4A86FF` |
| `workplace_clean`（经典兼容） | 传统蓝白网格商务汇报 | 居中深蓝封面 + 纯净冷灰留白网格 | 浅灰底 `#F8FAFC` / 深海军蓝 `#1B365D` / 亮蓝 `#2563EB` |
| `gov_formal`（经典兼容） | 机关 / 事业单位 / 国企规范述职 | 暖米底 + 绛红主色 + 琥珀金点缀 | 暖米底 `#FAF8F5` / 绛红 `#8B1E24` / 深蓝 `#1E3A5F` |
| `executive_dark`（经典兼容） | 传统深墨蓝大屏演讲 | 深墨底 + 天青高亮对比 | 深墨底 `#0B1220` / 天青 `#38BDF8` / 翠绿 `#34D399` |

---

## 三、十二种通用受控构图（12 Composition Archetypes）

> **版式换气纪律**：正文页尽量避免连续 `≥ 2` 页都用 `project_cards`；4 条并列业务线用 `quadrant_grid`；单主线锚点 + 支撑项用 `split_focus`；版本演进用 `timeline_steps`；多维横条清单用 `ledger_list`；长汇报分段插 `section_divider`，结论收口用 `statement`。

| 版式 ID (`layout`) | 构图类别 | 适用场景与核心字段 |
| --- | --- | --- |
| `cover` | 居中焦点封面 | `title`（≤ 28 字）、`subtitle`、`kicker`；水平+光学垂直双居中，无冗杂页码 |
| `section_divider` | 居中章节幕封 | `section_num`（如 `"01"`）、`title`、`kicker`、`subtitle`（可选 `variant: "light"`） |
| `statement` | 居中金句/核心结论 | `quote` 或 `title`、`highlight_stat`（可选）、`subtitle`、`kicker`（可选 `variant: "dark"`），留白 ≥ 45% |
| `overview_kpi` | 去框居中指标 + 摘要 | `kpis`（1~4 项，无外框细线分隔，居中对齐）+ `bullets`（≤ 3 条紧缩居中）+ 可选 `takeaway` |
| `split_focus` | 左锚点右条列 (38:62) | `left_panel: {badge?, stat?, headline, summary}`（左块内文本垂直居中）+ `items`（2~4 条） |
| `quadrant_grid` | 2×2 矩阵网格 | `quadrants`（2~4 个 `{tag?, metric?, heading, points[] | detail}`，整组垂直居中） |
| `timeline_steps` | 横向里程碑时间轴 | `steps`（2~4 个 `{phase, status?, heading, points[] | detail}`，整组节点+卡片垂直居中） |
| `ledger_list` | 去框极细线横向账单 | `items`（2~5 条 `{label | title, metric?, detail}`），仅保留横分隔线、左右双栏居中 |
| `project_cards` | 三栏/双栏紧凑并列 | `cards`（2~3 个 `{heading, role_tag, points[]}`，按实际内容紧缩高并垂直居中）或 `bullets` |
| `data_chart` | 左图表右解读 (62:38) | `chart: {title, unit, categories[], values[], series_name}`（`>= 2` 组数字）+ `bullets` + 可选 `highlight_stat` |
| `comparison_table` | 极简三线表 | `table: {headers[], rows[][]}`（无竖线，按包裹行高紧缩后垂直居中；≤ 6 列 × ≤ 7 行） |
| `reflection_plan` | 双栏强对比 + 桥梁箭头 | `left_block: {heading, items[]}` + `right_block: {heading, items[]}` + `takeaway`（紧缩高后垂直居中） |
