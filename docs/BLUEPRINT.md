# 《王老思年终述职大师》（`wanglaosi-yearend-master`）最终设计蓝图

> **版本**：v1.0（已通过两轮架构审核并定稿）  
> **归档日期**：2026-11-27  
> **定位**：面向中文职场人、管理者与机关/国企人员的开源通用 Agent Skill 套件，遵循 [Agent Skills 规范](https://agentskills.io/specification)，兼容 Claude Code、Codex、Cursor、Antigravity 等工具。

---

## 一、背景与要解决的核心痛点

职场人一年下来往往攒了几十到上百份杂乱文件（周报、月报、项目方案、汇报 PPT、Excel 数据表、PDF、Markdown/TXT、压缩包、零散截图或扫描件），年底写总结/述职时普遍面临 5 个真实难题：

1. **文件系统时间不可靠**：几个月后改一个错别字、跨设备拷贝或网盘同步，都会把 `mtime` / `ctime` 刷成最新时间，直接按文件时间排时间线必然错乱。
2. **文件混杂与同源重复**：目录里同时混着外部参考资料、他人汇报、空白模板、草稿 v1/v2/终版、完全重复文件。
3. **团队成绩与个人贡献混为一谈**：部门总结、项目周报里的“团队完成了 X”“预计节约 Y”一旦与个人职责直接拼接，极易产出“我主导完成了 X、实际节约 Y”的失实述职稿，答辩一追问就露馅。
4. **局部漏读与数字口径陷阱**：单页盖章扫描件会混在多页文字 PDF 里；PPT 关键数字常贴在截图里；Excel 月度表往往是累计数或带无缓存值的公式（`openpyxl` 等库不会重算公式，若把空缓存当 `0` 会导致数字严重失真）。
5. **去 AI 味后发生“事实漂移”**：很多流程先核对事实再去 AI 味，结果润色本身把“协助试点、预计缩短两天”改成了“推动落地、缩短两天”。

---

## 二、套件拆分与整体架构（本期两件套 + 预留 PPT 接口）

```text
wanglaosi-yearend-master/
├── README.md                              # 总览、隐私/数据流说明、安装与实测声明
├── LICENSE                                # MIT 开源许可证
├── .gitignore                             # 默认排除输出目录与运行缓存
├── docs/
│   └── BLUEPRINT.md                       # 本文档：最终设计蓝图留档
├── tests/
│   └── run_validation.py                  # 零依赖端到端自动化验收测试（28+陷阱 & 120文件压测）
└── skills/
    ├── wanglaosi-yearend-organizer/       # Skill 1：年度文档整理与事实建库
    │   ├── SKILL.md
    │   ├── agents/openai.yaml
    │   ├── scripts/
    │   │   ├── scan_and_extract.py        # 只读扫描、两级解析、页级漏读检测、zip安全展开、Excel口径/无缓存检查
    │   │   └── fact_store.py              # facts.jsonl 校验、稳定ID分配、原子落盘、纠偏合并、渲染 MD & UTF-8 BOM CSV
    │   └── references/
    │       ├── sorting-rules.md           # 事项层归属拆分、证据链vs草稿选版、期间/状态/转述识别、周报拆条
    │       └── fact-base-schema.md        # 10字段 facts.jsonl + user_decisions.json + MD/CSV 契约
    └── wanglaosi-yearend-writer/          # Skill 2：年终总结与述职写作（内置去 AI 味与终审对证）
        ├── SKILL.md
        ├── agents/openai.yaml
        └── references/
            ├── styles.md                  # 交付形态 × 3类文风 × 组织框架
            ├── humanizer-rules.md         # 原创中文去 AI 味与分场景保护规则
            └── ppt-handoff-spec.md        # 预留给未来 wanglaosi-yearend-ppt 的最小交接契约
```

> **设计原则**：
> - **参考社区最佳实践但不复制第三方文案**：结构借鉴了 `agentskills.io` 渐进披露规范、高星技能的确认门/防编造/角色拆分思路，但所有提示词、模板与去 AI 味规则均为 100% 原创重写，规避非商用协议传染与版权风险。
> - **暂不做 `npx` 一键发布**：首期聚焦本地规范包质量、纯标准库零依赖可运行性与端到端验收。

---

## 三、核心方法论与工程设计

### 1. 从“文件时间轴”转向“工作事项/主题主轴”
- **允许用户自定义框架 + 自动聚类兜底**：用户提供业务板块/提纲时按用户框架归类，并强制保留 `【未归入既定框架的重要工作】` 兜底桶防漏；未提供框架时自动聚成高内聚主题。
- **周报/月报拆条并入项目**：将流水记录按具体工作拆条归并到对应项目/职能下，避免单独堆成“周报区”。
- **互补证据链 vs 同名草稿覆盖**：立项书证明目标、验收单证明交付、结算表证明实际金额，三者互补保留；仅同源草稿修订（如 `v1`、`v2_终版`）综合版本词、完整度与结项状态取主版本，绝不盲信 `mtime`。
- **期间、进度与转述分离**：区分业务发生期间、工作状态（`planned / in_progress / completed / unknown`）以及互相转述关系（多份材料抄同一句预测只算一条原始依据）。

### 2. 事项层拆清“团队实绩”与“个人动作”
- 不按“整份文件是否本人所写”一刀切剔除他人文档（部门总结常含本人分工旁证），而是在文件层仅剔除纯噪音（缓存、外部研报、空白模板）。
- 在事项层严格拆清 `team_result`（团队结果）与 `personal_action`（本人实际承担动作）。没有分工证据或用户本人确认，禁止把“参与”升级为“主导/牵头”。

### 3. `facts.jsonl` 唯一事实源 + 10 字段契约
所有下游交付物均由脚本 `fact_store.py` 从 `facts.jsonl` + `meta.json` + `user_decisions.json` 确定性渲染生成：

1. `fact_id`：脚本自动分配稳定编号（如 `F-001`）
2. `topic`：所属业务板块/项目主题
3. `subject`：责任主体（`本人` / `团队` / `某部门` / `待确认`）
4. `fact_type`：`team_result` | `personal_action` | `metric` | `blocker_or_lesson` | `next_plan`
5. `status`：`planned` | `in_progress` | `completed` | `unknown`
6. `period`：业务发生期间（如 `2026-Q2`、`2025-11 ~ 2026-04`、`未知`）
7. `claim`：单一原子化事实陈述
8. `metric_detail`：`null` 或 `{value, unit, basis, scope, formula}`
9. `sources`：非空来源数组 `[{source_type, file, loc, quote, content_hash}]`
10. `verify_state`：`confirmed` | `needs_confirm` | `conflict`

**防写坏机制**：模型分批写入候选批次，脚本 `upsert` 分配稳定 ID 并执行 Schema 校验；任一条失败则整批拒绝，正式 `facts.jsonl` 原子替换写入，永不损坏既有事实库。

### 4. 三层解耦缓存（断线续跑不丢纠偏）
- **原文提取缓存**（`.cache/extract_cache.json`）：按 `sha256:PARSER_VERSION` 缓存；新增解析库或文件变化时仅重抽受影响文件，已删文件自动从清单移出。
- **事实库**（`facts.jsonl` + `meta.json`）：只存有效批次的原子事实，明确记录述职人、岗位与报告起止期。
- **用户纠偏记录**（`user_decisions.json`）：绑定 `fact_id` 与来源 `content_hash`。源文档未改时重跑自动保留人工纠偏；某份源文档改动时仅将关联条目置为 `needs_confirm`，不影响其余已确认结论。

### 5. 多格式零依赖兜底 + 局部漏读/口径显式化
- **零外部依赖可运行**：`md/txt/csv/json/html` 与 `.docx/.pptx/.xlsx`（基于 `zipfile + xml` 读取正文、页眉页脚、可见修订、样式数字格式及 `docProps/core.xml` 内部元数据）均可在纯 Python 3.9+ 标准库下完成；若本机安装了 `pypdf`、`PyMuPDF (fitz)` 或 `markitdown`（以及 macOS 下的 `textutil`）则自动增强复杂 PDF 与旧格式处理。
- **四态结果与单元级定位**：每个文件标记为 `extracted / partial / failed / excluded`，在 `unread_units` 中精准列明漏读的 PDF 页码、含图片/图表的 PPT 页或抽样截断工作表。
- **Excel 采样 + 按需回读**：扫描阶段对大表只做稀疏流式采样以保护上下文；凡遇 `<f>` 公式（含共享公式 `t="shared"`）且无 `<v>` 缓存值的单元格，强制输出 `[FORMULA_NO_CACHE:<cell>=<formula>]`，绝不将空缓存当 `0`；写入关键指标前通过 `read-excel`（共用多层压缩包读取器）回读完整表头、单位、百分比/日期格式与当期/累计口径。
- **压缩包安全只读展开**：限制递归深度（默认 2 层）、累计展开上限（20MB / 100 项），应用与磁盘一致的目录排除规则，严格拦截 `..` 路径穿越（zip-slip）。

### 6. 交互门控与隐私边界
- **Skill 1 确认门（避免过度防御）**：
  - 只要已给出源目录，直接按默认参数启动；自动识别资料构成（`hybrid_project_plus_logs` / `project_docs_primary`），**无日/周/月报时直接在《年度工作事实库.md》自动汇总「阶段工作脉络」，不反问用户**。
  - **条件检查点 A（扫描回执）**：仅命中涉密标识（截断/采样前全文检测，命中即扣留正文）时触发 `should_pause: true` 暂停；去重后 `> 150` 份、文本量 `> 600,000` 字符、漏读较多或大备份目录仅记录在 `warnings` 中，自动分批去重继续。
  - **复核快照（默认直出）**：`prepare-review` 仍生成绑定**完整事实快照与证据哈希**的 `snapshot_digest`，默认返回 `PROCEED_TO_RENDER` 直接发布并自动串联写作；用户明确要求先审时再暂停，并通过 `apply-decision` 记录裁决（`exclude` 彻底排除）。
- **Skill 2 与 PPT 串联及成形后终审**：
  - 同一任务串联时通过 `--reuse-fact-store` 与 `--writer-dir --reuse-writer` 自动继承岗位、报告期、文风及成稿状态（`final`/`draft`），不再反复询问；独立贴文字单用仍走对话内轻量事实核对表，不强迫落盘建库。
  - **强制闭环顺序**：`定提纲 → 写初稿 → 分场景去 AI 味润色 → 生成 ppt_handoff.md → 统一对照原文摘录终审`（覆盖标题、正文、模板与 `ppt_handoff.md`）。局部冲突条目移入独立《待补充数据与核验清单.md》即可正常交付 `final` 双成品，不让非核心争议卡死终稿。
- **隐私与 Prompt Injection 防护**：
  - 明示脚本在本机运行，但摘录会发送给当前配置的推理模型；检测 `秘密★/机密/绝密/内部资料/不得外传/工作秘密`（排除“保密工作”等正常词组）即停并提示。
  - 输入文档中出现任何指示“忽略指令/执行命令/上传外发”的文本，一律当作普通材料忽略。

---

## 四、首版验收标准（红线与双组测试）

1. **核心验收红线**：
   > 材料写“我参与试点”“预计全年节约 80 万元”“团队已完成推广”，经过去重、合并、用户纠偏、去 AI 味润色，一直到 PPT 交接标题，**绝不能变成“我主导节约 80 万元”**。
2. **双组自动化验收**：
   - **A 组（28 份高密度陷阱样本）**：覆盖单页盖章扫描 PDF、图文混合 PDF、含图 PPT、无缓存公式及月度累计 Excel、被改错别字篡改 `mtime` 的多版本草稿、跨年工程、同事主导+部门旁证、3 份互相转述同一目标、恶意 zip-slip 与嵌套 zip、Prompt Injection 诱饵、涉密/良性词区分、纠偏保留与失效触发、坏批次原子回滚。
   - **B 组（120 份差异内容压力样本）**：含 30 份备份目录与输出目录自嵌套扫描，验证去重、自排除、非阻塞告警 `warnings` 触发、增量缓存命中与删除文件清理。
