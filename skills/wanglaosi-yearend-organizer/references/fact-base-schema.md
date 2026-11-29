# `facts.jsonl` 与衍生文件数据契约

`facts.jsonl`、`meta.json` 与 `user_decisions.json` 共同构成 `wanglaosi-yearend-organizer` 的唯一结构化事实源。`整理交付/版本_vN/` 下的《年度工作事实库.md》《年度工作台账.csv》与《文件归类与忽略清单.md》由 `scripts/fact_store.py render` 在通过只读防漂移校验与快照核对后确定性原子发布。

---

## 一、`facts.jsonl` 十字段定义（每行一条 JSON 对象，按物理换行 `\n` 分隔）

| 字段 | 类型 | 必填 | 允许值 / 约束 | 说明 |
| --- | --- | --- | --- | --- |
| `fact_id` | string | 正式库必填 | 必须匹配 `^F-\d{3,}$`（批次提交时可省略或附瞬态 `client_key` 用于幂等重试） | 稳定事实编号，供纠偏、写作引用与 PPT 交接绑定 |
| `topic` | string | ✅ | 非空字符串 | 所属板块或项目主题（自定义框架名或自动聚类主题） |
| `subject` | string | ✅ | 非空字符串（如 `本人`、`团队`、`xx部门`、`待确认`） | 这条陈述的主体，严禁团队/个人混写 |
| `fact_type` | string | ✅ | `team_result` \| `personal_action` \| `metric` \| `blocker_or_lesson` \| `next_plan` | 事实类别 |
| `status` | string | ✅ | `planned` \| `in_progress` \| `completed` \| `unknown` | 该事项对应的工作进度 |
| `period` | string | ✅ | 如 `2026-Q2`、`2026-03 ~ 2026-08`、`未知` | 业务实际发生期间（非 OS `mtime`） |
| `claim` | string | ✅ | 单一原子陈述（一句一件事，保留限定词） | 如“参与 XX 试点对接”；不要把多件事揉成一段 |
| `metric_detail` | object \| null | 可选 | `null` 或 `{value, unit, basis, scope, formula}`；非 `null` 时 `value` 与 `basis` 必填且非空 | 若含数值必须注明口径（预算/实际、当期/累计、分母等） |
| `sources` | array | ✅ | 非空对象数组，每项含 `source_type`, `file`, `loc`, `quote`, `content_hash` | `source_type` 限 `document` \| `user_statement` \| `paraphrase`；`document` 与 `paraphrase` 必须附真实 64 位 SHA-256 `content_hash` |
| `verify_state` | string | ✅ | `confirmed` \| `needs_confirm` \| `conflict` | 核验状态；存在疑点或未解决冲突时不得设为 `confirmed` |

> **批次回传说明**：输入批次 JSONL 可临时携带 `"client_key"` 字段以支持重跑幂等去重；脚本会在写入正式 `facts.jsonl` 前剥离 `client_key` 并把映射保存到 `.cache/submission_map.json`，确保正式库严格保持 10 字段结构。

---

## 二、反面陷阱与正确示范

假设源文件里有三条信息：
- 3 月周报：“本周**参与**了客服机器人**试点**的接口联调。”
- 立项方案：“项目上线后，**预计**全年可节约人力成本 **80 万元**。”
- 9 月部门总结：“**团队**已完成客服机器人在全业务线的正式**推广**。”

### ❌ 错误合并（绝对禁止）
```json
{"topic":"客服机器人项目","subject":"本人","fact_type":"personal_action","status":"completed","period":"2026","claim":"本人主导完成客服机器人全线推广，全年节约成本80万元","verify_state":"confirmed"}
```
*错误原因*：将“参与”偷换为“主导”，将“团队推广”冒领为个人，将“预计节约”偷换为已实现实绩。

### ✅ 正确拆分（必须如此建库）
```json
{"topic":"客服机器人项目","subject":"本人","fact_type":"personal_action","status":"completed","period":"2026-03","claim":"本人参与客服机器人试点的接口联调工作","metric_detail":null,"sources":[{"source_type":"document","file":"01_3月周报.md","loc":"Line 2","quote":"本周参与了客服机器人试点的接口联调","content_hash":"a1b2c3...64hex..."}],"verify_state":"confirmed"}
{"topic":"客服机器人项目","subject":"团队","fact_type":"team_result","status":"completed","period":"2026-09","claim":"团队完成客服机器人在全业务线的正式推广","metric_detail":null,"sources":[{"source_type":"document","file":"08_9月部门总结.docx","loc":"word/document.xml P1","quote":"团队已完成客服机器人在全业务线的正式推广","content_hash":"d4e5f6...64hex..."}],"verify_state":"confirmed"}
{"topic":"客服机器人项目","subject":"团队","fact_type":"metric","status":"planned","period":"2026立项阶段","claim":"立项方案测算该项目上线后预计全年可节约人力成本80万元（尚缺实际结算数据印证）","metric_detail":{"value":80,"unit":"万元","basis":"立项预计值/非实际结算","scope":"全业务线全年测算","formula":""},"sources":[{"source_type":"document","file":"07_立项方案_终版.docx","loc":"word/document.xml P9","quote":"预计全年可节约人力成本 80 万元","content_hash":"7890ab...64hex..."}],"verify_state":"needs_confirm"}
```

---

## 三、三层文件职责与防篡改规则

- `meta.json`：记录 `subject_person`、`report_period`、`source_dirs`、`custom_framework`、`store_version` 与 `updated_at`，确保下游 `wanglaosi-yearend-writer` 不会接错年份或岗位；非空库变更人员或报告期默认拦截，防串年污染。
- `user_decisions.json`：记录用户 `confirm` / `override` / `exclude` 裁决，并**同时绑定 `bound_evidence_hashes` 与 `bound_fact_snapshot`**。
  - `confirm`：只有来源哈希与事实快照都未改变时才自动保持 `confirmed`；一旦 `claim`、`subject`、`status`、`metric_detail` 或来源变动，自动撤销确认并标 `stale` 要求重核。
  - `exclude`：从有效 `facts.jsonl`、新发布的 `整理交付/版本_vN/` 与 Writer 输入中彻底过滤，只在 `user_decisions.json` 与新版《文件归类与忽略清单.md》留档。若 `reconcile` 在已有交付后发现新增涉密/排除项，**绝不静默修改或删除已交付的旧版目录**，而是在 `.cache/releases.json` 撤销其引用资格并提示人工核查旧版路径，再输出干净新版本。
- `整理交付/版本_vN/年度工作台账.csv`：采用 `utf-8-sig`（带 UTF-8 BOM）导出，并对导出单元格做电子表格公式字符隔离防护（原始 `facts.jsonl` 保持原样）。
- `整理交付/版本_vN/年度工作事实库.md`：包含资料构成摘要、`⚠️ 待核实与冲突项速览`、`📅 阶段工作脉络（按业务期间自动汇总）`（不依赖文件 `mtime`、同一事实只出现一次、未写明日期的条目归入“期间未明（按项目归档）”）以及按项目/板块归类的事实明细。
