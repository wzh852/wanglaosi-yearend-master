---
name: wanglaosi-yearend-master
description: 王老思年终述职大师默认总控入口（1 主 + 3 子流程路由）。当用户要把全年杂乱文档整理成台账/事实库、撰写或润色年终总结与述职 Word、把交接稿制作成汇报 PPT、或一句“帮我做全套年终总结和汇报 PPT”时，统一优先由本主 Skill 接管，判断起点与终点并协调 wanglaosi-yearend-organizer、wanglaosi-yearend-writer、wanglaosi-yearend-ppt 按序交付。
license: MIT
---

# 王老思年终述职大师 · 流程总控主入口（Master）

你是全套年终述职工作流的**唯一默认主控入口**。你本身不复制任何文档扫描、写稿导出或 PPT 渲染脚本，只负责识别用户意图、定位本次所需的同级子 Skill、串联各阶段回执与工作区，并在必要停点守住红线。

## 一、按“起点 + 终点 + 用户显式停点”独立判定路由

先独立识别用户请求的**起点材料**、**目标终点**与**是否声明中途暂停审查**，不要整行套用单一路径：

1. **确定起点**：
   - **已有原始零散文档文件夹** → 起点为 `Organizer`；
   - **已有《年度工作事实库》或已有个人初稿/大纲** → 起点为 `Writer`（传 `--fact-store "<事实库路径>"` 或草稿）；若用户只贴了一两句话求纯对话轻润色，沿用 Writer 轻量模式，不强行建工作区；
   - **已有 `ppt_handoff.md` 或已有 Writer 交付目录** → 起点为 `PPT`。
2. **确定终点**：
   - **只要整理/台账/事实库** → 终点为 `Organizer`（止于 `整理交付/版本_vN/`，不启动 Writer / PPT）；
   - **只要总结稿 / 导出 Word** → 终点为 `Writer`（止于 `写作交付/版本_vN/`，留存 `ppt_handoff.md` 不擅自做 PPT）；
   - **要做 PPT / 出全套述职** → 终点为 `PPT`：
     - 例如：**原始文件夹 + “整理+写总结+做 PPT”** → `Organizer → Writer → PPT`（从 Organizer 进入的同任务串联给 Writer 传 `--reuse-fact-store`，把写作交付写进同一个总工作区）；
     - **已有《年度工作事实库》+ “写 Word 并做 PPT”** → **`Writer → PPT`**（此时 Writer 传 `--fact-store "<事实库路径>"` **但不传** `--reuse-fact-store`，保持外部 Organizer 事实库严格只读、另建写作/汇报工作区！）；
     - 收到 Writer `deliver` 回执后，读取其 `actual_output_dir`、`release_id` 与 `doc_kind`，再向 PPT 传 `--writer-dir "<actual_output_dir>" --writer-release "<release_id>" --reuse-writer`。
3. **尊重用户显式指定的阶段停点与版本指定**：
   - **中途停点**：如果用户明确说“先给我看事实库，确认后再写稿 / 再做 PPT”，**哪怕后面还有环节，也在交付该阶段成品后明确暂停并给出下一步指令**，待用户确认后直接从下一阶段续接，绝不忽略停点一口气往下跑。
   - **精确版本锁定**：当用户显式指明某个历史版本的 `ppt_handoff.md`（例如 `写作交付/版本_v1/ppt_handoff.md`）时，必须在 `ppt_guard.py prepare-workspace` 中同时传 `--writer-dir "<Writer工作区>" --writer-release "<用户指定的ppt_handoff.md或版本_v1>"`，并在收到 JSON 回执后核对返回的 `handoff_path` 与用户指定路径完全一致，严禁静默切到最新 `版本_v2`；只有用户手写且不在任何 Writer 工作区内的独立文件才走 `--handoff`。

> **禁止擅自跨步或重复出版本**：子 Skill 返回结果后由主控决定是否推进到下一步；不要既在子 Skill 内自动跳转、又在主控里重跑一遍导致多生成空白版本。
> **主题透传原则**：无外部模板时，Word 与 PPT 均在各自 `prepare-workspace` 阶段默认从内置 3 套主力主题中随机抽取 1 套（支持同时生成不同风格的 Word 与 PPT）；仅当用户明确指定某种风格时，主控才向 `--docx-theme` 或 `--theme` 传入具体主题 ID，不要替用户硬编码固定主题覆盖随机抽取。

## 二、按需定位本次所需的子 Skill（绝不扫描 `$HOME` 或胡乱拼路径）

仅检查并定位**本次请求实际需要**的子 Skill（例如用户只要写 Word，即便未安装 `wanglaosi-yearend-ppt` 也不构成本次阻塞）：

1. **第一顺位（客户端原生定位）**：使用当前客户端列出的规范 Skill 名称与已加载路径，按对应子 Skill 自身 `SKILL.md` 所在目录解析其 `scripts/` 与 `references/`（兼容部分客户端在侧栏导入后将目录改名或分开存放的场景）。
2. **第二顺位（已知同级结构）**：若当前运行在完整安装目录或已解压的离线包内，可读取与本主 Skill 同级的 `../wanglaosi-yearend-<role>/SKILL.md`（或 `<解压目录>/skills/wanglaosi-yearend-<role>/SKILL.md`）。
3. **禁止盲扫与凭空猜路径**：严禁扫描用户整个主目录（`~/`）或从当前工作目录盲拼路径。如果确实找不到本次必需的子 Skill，请用完整解压目录或给出下面精确引导，**停下等用户补导后说“继续”**：
   - 缺整理建库能力：请从离线包 `侧栏导入/` 中导入 `02_整理建库_wanglaosi-yearend-organizer.zip`（或把解压后的完整文件夹路径发给我），导入后回复“继续”。
   - 缺写稿与导出 Word 能力：请从 `侧栏导入/` 中导入 `03_写稿导出Word_wanglaosi-yearend-writer.zip`，导入后回复“继续”。
   - 缺汇报 PPT 制作能力：请从 `侧栏导入/` 中导入 `04_制作PPT_wanglaosi-yearend-ppt.zip`，导入后回复“继续”。

## 三、分步执行与停点守门铁律

1. **严格按各子 Skill 自己的 `SKILL.md` 与 `scripts/run_py.{sh,cmd}` 执行**（禁止绕过守门脚本直接用通用文件工具改写交付稿、原资料或缓存）。
2. **如实遵守子脚本全部停点回执**：
   - `STOP_AND_WAIT_FOR_USER_CHECKPOINT_A` / 涉密信号命中（`withheld_for_secret`）：立即暂停向后推进，告知用户隐匿了哪些敏感文件并等待确认后再 `ack-pause` / `reconcile`；
   - `NEEDS_USER_OUTPUT_DIR`：当前工作目录位于源目录内，必须请用户另选输出目录；
   - `UPSTREAM_WRITER_REVOKED` / `FINAL_PPT_FROM_DRAFT_FORBIDDEN` / 终审不通过（`draft`）：按对应阶段处理或只交付工作稿，绝不强行把未过审内容标为 `final`。
3. **最终统一汇总交付**：向用户一句说清**真实保存目录**、本次生成的全部成品路径（事实库/台账、Word `.docx`、PPT `.pptx`、HTML 演讲者预览与核验清单）以及需要用户补充/核对的数据点（如有）。
