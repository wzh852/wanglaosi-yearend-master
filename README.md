# 王老思年终述职大师（`wanglaosi-yearend-master`）

把一年攒在硬盘里的几十上百份杂乱文件（周报、月报、方案、汇报 PPT、Excel 表格、PDF、Markdown、ZIP 压缩包等），整理成**不靠文件修改时间、不错领团队功劳、每条数字能回溯原文位置**的年度事实库，再写成自然、真诚、去 AI 味且经得起领导追问的年终总结或述职稿。

> 本仓库遵循 [Agent Skills 规范](https://agentskills.io/specification)，核心脚本仅依赖 **Python 3.9+ 标准库**即可直接运行（无需预先 `pip install` 一堆第三方库）；完整设计蓝图见 [docs/BLUEPRINT.md](docs/BLUEPRINT.md)，大模型依从性测试清单见 [docs/COMPLIANCE_EVAL.md](docs/COMPLIANCE_EVAL.md)。

---

## 一、套件包含什么（1 个总控主入口 + 3 个独立子技能）

> 平时使用**永远只需要认准 `wanglaosi-yearend-master`（主入口）**，它会自动判断你的意图（出全套、只整理台账、只写总结 Word 或只做 PPT）并按需串联下游，不需要你自己记住 3 个子 Skill 怎么切换。

| Skill | 定位 | 独立使用场景 | 主要产物（均按版本独立归档） |
| --- | --- | --- | --- |
| **`wanglaosi-yearend-master`** | **唯一默认总控主入口**（MIT） | 接收一句话诉求，自动判断起点与终点并协调下游；缺某项子技能时精确引导 | 路由编排层（不复制代码，保持 MIT / AGPL-3.0 协议清晰） |
| **`wanglaosi-yearend-organizer`** | **文档整理与事实建库**（MIT） | 杂乱文件夹盘点（内置 `pypdf`/`xlrd`，支持 `.pdf`/`.xls`/`.docx`/`.xlsx`/`.pptx`/`.zip`/识图队列/表格体检算式/个人汇报语气画像） | 工作区根：`facts.jsonl` + `meta.json` + `user_decisions.json`；版本包 `整理交付/版本_vN/`：`年度工作事实库.md`、`年度工作台账.csv`（UTF-8 BOM + 公式隔离）、`文件归类与忽略清单.md` |
| **`wanglaosi-yearend-writer`** | **述职写作、苛刻纠错与终审导出**（MIT） | 承接事实库与个人汇报语气画像出稿、同模型子 Agent 最多 2 轮苛刻纠错、默认无损导出 Word `.docx`（无模板时从 3 套白底获奖级精装版式 `swiss_monograph` / `consulting_flagship` / `oriental_editorial` 随机三选一或显式指定，主阅读区自动清洗 `[F-xxx]` 并收归文末《事实依据索引》；支持指定 Word `.docx` 模板只读识别与克隆套用，保留分节/页眉/红头/表格，并按需导 HTML/TXT/PDF） | 版本包 `写作交付/版本_vN/`：`年终总结_工作稿/终稿.md`、`.docx`（及可选导出格式/`docx_template_plan.json`）、`待补充数据与核验清单.md`、`ppt_handoff.md` |
| **`wanglaosi-yearend-ppt`** | **汇报型原生可编辑 PPT 生成**（AGPL-3.0） | 承接 `ppt_handoff.md`（或独立交接稿），零外部依赖内置三套改编自 [大师的 AI 小灶 `dashi-ppt-skill`](https://github.com/chuspeeism/dashi-ppt-skill) 的精装主题（冷白调研/深色图谱/深蓝杂志，无模板时随机三选一或显式指定；另兼容三套经典配色）直出可编辑 `.pptx`，或只读克隆用户 `.pptx` 模板 + HTML 演讲者预览 | 版本包 `PPT交付/版本_vN/`：`年终述职汇报.pptx`、`述职演示_演讲者预览.html`、`deck.json` / `template_plan.json` |

### 为什么不直接“丢一个文件夹给 AI 写总结”？
1. **文件 `mtime` 是骗人的**：两个月后改一个错别字、微信传一次文件，`mtime` 就会刷新；本套件以**工作事项与业务期间**为主轴，不盲信文件时间。
2. **防止功劳张冠李戴**：周报写“我参与试点”、方案写“预计节约 80 万”、部门总结写“团队完成推广”，直出总结极易写成“我主导节约 80 万”。本套件在**事项层**拆清 `team_result` 与 `personal_action`，用户裁决绑定**完整事实快照与证据哈希**，且在去 AI 味润色与 PPT 交接标题生成**之后**强制统一回溯原文摘录终审。
3. **局部漏读、涉密扣留与公式口径显式化**：盖章扫描验收单、纯图或含图表 PPT 页面、大表采样截断、以及没有缓存值的 Excel 公式（含共享公式）都会被显式标出；涉密关键词在截断和采样前全文检测，命中即扣留正文不进缓存。

---

## 二、安全边界、默认位置与真实保障说明

1. **原始资料绝对只读**：扫描与核验脚本绝不修改、删除、移动或重命名源目录里的任何文件；**也绝不在源目录内部、同级同名或上级覆盖位置创建任何子目录或缓存**。
2. **输出位置与默认规则**：
   - **指定输出目录**：放进指定位置；若目标目录已存有无关文件或包含源目录，脚本会在其内独占创建 `年度总结工作区` 子目录，绝不混放。
   - **未指定输出目录**：默认在当前打开的 Agent 软件工作目录下新建专属 `年度总结工作区` 子目录；若当前工作目录恰好等于或在源目录内部，脚本在创建任何文件前即**硬拦截（`NEEDS_USER_OUTPUT_DIR`）**并请用户另选目录。
3. **不乱拷贝、不覆盖旧稿**：
   - 常规格式全部内存只读解析；若可选包 `markitdown` 需要落地临时文件，仅允许以 `0600` 权限写进 `<工作区>/.cache/tmp/` 并立即清理（零写入 `validate` 模式则绝不落盘）。
   - Organizer 与 Writer 从第一版起均通过独占版本目录（`整理交付/版本_v1/`、`写作交付/版本_v1/`……）整套发布，绝不覆盖用户原稿或手改旧版。若对账事后发现涉密资料，只清理内部库与缓存、撤销旧版引用资格并警告旧路径，绝不偷偷修改已交付文件。
4. **依从性与平台边界（如实说明）**：
   - **程序硬卡口保障**：路径隔离、防符号链接/硬链穿透、独占建目录、非覆盖版本发布、防已排除/缺失 `[F-xxx]` 引用、禁止终稿残留 `【待补` 与 `conflict`、禁止跳过扫描/快照漂移发布，全部由脚本在 POSIX（`macOS` / `Linux`，基于 `fcntl.flock` + `O_NOFOLLOW`）下硬性拦截。
   - **流程与客户端边界**：在普通聊天客户端中，“检查点停下来等用户下一条回复”依靠 `SKILL.md` 与脚本返回值中的 `STOP_AND_WAIT` 流程约束；如果使用的客户端支持目录权限沙箱（如 Claude Code / Codex / Cursor 等），**建议将源资料目录设置为客户端只读权限**，可进一步防止大模型绕开技能脚本误用通用文件编辑工具。
5. **本地执行 vs 模型推理**：文件遍历、哈希去重、文本提取、Excel 采样、涉密检测与校验全部在本机 Python 完成；非涉密文本摘录会由你当前使用的 Agent 客户端发往你配置的推理模型。

---

## 三、手工安装方式（需将 4 个目录放到同一技能根下）

`skills/` 下的四个技能包已各自打包 `LICENSE`（三个工具技能亦内置同款自适应运行器），请**整组**复制到你当前使用的 Agent 客户端技能目录中：

- **Claude Code**：复制到 `~/.claude/skills/`（或项目内 `.claude/skills/`）
  ```bash
  cp -R skills/wanglaosi-yearend-* ~/.claude/skills/
  ```
- **Codex**：复制到 `${CODEX_HOME:-$HOME/.codex}/skills/`
  ```bash
  cp -R skills/wanglaosi-yearend-* "${CODEX_HOME:-$HOME/.codex}/skills/"
  ```
- **Cursor / Antigravity / WorkBuddy / 豆包工作等任意本地 Agent**：
  - 将 `skills/` 下全部 4 个目录整组放进当前客户端自己的 skills 目录（如 `~/.workbuddy/skills/`、`.agents/skills/`、`~/.gemini/config/skills/` 等）；
  - 或在 GUI 侧栏导入框中依次导入离线包 `侧栏导入/` 里的 4 个单 Skill `.zip`。

---

## 四、使用方式

### 1. 一条龙用法
1. 对 Agent 说：**“帮我根据 `/你的工作文档目录` 整理全年资料，直接生成年终总结 Word 和述职 PPT。”**（不写输出路径时，会默认在当前 Agent 工作目录下新建专属 `年度总结工作区`）。
2. 套件会**自动识别目录里的资料构成**：有日报/周报/月报时以项目文档为主干并结合流水日志补漏与提取文风；**即使没有日报/周报/月报**，也不会停下来反问，而是直接基于项目方案、汇报、纪要与台账在《年度工作事实库.md》中自动生成按月/季归档的「阶段工作脉络」，随后默认一路串行产出 `.docx`、`.pptx` 与一页《待补充数据与核验清单.md》（仅遇到涉密关键词或源目录冲突时才暂停确认）。
3. 如果你只想先看台账或提纲再往下走，也可以在对话里明确说“先出事实库/先让我审提纲再写”，或分别单用对应 Skill。

### 2. 单独使用某一个 Skill
- **只整理文档建台账**：调用 `wanglaosi-yearend-organizer`，拿到版本化的 `年度工作台账.csv` 和 `年度工作事实库.md`。
- **只写/改年终总结**：手头只有一段文字或既有草稿时，调用 `wanglaosi-yearend-writer`；纯对话润色走轻量模式不强制建文件，需保存时通过 `writer_guard.py` 写入独立 `写作交付/版本_vN/`，原稿绝不覆盖。

### 3. 免安装内置支持、跨平台与无 Python 离线分发说明
- **零外部安装直接可用（支持 Python 3.8+ 与 macOS / Linux / Windows）**：三个 Skill 的代码**完全一致**，并通过内置自适应运行器 `scripts/run_py.sh`（macOS/Linux）和 `scripts/run_py.cmd`（Windows）优先检测并复用本机已有 Python（3.8+ 均可，高版本优先；Organizer 内置纯 Python `pypdf 7.2` 需 3.10+，3.8/3.9 下 macOS 自动改用 `PDFKit`，`xlrd` 与原生 `.docx`/`.pptx` 读写及生成全版本均原生支持）。
- **第三方致谢**：This product includes software developed by David Giffin `<david@giffin.org>` (via vendored `xlrd`)；完整清单见 [THIRD_PARTY_LICENSES.md](THIRD_PARTY_LICENSES.md)。
- **发给没有 Python 且无网络的电脑（1 主 + 3 子 + `侧栏导入/` + 离线运行时）**：在打包机执行 `bash packaging/build_portable_bundle.sh --platform macos-arm64|windows-x64 <输出目录>`（说明见 [packaging/README.md](packaging/README.md)）。安装器**不预设猜谜任何客户端路径**：让当前 Agent 先读取自己真实的技能目录后传 `install.sh --target "<目录>"`（或 `--runtime-only` 就地执行）；电脑小白也可直接双击 `点我准备离线环境.command` / `Start_Offline_Setup.cmd` 或从 `侧栏导入/` 逐个导进 GUI。

---

## 五、本地自动化验收与依从性评估

仓库内置零依赖自动化验证套件（覆盖脚本确定性行为、十字段 Schema、路径隔离与零写入拦截、原子版本发布、涉密扣留与旧版撤销、事务恢复、运行时临时文件隔离观测、Writer 门禁与 120 份文件压测）：

```bash
python3 -B tests/run_validation.py
```

真实大模型客户端的依从性对抗验收用例见 [docs/COMPLIANCE_EVAL.md](docs/COMPLIANCE_EVAL.md)。

### 开源协议（按 Skill 分目录授权）

- `skills/wanglaosi-yearend-master/`、`skills/wanglaosi-yearend-organizer/` 与 `skills/wanglaosi-yearend-writer/`：**[MIT License](LICENSE)**
- `skills/wanglaosi-yearend-ppt/`：**[GNU AGPL-3.0](skills/wanglaosi-yearend-ppt/LICENSE)**（内置主力视觉主题引用并改编自开源项目 [`chuspeeism/dashi-ppt-skill`](https://github.com/chuspeeism/dashi-ppt-skill) 的 `theme07` / `theme06` / `theme09`，完整说明见 [THIRD_PARTY_LICENSES.md](THIRD_PARTY_LICENSES.md) 与 [PPT Skill 许可说明](skills/wanglaosi-yearend-ppt/THIRD_PARTY_LICENSES.md)）
