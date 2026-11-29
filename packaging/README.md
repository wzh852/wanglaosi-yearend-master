# 离线免安装分发说明（方案 2 · 按系统分包、代码完全一致）

`wanglaosi-yearend-master` 支持**完全相同的 3 个 Skill 源码**跨平台运行（macOS / Linux / Windows），并内置纯 Python 宽松许可库 `pypdf` 与 `xlrd`。

## 环境发现与零联网安装策略（不写死版本）

所有 `SKILL.md` 均统一通过跨平台运行器执行（macOS/Linux 用 `scripts/run_py.sh`，Windows 用 `scripts/run_py.cmd`）：
1. **优先复用本机已有 Python（3.8+ 均可）**：自动探测本机可用 Python（跳过 macOS 无 CLT 的 `/usr/bin/python3` 弹窗与 Windows Store 空壳 stub），若有多个则自动挑选最高版本直接复用；
   - `3.10+`：原生启用内置 `pypdf 7.2` + `xlrd 2.0.2` + Word/PPT 读写全部能力；
   - `3.8 / 3.9`：直接复用已有 Python 跑通扫描、Excel、Word（`.docx`）与 PPT（`.pptx`），不强迫额外装包（macOS 下文本 PDF 由系统 `PDFKit` 自动接管）。
2. **找不到任何可用 Python 时，自动零联网安装随包依赖**：自动从交付文件夹内的 `offline_runtime/` 解压对应平台的独立 Python 3.12 运行时到本机私有目录（`~/.yearend-master/runtime` 或 `%USERPROFILE%\.yearend-master\runtime`），无需联网、无需管理员权限、不污染系统环境。

## 按目标系统打包（Scheme 2）

在一台联网的打包机执行（只要提前装好 `uv`）：

```bash
# 打 Mac Apple Silicon (M1-M4) 离线分发文件夹
bash packaging/build_portable_bundle.sh --platform macos-arm64 ./dist/王老思年终述职大师_Mac苹果芯片离线版

# 打 Mac Intel 离线分发文件夹
bash packaging/build_portable_bundle.sh --platform macos-x86_64 ./dist/王老思年终述职大师_MacIntel离线版

# 打 Windows 64位 离线分发文件夹
bash packaging/build_portable_bundle.sh --platform windows-x64 ./dist/王老思年终述职大师_Windows64位离线版
```

每个打包文件夹内的 `skills/` 目录（包含 `wanglaosi-yearend-master`、`organizer`、`writer`、`ppt` 四个完整一致的目录）以及 `侧栏导入/` 内的 4 个单 Skill `.zip` **逐字节完全一致**，仅 `offline_runtime/` 内放各自平台的那一份离线 Python 压缩包。

## 通用安装与小白入口（不再硬编码猜品牌目录）

- **`install.sh` / `install.cmd`（给 AI Agent 或命令调用）**：不猜 `.claude`/`.codex`/`.workbuddy` 等目录，必须显式传 `--target "<当前Agent真实skills目录>"` 或 `--runtime-only`（只准备离线运行时，供侧栏导入或就地运行）。
- **`点我准备离线环境.command` / `Start_Offline_Setup.cmd`（给人类小白直接双击）**：自动在本地备好离线 Python 后，输出可复制给任意 Agent 的提示语与 `侧栏导入/` 说明。
- **`侧栏导入/*.zip`**：每个压缩包顶层直接是 `SKILL.md` 与 `LICENSE`，专门适配 WorkBuddy、豆包工作等只支持单 Skill 压缩包的 GUI 导入框。
