#!/usr/bin/env bash
set -euo pipefail

# 构建“代码完全一致、按目标系统分发对应离线 Python 依赖包”的离线交付文件夹（方案 2）
# 用法：bash packaging/build_portable_bundle.sh [--platform macos-arm64|macos-x86_64|windows-x64|linux-x64] [输出目录]

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
REPO_ROOT="$(cd "${SCRIPT_DIR}/.." && pwd)"
PY_VER="${YEAREND_PY_VER:-3.12}"

TARGET_PLAT=""
DIST_DIR=""

while [ "$#" -gt 0 ]; do
  case "$1" in
    --platform)
      TARGET_PLAT="${2:-}"
      shift 2
      ;;
    --platform=*)
      TARGET_PLAT="${1#*=}"
      shift
      ;;
    -h|--help)
      echo "用法: bash packaging/build_portable_bundle.sh [--platform macos-arm64|macos-x86_64|windows-x64|linux-x64] [输出目录]"
      exit 0
      ;;
    *)
      if [ -z "${DIST_DIR}" ]; then
        DIST_DIR="$1"
      else
        echo "[ERROR] 多余参数: $1" >&2
        exit 1
      fi
      shift
      ;;
  esac
done

if [ -z "${TARGET_PLAT}" ]; then
  case "$(uname -s):$(uname -m)" in
    Darwin:arm64|Darwin:aarch64) TARGET_PLAT="macos-arm64" ;;
    Darwin:x86_64)               TARGET_PLAT="macos-x86_64" ;;
    Linux:x86_64|Linux:amd64)    TARGET_PLAT="linux-x64" ;;
    *)
      echo "[ERROR] 请显式指定 --platform（例如 macos-arm64 / windows-x64）。" >&2
      exit 1
      ;;
  esac
fi

case "${TARGET_PLAT}" in
  macos-arm64)
    UV_SPEC="cpython-${PY_VER}-macos-aarch64-none"
    ARC_NAME="cpython-${PY_VER}-macos-arm64.tar.gz"
    ARC_FMT="targz"
    PLAT_LABEL="macOS Apple Silicon (ARM64)"
    ;;
  macos-x86_64)
    UV_SPEC="cpython-${PY_VER}-macos-x86_64-none"
    ARC_NAME="cpython-${PY_VER}-macos-x86_64.tar.gz"
    ARC_FMT="targz"
    PLAT_LABEL="macOS Intel (x86_64)"
    ;;
  windows-x64)
    UV_SPEC="cpython-${PY_VER}-windows-x86_64-none"
    ARC_NAME="cpython-${PY_VER}-windows-x86_64.zip"
    ARC_FMT="zip"
    PLAT_LABEL="Windows 64位 (x86_64)"
    ;;
  linux-x64)
    UV_SPEC="cpython-${PY_VER}-linux-x86_64-none"
    ARC_NAME="cpython-${PY_VER}-linux-x86_64.tar.gz"
    ARC_FMT="targz"
    PLAT_LABEL="Linux 64位 (x86_64)"
    ;;
  *)
    echo "[ERROR] 不支持的平台: ${TARGET_PLAT}（可选: macos-arm64 / macos-x86_64 / windows-x64 / linux-x64）" >&2
    exit 1
    ;;
esac

if [ -z "${DIST_DIR}" ]; then
  DIST_DIR="${REPO_ROOT}/dist/wanglaosi-yearend-${TARGET_PLAT}"
fi

if ! command -v uv >/dev/null 2>&1; then
  echo "[ERROR] 需要先在一台联网打包机安装 uv（https://docs.astral.sh/uv/）来拉取对应平台的独立 Python 离线运行时。" >&2
  exit 1
fi

if [ -e "${DIST_DIR}" ] && [ -n "$(ls -A "${DIST_DIR}" 2>/dev/null || true)" ]; then
  echo "[ERROR] 目标目录 '${DIST_DIR}' 非空；为防误删已有文件，请改用空目录或新路径。" >&2
  exit 1
fi

echo "[1/4] 准备 ${PLAT_LABEL} 离线包目录：${DIST_DIR}"
mkdir -p "${DIST_DIR}/skills" "${DIST_DIR}/offline_runtime"

echo "[2/4] 复制 3 个完全一致的 Skill 源码包（含内置 vendor/pypdf + vendor/xlrd + 自适应运行器）..."
for s in wanglaosi-yearend-organizer wanglaosi-yearend-writer wanglaosi-yearend-ppt; do
  if [ -d "${REPO_ROOT}/skills/${s}" ]; then
    cp -R "${REPO_ROOT}/skills/${s}" "${DIST_DIR}/skills/${s}"
  fi
done
cp "${REPO_ROOT}/LICENSE" "${REPO_ROOT}/THIRD_PARTY_LICENSES.md" "${REPO_ROOT}/README.md" "${DIST_DIR}/"
find "${DIST_DIR}" \( -name "__pycache__" -o -name "*.pyc" -o -name ".DS_Store" \) -exec rm -rf {} +
chmod +x "${DIST_DIR}"/skills/*/scripts/run_py.sh

echo "[3/4] 下载并封装目标平台离线 Python ${PY_VER} (${UV_SPEC})..."
UV_STG="$(mktemp -d "${TMPDIR:-/tmp}/yearend_uv_${TARGET_PLAT}_XXXXXX")"
trap 'rm -rf "${UV_STG}"' EXIT

if [ "${TARGET_PLAT}" = "windows-x64" ] || [ "${TARGET_PLAT}" = "linux-x64" ] || [ "${TARGET_PLAT}" = "macos-x86_64" ]; then
  DL_URL="$(uv python list --all-platforms --only-downloads --output-format json "${PY_VER}" | python3 -B -c '
import json, sys
plat, pyver = sys.argv[1], sys.argv[2]
os_arch = {
    "windows-x64": ("windows", "x86_64"),
    "macos-x86_64": ("macos", "x86_64"),
    "linux-x64": ("linux", "x86_64"),
}[plat]
for item in json.load(sys.stdin):
    if (
        item.get("implementation") == "cpython"
        and item.get("variant", "default") == "default"
        and item.get("os") == os_arch[0]
        and item.get("arch") == os_arch[1]
        and str(item.get("version", "")).startswith(pyver + ".")
        and item.get("url")
    ):
        print(item["url"])
        break
' "${TARGET_PLAT}" "${PY_VER}")"
  if [ -z "${DL_URL}" ]; then
    echo "[ERROR] 无法从 uv 元数据获取 ${UV_SPEC} 下载地址" >&2
    exit 1
  fi
  TAR_DL="${UV_STG}/raw_python.tar.gz"
  curl -fSL "${DL_URL}" -o "${TAR_DL}"
  EXTRACT_DIR="${UV_STG}/extracted"
  mkdir -p "${EXTRACT_DIR}"
  COPYFILE_DISABLE=1 tar -xzf "${TAR_DL}" -C "${EXTRACT_DIR}"
  RT_DIR="$(find "${EXTRACT_DIR}" -maxdepth 1 -mindepth 1 -type d | head -n 1)"
else
  uv python install --managed-python --install-dir "${UV_STG}" --no-bin --no-registry "${UV_SPEC}" >/dev/null
  RT_DIR="$(find "${UV_STG}" -maxdepth 1 -mindepth 1 -type d | head -n 1)"
fi

if [ -z "${RT_DIR}" ] || [ ! -d "${RT_DIR}" ]; then
  echo "[ERROR] 未能在 ${UV_STG} 生成 ${UV_SPEC} 运行时目录" >&2
  exit 1
fi
find "${RT_DIR}" \( -name "__pycache__" -o -name "*.pyc" \) -exec rm -rf {} +

RT_PARENT="$(dirname "${RT_DIR}")"
RT_BASE="$(basename "${RT_DIR}")"
if [ "${ARC_FMT}" = "targz" ]; then
  COPYFILE_DISABLE=1 tar -czf "${DIST_DIR}/offline_runtime/${ARC_NAME}" -C "${RT_PARENT}" "${RT_BASE}"
else
  python3 -B - "${RT_PARENT}" "${RT_BASE}" "${DIST_DIR}/offline_runtime/${ARC_NAME}" <<'PY'
import os, sys, zipfile
root, sub, out_zip = sys.argv[1], sys.argv[2], sys.argv[3]
src_dir = os.path.join(root, sub)
with zipfile.ZipFile(out_zip, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
    for cur_root, dirs, files in os.walk(src_dir):
        dirs[:] = sorted(dirs)
        for fn in sorted(files):
            fp = os.path.join(cur_root, fn)
            rel = os.path.relpath(fp, root).replace(os.sep, "/")
            zf.write(fp, rel)
PY
fi

cat > "${DIST_DIR}/install.sh" <<'EOF'
#!/usr/bin/env bash
set -euo pipefail

# 王老思年终述职大师 · 离线一键安装与环境检测（macOS / Linux）
# 用法：bash install.sh [--target ~/.claude/skills]

BUNDLE_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
TARGET_DIR=""

while [ "$#" -gt 0 ]; do
  case "$1" in
    --target)
      TARGET_DIR="${2:-}"
      shift 2
      ;;
    --target=*)
      TARGET_DIR="${1#*=}"
      shift
      ;;
    *)
      echo "[ERROR] 未知参数: $1" >&2
      exit 1
      ;;
  esac
done

if [ -z "${TARGET_DIR}" ]; then
  for cand in "${HOME}/.claude/skills" "${CODEX_HOME:-${HOME}/.codex}/skills" "${HOME}/.agents/skills" "${HOME}/.gemini/config/skills"; do
    if [ -d "$(dirname "${cand}")" ]; then
      TARGET_DIR="${cand}"
      break
    fi
  done
  TARGET_DIR="${TARGET_DIR:-${HOME}/.claude/skills}"
fi

echo "[1/3] 安装 3 个 Skill 到：${TARGET_DIR}"
mkdir -p "${TARGET_DIR}"
for s in wanglaosi-yearend-organizer wanglaosi-yearend-writer wanglaosi-yearend-ppt; do
  rm -rf "${TARGET_DIR:?}/${s}"
  cp -R "${BUNDLE_DIR}/skills/${s}" "${TARGET_DIR}/${s}"
  chmod +x "${TARGET_DIR}/${s}/scripts/run_py.sh"
done

echo "[2/3] 缓存离线依赖包到 ~/.yearend-master/offline_runtime/（不联网）..."
mkdir -p "${HOME}/.yearend-master/offline_runtime"
cp -f "${BUNDLE_DIR}"/offline_runtime/* "${HOME}/.yearend-master/offline_runtime/" 2>/dev/null || true

echo "[3/3] 检测本机 Python 3.8+（有则优先复用，无则自动零联网解压离线运行时）..."
bash "${TARGET_DIR}/wanglaosi-yearend-organizer/scripts/run_py.sh" --check-env
echo "完成：现在可以在 Claude Code / Codex / Antigravity 中直接触发 Organizer、Writer 与 PPT。"
EOF
chmod +x "${DIST_DIR}/install.sh"

cat > "${DIST_DIR}/install.cmd" <<'EOF'
@echo off
setlocal EnableExtensions

REM Offline one-click installer & env check (Windows)
REM Usage: install.cmd [target_skills_dir] [--pause]

set "BUNDLE_DIR=%~dp0"
if "%BUNDLE_DIR:~-1%"=="\" set "BUNDLE_DIR=%BUNDLE_DIR:~0,-1%"
set "TARGET_DIR="
set "WANT_PAUSE=0"

:parse_args
if "%~1"=="" goto :args_done
if /i "%~1"=="--pause" (
  set "WANT_PAUSE=1"
  shift
  goto :parse_args
)
if not defined TARGET_DIR set "TARGET_DIR=%~1"
shift
goto :parse_args

:args_done
if "%TARGET_DIR%"=="" (
  if exist "%USERPROFILE%\.claude" set "TARGET_DIR=%USERPROFILE%\.claude\skills"
)
if "%TARGET_DIR%"=="" (
  if exist "%USERPROFILE%\.codex" set "TARGET_DIR=%USERPROFILE%\.codex\skills"
)
if "%TARGET_DIR%"=="" (
  if exist "%USERPROFILE%\.agents" set "TARGET_DIR=%USERPROFILE%\.agents\skills"
)
if "%TARGET_DIR%"=="" (
  if exist "%USERPROFILE%\.gemini\config" set "TARGET_DIR=%USERPROFILE%\.gemini\config\skills"
)
if "%TARGET_DIR%"=="" set "TARGET_DIR=%USERPROFILE%\.claude\skills"

echo [1/3] Install 3 skills to "%TARGET_DIR%"...
if not exist "%TARGET_DIR%" mkdir "%TARGET_DIR%"
for %%S in (wanglaosi-yearend-organizer wanglaosi-yearend-writer wanglaosi-yearend-ppt) do (
  if exist "%TARGET_DIR%\%%S" rmdir /s /q "%TARGET_DIR%\%%S"
  xcopy "%BUNDLE_DIR%\skills\%%S" "%TARGET_DIR%\%%S" /e /i /q /y >nul
)

echo [2/3] Cache offline runtime archive into "%USERPROFILE%\.yearend-master\offline_runtime\"...
if not exist "%USERPROFILE%\.yearend-master\offline_runtime" mkdir "%USERPROFILE%\.yearend-master\offline_runtime"
xcopy "%BUNDLE_DIR%\offline_runtime\*" "%USERPROFILE%\.yearend-master\offline_runtime\" /y /q >nul

echo [3/3] Detect host Python ^(^>=3.8^) or auto-install bundled offline runtime...
call "%TARGET_DIR%\wanglaosi-yearend-organizer\scripts\run_py.cmd" --check-env
if errorlevel 1 (
  set "INST_RC=1"
  goto :finish
)
echo Done! All 3 skills are ready to use offline.
set "INST_RC=0"

:finish
if "%WANT_PAUSE%"=="1" pause
exit /b %INST_RC%
EOF
python3 -B - "${DIST_DIR}/install.cmd" <<'PY'
import sys
from pathlib import Path
p = Path(sys.argv[1])
p.write_bytes(p.read_text(encoding="utf-8").replace("\r\n", "\n").replace("\n", "\r\n").encode("ascii"))
PY

cat > "${DIST_DIR}/AGENT_INSTALL.md" <<'EOF'
# AI Agent 自动安装与零配置运行指引

当你（AI 助手 / Agent）从用户这里收到本压缩包或文件夹时，**不要让用户手工敲命令或自己双击脚本**，请直接由你按以下 2 步静默完成：

1. **若用户给的是 `.zip` 压缩包**：先在当前工作目录或用户桌面解压（保留目录结构；如已解压请直接使用解压后的文件夹 `<BUNDLE_DIR>`）。
2. **自动静默安装并检测离线 Python 环境（无 `--pause`、不卡交互）**：
   - **macOS / Linux**：
     ```bash
     bash "<BUNDLE_DIR>/install.sh"
     ```
     （若你使用的客户端读取特定技能目录，例如 `~/.codex/skills`、`~/.agents/skills`、`~/.gemini/config/skills`、`~/.claude/skills`，请显式传 `--target "<当前Agent的skills目录>"`。）
   - **Windows（CMD / PowerShell）**：
     ```bat
     call "<BUNDLE_DIR>\install.cmd" "<当前Agent的skills目录>"
     ```
     （省略第二个参数时会自动检测 `.claude`、`.codex`、`.agents` 或 `.gemini\config`；**切勿传 `--pause`**。）
3. 安装脚本会自动优先复用本机已有的 Python 3.8+（版本够用绝不重复解压）；若本机无 Python 或缺 PDF 依赖，会自动零联网解压 `offline_runtime/` 里的离线运行时并完成 `pypdf`/`xlrd` 校验。
4. 安装回执打印 `"ok": true` 后，立即加载 `wanglaosi-yearend-organizer` -> `wanglaosi-yearend-writer` -> `wanglaosi-yearend-ppt` 开始为用户整理资料、写年终总结 Word（`.docx`）和做汇报 PPT（`.pptx`）。
EOF

cat > "${DIST_DIR}/使用说明_离线免安装.md" <<EOF
# 王老思年终述职大师 · 离线使用说明（${PLAT_LABEL}）

> **给 AI 助手的自动安装指引（小白免操作）**：如果用户直接把本压缩包或文件夹丢给你使用，请先阅读同目录 [AGENT_INSTALL.md](AGENT_INSTALL.md)，由你自动解压并静默执行 \`install.sh\`（macOS/Linux）或 \`install.cmd\`（Windows，不带 \`--pause\`）完成安装与环境配置，不要让用户手工安装 Python 或敲命令。

本目录包含 **完全一致的 3 个 Skill 源码包**（\`skills/\`）与 **对应系统的零联网离线 Python 依赖包**（\`offline_runtime/${ARC_NAME}\`）。

## 环境自动适配规则
- **电脑已有 Python 3.8+**：脚本会自动发现并优先复用（\`>=3.10\` 或已配 \`pypdf\` 直接复用并启用全部 PDF 解析能力；macOS 上 \`3.8/3.9\` 也可通过系统 \`PDFKit\` 直接复用；若非 macOS 端仅有缺少 \`pypdf\` 的 \`3.8/3.9\`，会优先启用随包离线运行时，若无离线包则自动回落兼容模式运行其余核心功能）。
- **电脑没有 Python（或网络极差）**：自动零联网解压 \`offline_runtime/${ARC_NAME}\` 到本机私有目录（macOS/Linux 在 \`~/.yearend-master/runtime\`，Windows 在 \`%USERPROFILE%\.yearend-master\runtime\`），直接跑通全部读文件、写 Word（\`.docx\`）与出 PPT（\`.pptx\`）。

## 两种用法（任选其一）

### 用法 A：直接丢给本地 AI 客户端自动安装（最省心）
把压缩包或解压后的文件夹发给当前使用的本地 Agent（Antigravity / Claude Code / Codex / Cursor 等），让它阅读 \`AGENT_INSTALL.md\` 并直接完成安装、资料整理、生成 Word 和 PPT。

### 用法 B：手工安装进全局技能目录（可选）
- **macOS / Linux**：
  \`\`\`bash
  bash install.sh
  # 若需指定目录：bash install.sh --target ~/.codex/skills
  \`\`\`
- **Windows（CMD / PowerShell）**：
  \`\`\`bat
  install.cmd
  REM 若需指定目录：install.cmd "%USERPROFILE%\.codex\skills"
  \`\`\`

### 用法 C：不安装，直接从当前目录调用脚本
macOS/Linux 调用 \`bash "<本目录>/skills/<skill名>/scripts/run_py.sh"\`，Windows 调用 \`"<本目录>\\skills\\<skill名>\\scripts\\run_py.cmd"\`，首次运行即自动检测环境并离线生效。
EOF

echo "[4/4] 离线校验..."
if [ "${TARGET_PLAT}" = "macos-arm64" ] && [ "$(uname -s):$(uname -m)" = "Darwin:arm64" ]; then
  RT_TEST_HOME="$(mktemp -d "${TMPDIR:-/tmp}/yearend_rt_test_XXXXXX")"
  YEAREND_FORCE_BUNDLED=1 YEAREND_RUNTIME_HOME="${RT_TEST_HOME}" \
    bash "${DIST_DIR}/skills/wanglaosi-yearend-organizer/scripts/run_py.sh" --check-env
  rm -rf "${RT_TEST_HOME}"
fi
du -sh "${DIST_DIR}"
echo "完成：已生成 ${PLAT_LABEL} 离线包 -> ${DIST_DIR}"
