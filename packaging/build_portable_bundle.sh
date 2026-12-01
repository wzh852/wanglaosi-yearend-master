#!/usr/bin/env bash
set -euo pipefail

# 构建“代码完全一致、1 主 + 3 子独立目录、按目标系统分发离线 Python 依赖”的离线交付文件夹
# 用法：bash packaging/build_portable_bundle.sh [--platform macos-arm64|macos-x86_64|windows-x64|linux-x64] [--reuse-runtime <archive>] [输出目录]

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
REPO_ROOT="$(cd "${SCRIPT_DIR}/.." && pwd)"
PY_VER="${YEAREND_PY_VER:-3.12}"

TARGET_PLAT=""
DIST_DIR=""
REUSE_RUNTIME="${YEAREND_REUSE_RUNTIME:-}"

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
    --reuse-runtime)
      REUSE_RUNTIME="${2:-}"
      shift 2
      ;;
    --reuse-runtime=*)
      REUSE_RUNTIME="${1#*=}"
      shift
      ;;
    -h|--help)
      echo "用法: bash packaging/build_portable_bundle.sh [--platform macos-arm64|macos-x86_64|windows-x64|linux-x64] [--reuse-runtime <archive>] [输出目录]"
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

# 严格校验 4 个 Skill（1 主 + 3 子）与各自必需文件
REQUIRED_SKILLS=(
  "wanglaosi-yearend-master"
  "wanglaosi-yearend-organizer"
  "wanglaosi-yearend-writer"
  "wanglaosi-yearend-ppt"
)
for s in "${REQUIRED_SKILLS[@]}"; do
  if [ ! -f "${REPO_ROOT}/skills/${s}/SKILL.md" ] || [ ! -f "${REPO_ROOT}/skills/${s}/LICENSE" ]; then
    echo "[ERROR] 缺少必需 Skill 目录或核心文件: ${REPO_ROOT}/skills/${s}/{SKILL.md,LICENSE}" >&2
    exit 1
  fi
done
if [ ! -f "${REPO_ROOT}/skills/wanglaosi-yearend-master/agents/openai.yaml" ]; then
  echo "[ERROR] 缺少主控 Skill 配置文件: ${REPO_ROOT}/skills/wanglaosi-yearend-master/agents/openai.yaml" >&2
  exit 1
fi
_check_req_files() {
  local s="$1"; shift
  local f
  for f in "$@"; do
    if [ ! -f "${REPO_ROOT}/skills/${s}/${f}" ]; then
      echo "[ERROR] 缺少必需入口文件: ${REPO_ROOT}/skills/${s}/${f}" >&2
      exit 1
    fi
  done
}
_check_req_files "wanglaosi-yearend-organizer" scripts/run_py.sh scripts/run_py.cmd scripts/scan_and_extract.py scripts/fact_store.py scripts/table_audit.py scripts/workspace_guard.py
_check_req_files "wanglaosi-yearend-writer" scripts/run_py.sh scripts/run_py.cmd scripts/writer_guard.py scripts/docx_template_engine.py scripts/export_formats.py scripts/word_editorial.py scripts/ooxml_common.py scripts/workspace_guard.py
_check_req_files "wanglaosi-yearend-ppt" THIRD_PARTY_LICENSES.md scripts/run_py.sh scripts/run_py.cmd scripts/ppt_guard.py scripts/ppt_builder.py scripts/ppt_template_engine.py scripts/ooxml_common.py scripts/workspace_guard.py

if [ -n "${REUSE_RUNTIME}" ]; then
  if [ ! -f "${REUSE_RUNTIME}" ]; then
    echo "[ERROR] --reuse-runtime 指定文件不存在: ${REUSE_RUNTIME}" >&2
    exit 1
  fi
  python3 -B - "${REUSE_RUNTIME}" "${TARGET_PLAT}" "${ARC_FMT}" <<'PY'
import posixpath, struct, sys, tarfile, zipfile

arc_path, plat, fmt = sys.argv[1], sys.argv[2], sys.argv[3]

def check_macho(hdr: bytes, want_cpu: int) -> bool:
    if len(hdr) < 16:
        return False
    magic_be = struct.unpack(">I", hdr[:4])[0]
    magic_le = struct.unpack("<I", hdr[:4])[0]
    if magic_le in (0xFEEDFACE, 0xFEEDFACF):
        cputype = struct.unpack("<I", hdr[4:8])[0]
        return cputype == want_cpu
    if magic_be in (0xFEEDFACE, 0xFEEDFACF):
        cputype = struct.unpack(">I", hdr[4:8])[0]
        return cputype == want_cpu
    if magic_be in (0xCAFEBABE, 0xCAFEBABF):
        nfat = struct.unpack(">I", hdr[4:8])[0]
        stride = 20 if magic_be == 0xCAFEBABE else 32
        for i in range(min(nfat, 16)):
            off = 8 + i * stride
            if off + 4 <= len(hdr) and struct.unpack(">I", hdr[off:off+4])[0] == want_cpu:
                return True
    return False

def check_elf(hdr: bytes, want_em: int) -> bool:
    return len(hdr) >= 20 and hdr[:4] == b"\x7fELF" and hdr[4] == 2 and struct.unpack("<H", hdr[18:20])[0] == want_em

def check_pe(hdr: bytes, want_machine: int) -> bool:
    if len(hdr) < 64 or hdr[:2] != b"MZ":
        return False
    pe_off = struct.unpack("<I", hdr[60:64])[0]
    if pe_off + 6 > len(hdr) or hdr[pe_off:pe_off+4] != b"PE\x00\x00":
        return False
    return struct.unpack("<H", hdr[pe_off+4:pe_off+6])[0] == want_machine

if fmt == "zip":
    try:
        with zipfile.ZipFile(arc_path, "r") as zf:
            if zf.testzip() is not None:
                raise SystemExit("corrupt zip entry")
            py_names = [
                n for n in zf.namelist()
                if n == "python.exe" or (n.endswith("/python.exe") and n.count("/") == 1)
            ]
            if not py_names:
                raise SystemExit("python.exe not found at root or depth-1 directory inside zip")
            hdr = zf.open(sorted(py_names, key=len)[0]).read(4096)
    except Exception as exc:
        print(f"[ERROR] --reuse-runtime 归档与目标平台 {plat} (zip) 不匹配或已损坏: {exc}", file=sys.stderr)
        sys.exit(1)
    if not check_pe(hdr, 0x8664):
        print(f"[ERROR] --reuse-runtime 内部 python.exe 不是有效的 Windows x86_64 PE 可执行文件", file=sys.stderr)
        sys.exit(1)
else:
    try:
        with tarfile.open(arc_path, "r:gz") as tf:
            members = {m.name.lstrip("./"): m for m in tf.getmembers()}
            cands = sorted(
                (k for k in members if k.endswith("/bin/python3") or k == "bin/python3" or k.endswith("/bin/python")),
                key=len,
            )
            if not cands:
                raise SystemExit("bin/python3 not found inside tar.gz")
            m = members[cands[0]]
            for _ in range(8):
                if m.issym() or m.islnk():
                    base = posixpath.dirname(m.name.lstrip("./"))
                    nxt = m.linkname.lstrip("./") if m.islnk() else posixpath.normpath(posixpath.join(base, m.linkname)).lstrip("./")
                    if nxt not in members:
                        raise SystemExit(f"dangling link {m.name} -> {nxt}")
                    m = members[nxt]
                else:
                    break
            if not m.isreg():
                raise SystemExit(f"target {m.name} is not a regular file")
            fobj = tf.extractfile(m)
            if fobj is None:
                raise SystemExit(f"cannot read {m.name}")
            hdr = fobj.read(4096)
    except Exception as exc:
        print(f"[ERROR] --reuse-runtime 归档与目标平台 {plat} (tar.gz) 不匹配或已损坏: {exc}", file=sys.stderr)
        sys.exit(1)
    if plat == "macos-arm64" and not check_macho(hdr, 0x0100000C):
        print("[ERROR] --reuse-runtime 内含二进制不是 macOS arm64 (Mach-O ARM64)", file=sys.stderr)
        sys.exit(1)
    elif plat == "macos-x86_64" and not check_macho(hdr, 0x01000007):
        print("[ERROR] --reuse-runtime 内含二进制不是 macOS x86_64 (Mach-O x86_64)", file=sys.stderr)
        sys.exit(1)
    elif plat == "linux-x64" and not check_elf(hdr, 62):
        print("[ERROR] --reuse-runtime 内含二进制不是 Linux x86_64 (ELF x86-64)", file=sys.stderr)
        sys.exit(1)
PY
elif ! command -v uv >/dev/null 2>&1; then
  echo "[ERROR] 需要先在一台联网打包机安装 uv（https://docs.astral.sh/uv/），或传 --reuse-runtime <离线包路径>。" >&2
  exit 1
fi

if [ -e "${DIST_DIR}" ] && [ -n "$(ls -A "${DIST_DIR}" 2>/dev/null || true)" ]; then
  echo "[ERROR] 目标目录 '${DIST_DIR}' 非空；为防误删已有文件，请改用空目录或新路径。" >&2
  exit 1
fi

echo "[1/5] 准备 ${PLAT_LABEL} 离线包目录：${DIST_DIR}"
mkdir -p "${DIST_DIR}/skills" "${DIST_DIR}/offline_runtime" "${DIST_DIR}/侧栏导入"

echo "[2/5] 复制 4 个独立 Skill（1 主入口 + 3 子技能，严格保持 MIT / AGPL-3.0 分目录边界）..."
for s in "${REQUIRED_SKILLS[@]}"; do
  cp -R "${REPO_ROOT}/skills/${s}" "${DIST_DIR}/skills/${s}"
  if [ -f "${DIST_DIR}/skills/${s}/scripts/run_py.sh" ]; then
    chmod +x "${DIST_DIR}/skills/${s}/scripts/run_py.sh"
  fi
done
cp "${REPO_ROOT}/LICENSE" "${REPO_ROOT}/THIRD_PARTY_LICENSES.md" "${REPO_ROOT}/README.md" "${DIST_DIR}/"
find "${DIST_DIR}" \( -name "__pycache__" -o -name "*.pyc" -o -name "*.pyo" -o -name ".DS_Store" \) -exec rm -rf {} +

echo "[3/5] 生成「侧栏导入/」单 Skill 独立压缩包（顶层即 SKILL.md，兼容 GUI 侧栏直接导入）..."
python3 -B - "${DIST_DIR}/skills" "${DIST_DIR}/侧栏导入" <<'PY'
import os
import stat
import sys
import zipfile
from pathlib import Path

skills_dir = Path(sys.argv[1])
sidebar_dir = Path(sys.argv[2])
mapping = [
    ("wanglaosi-yearend-master", "01_主入口_王老思年终述职大师.zip"),
    ("wanglaosi-yearend-organizer", "02_整理建库_wanglaosi-yearend-organizer.zip"),
    ("wanglaosi-yearend-writer", "03_写稿导出Word_wanglaosi-yearend-writer.zip"),
    ("wanglaosi-yearend-ppt", "04_制作PPT_wanglaosi-yearend-ppt.zip"),
]
ignore_names = {".DS_Store", "__pycache__"}

for sname, zname in mapping:
    sroot = skills_dir / sname
    out_zip = sidebar_dir / zname
    with zipfile.ZipFile(out_zip, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
        for cur_root, dirs, files in os.walk(sroot):
            dirs[:] = sorted(d for d in dirs if d not in ignore_names)
            files = sorted(f for f in files if f not in ignore_names and not f.endswith((".pyc", ".pyo")))
            rpath = Path(cur_root)
            rel_dir = rpath.relative_to(sroot)
            if str(rel_dir) != ".":
                zi_d = zipfile.ZipInfo(rel_dir.as_posix().rstrip("/") + "/")
                zi_d.external_attr = (stat.S_IFDIR | 0o755) << 16
                zi_d.flag_bits |= 0x800
                zf.writestr(zi_d, b"")
            for fn in files:
                fpath = rpath / fn
                arc = fpath.relative_to(sroot).as_posix()
                zi = zipfile.ZipInfo.from_file(fpath, arcname=arc)
                mode = 0o755 if (fpath.suffix in (".sh", ".py") or os.access(fpath, os.X_OK)) else 0o644
                zi.external_attr = (stat.S_IFREG | mode) << 16
                zi.flag_bits |= 0x800
                zi.compress_type = zipfile.ZIP_DEFLATED
                with fpath.open("rb") as fh:
                    zf.writestr(zi, fh.read())
    with zipfile.ZipFile(out_zip, "r") as zf:
        assert zf.testzip() is None
        names = set(zf.namelist())
        assert "SKILL.md" in names and "LICENSE" in names
        if sname != "wanglaosi-yearend-organizer":
            assert not any("vendor/xlrd" in n for n in names), f"Unexpected xlrd in {zname}"
PY

echo "[4/5] 封装目标平台离线 Python ${PY_VER} (${UV_SPEC})..."
if [ -n "${REUSE_RUNTIME}" ]; then
  cp -f "${REUSE_RUNTIME}" "${DIST_DIR}/offline_runtime/${ARC_NAME}"
else
  UV_STG="$(mktemp -d "${TMPDIR:-/tmp}/yearend_uv_${TARGET_PLAT}_XXXXXX")"
  trap 'rm -rf "${UV_STG}"' EXIT

  if [ "${TARGET_PLAT}" = "windows-x64" ] || [ "${TARGET_PLAT}" = "linux-x64" ] || [ "${TARGET_PLAT}" = "macos-x86_64" ]; then
    DL_URL="$((uv python list --all-platforms --all-arches --only-downloads --output-format json "${PY_VER}" 2>/dev/null || uv python list --all-platforms --only-downloads --output-format json "${PY_VER}") | python3 -B -c '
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
fi

# 去品牌预设猜谜：Agent 必须传 --target "<当前Agent的skills目录>" 或 --runtime-only
cat > "${DIST_DIR}/install.sh" <<'EOF'
#!/usr/bin/env bash
set -euo pipefail

# 王老思年终述职大师 · 通用离线安装与环境检查（macOS / Linux）
# 不预设猜谜任何特定品牌目录；调用方必须明确指定 --target "<目录>" 或 --runtime-only。

BUNDLE_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
TARGET_DIR=""
RUNTIME_ONLY=0
SKILLS_LIST=(
  "wanglaosi-yearend-master"
  "wanglaosi-yearend-organizer"
  "wanglaosi-yearend-writer"
  "wanglaosi-yearend-ppt"
)

_usage() {
  cat <<'USG'
用法：
  1) 安装到当前 Agent 的真实技能目录：
     bash install.sh --target "<当前Agent的skills目录绝对路径>"
  2) 仅准备离线 Python 运行时（配合 GUI 侧栏导入或沙箱/就地运行，不复制 Skill）：
     bash install.sh --runtime-only

说明：本脚本刻意不预设任何客户端默认目录，以防误装到用户电脑上其他未使用的软件。
人工直接双击准备环境请运行同目录：点我准备离线环境.command
USG
}

while [ "$#" -gt 0 ]; do
  case "$1" in
    --target)
      if [ "$#" -lt 2 ] || [ -z "${2:-}" ]; then
        echo "[ERROR] --target 缺少路径参数。" >&2
        _usage >&2
        exit 1
      fi
      TARGET_DIR="$2"
      shift 2
      ;;
    --target=*)
      TARGET_DIR="${1#*=}"
      if [ -z "${TARGET_DIR}" ]; then
        echo "[ERROR] --target 不能为空。" >&2
        _usage >&2
        exit 1
      fi
      shift
      ;;
    --runtime-only)
      RUNTIME_ONLY=1
      shift
      ;;
    -h|--help)
      _usage
      exit 0
      ;;
    *)
      echo "[ERROR] 未知参数: $1" >&2
      _usage >&2
      exit 1
      ;;
  esac
done

if [ "${RUNTIME_ONLY}" -eq 1 ] && [ -n "${TARGET_DIR}" ]; then
  echo "[ERROR] --runtime-only 与 --target 不能同时指定。" >&2
  exit 1
fi

if [ "${RUNTIME_ONLY}" -eq 0 ] && [ -z "${TARGET_DIR}" ]; then
  echo "[ERROR] 未指定目标技能目录。请显式传入 --target \"<当前Agent的skills目录>\"，或传入 --runtime-only。" >&2
  _usage >&2
  exit 1
fi

if [ "${RUNTIME_ONLY}" -eq 0 ]; then
  if [ -e "${TARGET_DIR}" ]; then
    if [ ! -d "${TARGET_DIR}" ]; then
      echo "[ERROR] 目标路径不是目录: ${TARGET_DIR}" >&2
      exit 1
    fi
    REAL_TARGET="$(cd "${TARGET_DIR}" && pwd -P)"
    REAL_SRC_SKILLS="$(cd "${BUNDLE_DIR}/skills" && pwd -P)"
    if [ "${REAL_TARGET}" = "${REAL_SRC_SKILLS}" ]; then
      echo "[INFO] 目标目录即离线包内置 skills/（${REAL_TARGET}），无需自覆写；继续执行运行时检查。"
      RUNTIME_ONLY=1
    fi
  fi
fi

_has_skill_entrypoint() {
  local sdir="$1"
  local sname="$2"
  case "${sname}" in
    wanglaosi-yearend-master)    [ -f "${sdir}/agents/openai.yaml" ] ;;
    wanglaosi-yearend-organizer) [ -f "${sdir}/scripts/scan_and_extract.py" ] ;;
    wanglaosi-yearend-writer)    [ -f "${sdir}/scripts/writer_guard.py" ] ;;
    wanglaosi-yearend-ppt)       [ -f "${sdir}/scripts/ppt_guard.py" ] && [ -f "${sdir}/THIRD_PARTY_LICENSES.md" ] ;;
    *) return 1 ;;
  esac
}

_is_own_skill_dir() {
  local sdir="$1"
  local sname="$2"
  local want_lic="MIT"
  local want_lic_txt="MIT License"
  if [ "${sname}" = "wanglaosi-yearend-ppt" ]; then
    want_lic="AGPL-3.0"
    want_lic_txt="GNU AFFERO GENERAL PUBLIC LICENSE"
  fi
  [ -d "${sdir}" ] && [ -f "${sdir}/SKILL.md" ] && [ -f "${sdir}/LICENSE" ] || return 1
  grep -qF "${want_lic_txt}" "${sdir}/LICENSE" 2>/dev/null || return 1
  _has_skill_entrypoint "${sdir}" "${sname}" || return 1
  awk -v target="${sname}" -v wlic="${want_lic}" '
    function trim(s) {
      gsub(/^[[:space:]]+|[[:space:]]+$/, "", s)
      return s
    }
    { sub(/\r$/, "", $0) }
    NR == 1 {
      if ($0 ~ /^---[[:space:]]*$/) { in_fm = 1; next }
      exit 1
    }
    in_fm && $0 ~ /^---[[:space:]]*$/ {
      closed_fm = 1
      in_fm = 0
      ok = (!bad_yaml && cnt["name"] == 1 && cnt["description"] == 1 && cnt["license"] == 1 && vals["name"] == target && vals["license"] == wlic && desc_raw ~ /王老思|wanglaosi-yearend-master/)
      exit (ok ? 0 : 1)
    }
    in_fm {
      if ($0 ~ /^[[:space:]]*$/) next
      # Reject comments, backslash escapes, quotes, flow markers, block scalars, anchors, tags, or non-allowlisted keys
      if ($0 ~ /[][{}#\\"\047|>&*!%@`]/ || $0 !~ /^(name|description|license):[[:space:]]+[^[:space:]].*$/) {
        bad_yaml = 1
        next
      }
      idx = index($0, ":")
      rk = substr($0, 1, idx - 1)
      cnt[rk]++
      if (cnt[rk] > 1) { bad_yaml = 1; next }
      rv = trim(substr($0, idx + 1))
      if (rv ~ /:/ || rv ~ /^[-?,]/) { bad_yaml = 1; next }
      vals[rk] = rv
      if (rk == "description") desc_raw = rv
    }
    END { if (bad_yaml || !closed_fm || cnt["name"] != 1 || cnt["description"] != 1 || cnt["license"] != 1 || vals["name"] != target || vals["license"] != wlic || !(desc_raw ~ /王老思|wanglaosi-yearend-master/)) exit 1 }
  ' "${sdir}/SKILL.md"
}

_verify_staged_skills() {
  local root="$1"
  local s
  for s in "${SKILLS_LIST[@]}"; do
    [ -f "${root}/${s}/SKILL.md" ] && [ -f "${root}/${s}/LICENSE" ] || return 1
  done
  [ -f "${root}/wanglaosi-yearend-master/agents/openai.yaml" ] || return 1
  local f
  for f in run_py.sh run_py.cmd scan_and_extract.py fact_store.py table_audit.py workspace_guard.py; do
    [ -f "${root}/wanglaosi-yearend-organizer/scripts/${f}" ] || return 1
  done
  for f in run_py.sh run_py.cmd writer_guard.py docx_template_engine.py export_formats.py word_editorial.py ooxml_common.py workspace_guard.py; do
    [ -f "${root}/wanglaosi-yearend-writer/scripts/${f}" ] || return 1
  done
  [ -f "${root}/wanglaosi-yearend-ppt/THIRD_PARTY_LICENSES.md" ] || return 1
  for f in run_py.sh run_py.cmd ppt_guard.py ppt_builder.py ppt_template_engine.py ooxml_common.py workspace_guard.py; do
    [ -f "${root}/wanglaosi-yearend-ppt/scripts/${f}" ] || return 1
  done
  return 0
}

if [ "${RUNTIME_ONLY}" -eq 0 ]; then
  echo "[1/3] 校验并安装 4 个 Skill 到：${TARGET_DIR}"
  for s in "${SKILLS_LIST[@]}"; do
    if [ -e "${TARGET_DIR}/${s}" ]; then
      if ! _is_own_skill_dir "${TARGET_DIR}/${s}" "${s}"; then
        echo "[ERROR] 目标位置已存在非本套件或归属不符的同名目录，已中止以避免误覆盖：${TARGET_DIR}/${s}" >&2
        exit 1
      fi
    fi
  done

  INST_STG="$(mktemp -d "${TMPDIR:-/tmp}/yearend_inst_stg_XXXXXX")"
  KEEP_BAK=0
  INST_BAK=""
  _cleanup_on_exit() {
    rm -rf "${INST_STG}" 2>/dev/null || true
    if [ -n "${INST_BAK}" ] && [ -d "${INST_BAK}" ] && [ "${KEEP_BAK}" -eq 0 ]; then
      if [ -z "$(ls -A "${INST_BAK}" 2>/dev/null || true)" ]; then
        rmdir "${INST_BAK}" 2>/dev/null || true
      fi
    fi
  }
  trap '_cleanup_on_exit' EXIT
  for s in "${SKILLS_LIST[@]}"; do
    cp -R "${BUNDLE_DIR}/skills/${s}" "${INST_STG}/${s}"
    if [ -f "${INST_STG}/${s}/scripts/run_py.sh" ]; then
      chmod +x "${INST_STG}/${s}/scripts/run_py.sh"
    fi
  done
  if ! _verify_staged_skills "${INST_STG}"; then
    echo "[ERROR] 离线包内部 Skill 文件不完整，已中止安装（未改动目标目录）。" >&2
    exit 1
  fi

  mkdir -p "${TARGET_DIR}"
  INST_BAK="$(mktemp -d "${TARGET_DIR}/.yearend_inst_bak_XXXXXX")"
  MOVED_BAK_LIST=()
  INSTALLED_NEW_LIST=()
  _rollback_skills() {
    local item
    for item in ${INSTALLED_NEW_LIST[@]+"${INSTALLED_NEW_LIST[@]}"}; do
      rm -rf "${TARGET_DIR:?}/${item}" 2>/dev/null || true
    done
    for item in ${MOVED_BAK_LIST[@]+"${MOVED_BAK_LIST[@]}"}; do
      if [ -e "${INST_BAK}/${item}" ]; then
        if [ -e "${TARGET_DIR}/${item}" ] || ! mv "${INST_BAK}/${item}" "${TARGET_DIR}/${item}" 2>/dev/null; then
          KEEP_BAK=1
          echo "[ERROR] 回滚未能恢复 ${item}，原备份已保留于: ${INST_BAK}" >&2
        fi
      fi
    done
  }

  for s in "${SKILLS_LIST[@]}"; do
    if [ -e "${TARGET_DIR}/${s}" ]; then
      if ! mv "${TARGET_DIR}/${s}" "${INST_BAK}/${s}"; then
        echo "[ERROR] 备份已有目录失败，正在回滚：${TARGET_DIR}/${s}" >&2
        _rollback_skills
        exit 1
      fi
      MOVED_BAK_LIST+=("${s}")
    fi
    if ! cp -R "${INST_STG}/${s}" "${TARGET_DIR}/${s}"; then
      echo "[ERROR] 复制 ${s} 失败，正在回滚恢复原有目录..." >&2
      rm -rf "${TARGET_DIR:?}/${s}" 2>/dev/null || true
      _rollback_skills
      exit 1
    fi
    INSTALLED_NEW_LIST+=("${s}")
    if [ -f "${TARGET_DIR}/${s}/scripts/run_py.sh" ]; then
      if ! chmod +x "${TARGET_DIR}/${s}/scripts/run_py.sh"; then
        echo "[ERROR] 设置执行权限失败，正在回滚恢复原有目录..." >&2
        _rollback_skills
        exit 1
      fi
    fi
  done
  if ! _verify_staged_skills "${TARGET_DIR}"; then
    echo "[ERROR] 安装后校验失败，正在回滚恢复原有目录..." >&2
    _rollback_skills
    exit 1
  fi
  rm -rf "${INST_STG}" "${INST_BAK}"
  INST_BAK=""
  CHECK_RUNNER="${TARGET_DIR}/wanglaosi-yearend-organizer/scripts/run_py.sh"
  INST_MODE="installed"
else
  echo "[1/3] --runtime-only 模式：跳过复制 Skill，准备离线 Python 运行时..."
  CHECK_RUNNER="${BUNDLE_DIR}/skills/wanglaosi-yearend-organizer/scripts/run_py.sh"
  INST_MODE="runtime_only"
fi

echo "[2/3] 缓存离线运行时归档到 ~/.yearend-master/offline_runtime/（不联网）..."
mkdir -p "${HOME}/.yearend-master/offline_runtime"
if ls -1 "${BUNDLE_DIR}/offline_runtime/"* >/dev/null 2>&1; then
  cp -f "${BUNDLE_DIR}/offline_runtime/"* "${HOME}/.yearend-master/offline_runtime/"
fi

echo "[3/3] 检测并验证 Python 3.8+ 与文档解析支持..."
CHECK_JSON="$(bash "${CHECK_RUNNER}" --check-env)"
printf '%s\n' "${CHECK_JSON}"
echo "安装结果：mode=${INST_MODE} | skills_dir=${TARGET_DIR:-<未安装，仅备妥离线运行时>} | 主入口=wanglaosi-yearend-master"
EOF
chmod +x "${DIST_DIR}/install.sh"

# 生成 Mac / Linux 人工双击引导脚本（零参数不猜目录，仅准备离线环境并输出复制给 Agent 的指令）
cat > "${DIST_DIR}/点我准备离线环境.command" <<'EOF'
#!/usr/bin/env bash
set -euo pipefail
BUNDLE_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"

echo "============================================================"
echo "  王老思年终述职大师 · 离线 Python 环境一键准备"
echo "============================================================"
if bash "${BUNDLE_DIR}/install.sh" --runtime-only; then
  echo ""
  echo "------------------------------------------------------------"
  echo "环境已准备就绪！请任选以下一种最省心的方式开始使用："
  echo ""
  echo "【方式 1】把下面这句直接复制发给任意 AI Agent 对话框："
  echo "  请先阅读 \"${BUNDLE_DIR}/AGENT_INSTALL.md\" 安装并使用 wanglaosi-yearend-master 为我整理资料、写年终总结并做 PPT。"
  echo ""
  echo "【方式 2】如果你使用的客户端支持侧栏「导入 Skill」按钮："
  echo "  打开 \"${BUNDLE_DIR}/侧栏导入/\"，依次导入其中的 4 个 .zip 文件即可（平时只用选“01_主入口_王老思年终述职大师”）。"
  echo "------------------------------------------------------------"
else
  echo ""
  echo "[FAIL] 环境准备失败，请检查上方报错信息（若提示平台不匹配，请改用对应系统版本离线包）。"
fi
if [ -t 0 ]; then
  read -r -p "按回车键退出..." _
fi
EOF
chmod +x "${DIST_DIR}/点我准备离线环境.command"

# Windows install.cmd（纯 ASCII + CRLF，DisableDelayedExpansion，祖先链 junction 检测，同卷事务回滚与保留未恢复备份）
cat > "${DIST_DIR}/install.cmd" <<'EOF'
@echo off
setlocal EnableExtensions DisableDelayedExpansion

REM Universal offline installer & runtime check (Windows, zero brand-dir guessing)
REM Usage:
REM   install.cmd --target "<Agent_skills_dir>"
REM   install.cmd --runtime-only

set "BUNDLE_DIR=%~dp0"
if "%BUNDLE_DIR:~-1%"=="\" set "BUNDLE_DIR=%BUNDLE_DIR:~0,-1%"
set "TARGET_DIR="
set "RUNTIME_ONLY=0"
set "WANT_PAUSE=0"
set "INST_RC=1"
set "INST_STG="
set "INST_BAK="
set "KEEP_BAK=0"
set "BACKED_SKILLS="
set "COPIED_SKILLS="

:parse_args
if "%~1"=="" goto :args_done
if /i "%~1"=="--help" goto :show_help
if /i "%~1"=="-h" goto :show_help
if /i "%~1"=="--pause" (
  set "WANT_PAUSE=1"
  shift
  goto :parse_args
)
if /i "%~1"=="--runtime-only" (
  set "RUNTIME_ONLY=1"
  shift
  goto :parse_args
)
if /i "%~1"=="--target" (
  if "%~2"=="" (
    echo [ERROR] --target requires a directory path. 1>&2
    goto :arg_err
  )
  set "TARGET_DIR=%~2"
  shift
  shift
  goto :parse_args
)
echo [ERROR] Unexpected argument: %~1 1>&2
goto :arg_err

:show_help
echo Usage:
echo   install.cmd --target "<Agent_skills_dir>"
echo   install.cmd --runtime-only
echo Double-click users: run Start_Offline_Setup.cmd
exit /b 0

:arg_err
echo Usage: install.cmd --target "<Agent_skills_dir>" OR install.cmd --runtime-only
echo Human users: double-click Start_Offline_Setup.cmd instead of install.cmd.
set "INST_RC=1"
goto :finish

:args_done
if "%RUNTIME_ONLY%"=="1" if defined TARGET_DIR (
  echo [ERROR] --runtime-only and --target cannot be combined. 1>&2
  set "INST_RC=1"
  goto :finish
)
if "%RUNTIME_ONLY%"=="0" if not defined TARGET_DIR (
  echo [ERROR] Missing target directory. Pass --target "<Agent_skills_dir>" or --runtime-only. 1>&2
  goto :arg_err
)

if "%RUNTIME_ONLY%"=="0" (
  call :check_self_target
  if errorlevel 1 (
    set "INST_RC=1"
    goto :finish
  )
)

if "%RUNTIME_ONLY%"=="1" goto :do_runtime_only

echo [1/3] Validate and install 4 skills to "%TARGET_DIR%"...
for %%S in (wanglaosi-yearend-master wanglaosi-yearend-organizer wanglaosi-yearend-writer wanglaosi-yearend-ppt) do (
  if exist "%TARGET_DIR%\%%S" (
    call :verify_own_skill "%TARGET_DIR%\%%S" "%%S"
    if errorlevel 1 (
      echo [ERROR] Foreign or mismatched skill directory already exists; aborting to avoid overwrite: "%TARGET_DIR%\%%S" 1>&2
      set "INST_RC=1"
      goto :finish
    )
  )
)

set "INST_STG=%TEMP%\yearend_inst_stg_%RANDOM%_%RANDOM%"
if exist "%INST_STG%" rmdir /s /q "%INST_STG%" >nul 2>&1
mkdir "%INST_STG%"
if errorlevel 1 (
  echo [ERROR] Failed to create staging dir. 1>&2
  set "INST_RC=1"
  goto :cleanup_stg
)

for %%S in (wanglaosi-yearend-master wanglaosi-yearend-organizer wanglaosi-yearend-writer wanglaosi-yearend-ppt) do (
  xcopy "%BUNDLE_DIR%\skills\%%S" "%INST_STG%\%%S\" /e /i /q /y >nul
  if errorlevel 1 (
    echo [ERROR] Failed staging copy of %%S. 1>&2
    set "INST_RC=1"
    goto :cleanup_stg
  )
)

call :verify_suite_root "%INST_STG%"
if errorlevel 1 (
  echo [ERROR] Bundled skill files are incomplete; aborting before touching target. 1>&2
  set "INST_RC=1"
  goto :cleanup_stg
)

if not exist "%TARGET_DIR%" (
  mkdir "%TARGET_DIR%"
  if errorlevel 1 (
    echo [ERROR] Failed to create target skills dir "%TARGET_DIR%". 1>&2
    set "INST_RC=1"
    goto :cleanup_stg
  )
)

set "INST_BAK=%TARGET_DIR%\.yearend_inst_bak_%RANDOM%_%RANDOM%"
if exist "%INST_BAK%" rmdir /s /q "%INST_BAK%" >nul 2>&1
mkdir "%INST_BAK%"
if errorlevel 1 (
  echo [ERROR] Failed to create same-volume backup dir in "%TARGET_DIR%". 1>&2
  set "INST_RC=1"
  goto :cleanup_stg
)

for %%S in (wanglaosi-yearend-master wanglaosi-yearend-organizer wanglaosi-yearend-writer wanglaosi-yearend-ppt) do (
  call :install_one_skill "%%S"
  if errorlevel 1 goto :rollback_install
)

call :verify_suite_root "%TARGET_DIR%"
if errorlevel 1 (
  echo [ERROR] Post-install verification failed; rolling back... 1>&2
  goto :rollback_install
)

rmdir /s /q "%INST_STG%" >nul 2>&1
rmdir /s /q "%INST_BAK%" >nul 2>&1
set "INST_BAK="
set "CHECK_RUNNER=%TARGET_DIR%\wanglaosi-yearend-organizer\scripts\run_py.cmd"
set "INST_MODE=installed"
goto :after_skill_step

:rollback_install
for %%S in (%COPIED_SKILLS%) do (
  if exist "%TARGET_DIR%\%%S" rmdir /s /q "%TARGET_DIR%\%%S" >nul 2>&1
)
for %%S in (%BACKED_SKILLS%) do call :restore_one_bak "%%S"
set "INST_RC=1"
goto :cleanup_stg

:restore_one_bak
set "_RB=%~1"
if not exist "%INST_BAK%\%_RB%" exit /b 0
if exist "%TARGET_DIR%\%_RB%" (
  set "KEEP_BAK=1"
  echo [ERROR] Rollback could not restore %_RB%; backup preserved at: "%INST_BAK%" 1>&2
  exit /b 1
)
move /y "%INST_BAK%\%_RB%" "%TARGET_DIR%\%_RB%" >nul 2>&1
if errorlevel 1 (
  set "KEEP_BAK=1"
  echo [ERROR] Rollback move failed for %_RB%; backup preserved at: "%INST_BAK%" 1>&2
  exit /b 1
)
exit /b 0

:do_runtime_only
echo [1/3] Runtime-only mode: caching offline Python without copying skills...
set "CHECK_RUNNER=%BUNDLE_DIR%\skills\wanglaosi-yearend-organizer\scripts\run_py.cmd"
set "INST_MODE=runtime_only"

:after_skill_step
echo [2/3] Cache offline runtime archive into "%USERPROFILE%\.yearend-master\offline_runtime\"...
if not exist "%USERPROFILE%\.yearend-master\offline_runtime" mkdir "%USERPROFILE%\.yearend-master\offline_runtime"
if exist "%BUNDLE_DIR%\offline_runtime\*" (
  xcopy "%BUNDLE_DIR%\offline_runtime\*" "%USERPROFILE%\.yearend-master\offline_runtime\" /y /q >nul
  if errorlevel 1 (
    echo [ERROR] Failed caching offline_runtime files. 1>&2
    set "INST_RC=1"
    goto :finish
  )
)

echo [3/3] Detect host Python ^(^>=3.8^) or verify offline runtime...
call "%CHECK_RUNNER%" --check-env
if errorlevel 1 (
  set "INST_RC=1"
  goto :finish
)
echo Result: mode=%INST_MODE% ^| main_entry=wanglaosi-yearend-master ^| skills_dir=%TARGET_DIR%
set "INST_RC=0"
goto :finish

:cleanup_stg
if defined INST_STG if exist "%INST_STG%" rmdir /s /q "%INST_STG%" >nul 2>&1
if "%KEEP_BAK%"=="0" if defined INST_BAK if exist "%INST_BAK%" rmdir /s /q "%INST_BAK%" >nul 2>&1
goto :finish

:check_self_target
set "NORM_TARGET="
set "NORM_SRC_SKILLS="
if exist "%TARGET_DIR%" (
  for %%A in ("%TARGET_DIR%\.") do set "NORM_TARGET=%%~fA"
) else (
  for %%A in ("%TARGET_DIR%") do set "NORM_TARGET=%%~fA"
)
for %%B in ("%BUNDLE_DIR%\skills\.") do set "NORM_SRC_SKILLS=%%~fB"
if "%NORM_TARGET:~-1%"=="\" set "NORM_TARGET=%NORM_TARGET:~0,-1%"
if "%NORM_SRC_SKILLS:~-1%"=="\" set "NORM_SRC_SKILLS=%NORM_SRC_SKILLS:~0,-1%"
if /i "%NORM_TARGET%"=="%NORM_SRC_SKILLS%" (
  echo [INFO] Target equals bundle skills dir; switching to --runtime-only check.
  set "RUNTIME_ONLY=1"
  exit /b 0
)
set "_PS_SAME="
where powershell >nul 2>&1
if not errorlevel 1 call :check_ps_reparse
if /i "%_PS_SAME%"=="SAME" (
  echo [INFO] Target final identity equals bundle skills dir; switching to --runtime-only check.
  set "RUNTIME_ONLY=1"
  exit /b 0
)
if /i "%_PS_SAME%"=="DIFF" exit /b 0
if exist "%TARGET_DIR%" (
  echo [ERROR] Unable to verify final canonical identity for existing target "%TARGET_DIR%"; refusing overwrite for safety. 1>&2
  exit /b 1
)
exit /b 0

:check_ps_reparse
for /f "usebackq delims=" %%R in (`powershell -NoProfile -Command "try { $cs='using System; using System.Text; using System.Runtime.InteropServices; public static class Kp { [DllImport(~kernel32.dll~, CharSet=CharSet.Unicode, SetLastError=true)] public static extern IntPtr CreateFileW(string p, uint acc, uint sh, IntPtr sa, uint cd, uint fl, IntPtr h); [DllImport(~kernel32.dll~, CharSet=CharSet.Unicode, SetLastError=true)] public static extern uint GetFinalPathNameByHandleW(IntPtr h, StringBuilder sb, uint sz, uint fl); [DllImport(~kernel32.dll~)] public static extern bool CloseHandle(IntPtr h); }'.Replace('~', [char]34); Add-Type -TypeDefinition $cs -ErrorAction Stop; function FinalId([string]$p) { $full=[IO.Path]::GetFullPath($p).TrimEnd('\'); $tail=@(); $cur=$full; while ($cur -and -not (Test-Path -LiteralPath $cur)) { $leaf=Split-Path $cur -Leaf; if (-not $leaf) { break }; $tail += $leaf; $cur=Split-Path $cur -Parent }; if (-not $cur -or -not (Test-Path -LiteralPath $cur)) { return $null }; $h=[Kp]::CreateFileW($cur, 0, 7, [IntPtr]::Zero, 3, 0x02000000, [IntPtr]::Zero); if ($h -eq [IntPtr]::Zero -or $h.ToInt64() -eq -1) { return $null }; try { $sb=New-Object System.Text.StringBuilder 4096; $n=[Kp]::GetFinalPathNameByHandleW($h, $sb, $sb.Capacity, 0); if ($n -eq 0 -or $n -ge $sb.Capacity) { return $null }; $res=$sb.ToString(); if ($res.StartsWith('\\?\UNC\')) { $res='\\' + $res.Substring(8) } elseif ($res.StartsWith('\\?\')) { $res=$res.Substring(4) } } finally { [void][Kp]::CloseHandle($h) }; for ($i=$tail.Length-1; $i -ge 0; $i--) { $res=Join-Path $res $tail[$i] }; return $res.TrimEnd('\') }; $a=FinalId $env:TARGET_DIR; $b=FinalId ($env:BUNDLE_DIR + '\skills'); if (-not $a -or -not $b) { 'ERR' } elseif ($a.Equals($b, 'OrdinalIgnoreCase')) { 'SAME' } else { 'DIFF' } } catch { 'ERR' }" 2^>nul`) do set "_PS_SAME=%%R"
exit /b 0

:verify_own_skill
set "_VS_DIR=%~1"
set "_VS_NAME=%~2"
set "_VS_MD=%_VS_DIR%\SKILL.md"
if not exist "%_VS_MD%" exit /b 1
if not exist "%_VS_DIR%\LICENSE" exit /b 1
set "_WANT_LIC=MIT"
set "_LIC_TXT=MIT License"
set "_DESC_TOK=wanglaosi-yearend-master"
if /i "%_VS_NAME%"=="wanglaosi-yearend-master" set "_DESC_TOK=wanglaosi-yearend-organizer"
if /i "%_VS_NAME%"=="wanglaosi-yearend-ppt" (
  set "_WANT_LIC=AGPL-3.0"
  set "_LIC_TXT=GNU AFFERO GENERAL PUBLIC LICENSE"
)
findstr /c:"%_LIC_TXT%" "%_VS_DIR%\LICENSE" >nul 2>&1
if errorlevel 1 exit /b 1
if /i "%_VS_NAME%"=="wanglaosi-yearend-master" if not exist "%_VS_DIR%\agents\openai.yaml" exit /b 1
if /i "%_VS_NAME%"=="wanglaosi-yearend-organizer" if not exist "%_VS_DIR%\scripts\scan_and_extract.py" exit /b 1
if /i "%_VS_NAME%"=="wanglaosi-yearend-writer" if not exist "%_VS_DIR%\scripts\writer_guard.py" exit /b 1
if /i "%_VS_NAME%"=="wanglaosi-yearend-ppt" (
  if not exist "%_VS_DIR%\scripts\ppt_guard.py" exit /b 1
  if not exist "%_VS_DIR%\THIRD_PARTY_LICENSES.md" exit /b 1
)
where powershell >nul 2>&1
if not errorlevel 1 (
  powershell -NoProfile -Command "try { $lines=[IO.File]::ReadAllLines($env:_VS_MD,[Text.Encoding]::UTF8); if ($lines.Length -lt 3 -or $lines[0].Trim() -ne '---') { exit 1 }; $cnt=@{}; $vals=@{}; $descRaw=''; $bad=$false; $end=$false; $wls=[string][char]0x738B+[char]0x8001+[char]0x601D; for ($i=1; $i -lt $lines.Length; $i++) { $l=$lines[$i]; if ($l.Trim() -eq '---') { $end=$true; break }; if ($l.Trim().Length -eq 0) { continue }; if ($l -match '[\[\]{}#\\\x22\x27|>&*\x21%@`]' -or $l -cnotmatch '^(name|description|license):\s+\S.*$') { $bad=$true; break }; $idx=$l.IndexOf(':'); $rk=$l.Substring(0,$idx); $cnt[$rk]=([int]$cnt[$rk])+1; if ($cnt[$rk] -gt 1) { $bad=$true; break }; $rv=$l.Substring($idx+1).Trim(); if ($rv.Contains(':') -or $rv -match '^[-?,]') { $bad=$true; break }; $vals[$rk]=$rv; if ($rk -eq 'description') { $descRaw=$rv } }; if (-not $bad -and $end -and $cnt['name'] -eq 1 -and $cnt['description'] -eq 1 -and $cnt['license'] -eq 1 -and ($vals['name'] -ceq $env:_VS_NAME) -and ($vals['license'] -ceq $env:_WANT_LIC) -and ($descRaw.Contains($wls) -or $descRaw.Contains('wanglaosi-yearend-master'))) { exit 0 } else { exit 1 } } catch { exit 1 }" >nul 2>&1
  if errorlevel 1 exit /b 1
  exit /b 0
)
call :fallback_verify_fm "%_VS_MD%" "%_VS_NAME%" "%_WANT_LIC%" "%_DESC_TOK%"
exit /b %ERRORLEVEL%

:fallback_verify_fm
set "_FMD=%~1"
set "_FNM=%~2"
set "_FLC=%~3"
set "_FDK=%~4"
set /a "_LN=0"
set "_ST=0"
set "_BAD=0"
set /a "_CN=0"
set /a "_CD=0"
set /a "_CL=0"
set "_OKN=0"
set "_OKD=0"
set "_OKL=0"
for /f "usebackq delims=" %%L in ("%_FMD%") do call :fm_step "%%~L"
if "%_BAD%"=="0" if "%_ST%"=="2" if "%_CN%"=="1" if "%_CD%"=="1" if "%_CL%"=="1" if "%_OKN%"=="1" if "%_OKD%"=="1" if "%_OKL%"=="1" exit /b 0
exit /b 1

:fm_step
set /a "_LN+=1"
if "%_ST%"=="2" exit /b 0
if "%_ST%"=="-1" exit /b 0
set "_LINE=%~1"
if "%_LN%"=="1" (
  if "%_LINE%"=="---" (set "_ST=1") else (set "_ST=-1")
  exit /b 0
)
if "%_LINE%"=="---" (
  set "_ST=2"
  exit /b 0
)
if not "%_LINE:"=%"=="%_LINE%" (
  set "_BAD=1"
  exit /b 0
)
if not "%_LINE:#=%"=="%_LINE%" (
  set "_BAD=1"
  exit /b 0
)
if not "%_LINE:\=%"=="%_LINE%" (
  set "_BAD=1"
  exit /b 0
)
if not "%_LINE:[=%"=="%_LINE%" (
  set "_BAD=1"
  exit /b 0
)
if not "%_LINE:]=%"=="%_LINE%" (
  set "_BAD=1"
  exit /b 0
)
if not "%_LINE:{=%"=="%_LINE%" (
  set "_BAD=1"
  exit /b 0
)
if not "%_LINE:}=%"=="%_LINE%" (
  set "_BAD=1"
  exit /b 0
)
if not "%_LINE:'=%"=="%_LINE%" (
  set "_BAD=1"
  exit /b 0
)
if "%_LINE:~0,6%"=="name: " (
  set /a "_CN+=1"
  for /f "tokens=* delims= " %%W in ("%_LINE:~6%") do set "_VAL=%%W"
  if not defined _VAL (set "_BAD=1") else (
    if not "%_VAL::=%"=="%_VAL%" set "_BAD=1"
    if "%_VAL:~0,1%"=="-" set "_BAD=1"
    if "%_VAL:~0,1%"=="?" set "_BAD=1"
    if "%_VAL:~0,1%"=="," set "_BAD=1"
    if "%_VAL%"=="%_FNM%" set "_OKN=1"
  )
  exit /b 0
)
if "%_LINE:~0,9%"=="license: " (
  set /a "_CL+=1"
  for /f "tokens=* delims= " %%W in ("%_LINE:~9%") do set "_VAL=%%W"
  if not defined _VAL (set "_BAD=1") else (
    if not "%_VAL::=%"=="%_VAL%" set "_BAD=1"
    if "%_VAL:~0,1%"=="-" set "_BAD=1"
    if "%_VAL:~0,1%"=="?" set "_BAD=1"
    if "%_VAL:~0,1%"=="," set "_BAD=1"
    if "%_VAL%"=="%_FLC%" set "_OKL=1"
  )
  exit /b 0
)
if "%_LINE:~0,13%"=="description: " (
  set /a "_CD+=1"
  for /f "tokens=* delims= " %%W in ("%_LINE:~13%") do set "_DVAL=%%W"
  if not defined _DVAL (set "_BAD=1") else (
    if not "%_DVAL::=%"=="%_DVAL%" set "_BAD=1"
    if "%_DVAL:~0,1%"=="-" set "_BAD=1"
    if "%_DVAL:~0,1%"=="?" set "_BAD=1"
    if "%_DVAL:~0,1%"=="," set "_BAD=1"
    echo "%_DVAL%"| findstr /c:"%_FDK%" >nul 2>&1
    if not errorlevel 1 set "_OKD=1"
  )
  exit /b 0
)
set "_BAD=1"
exit /b 0

:verify_suite_root
set "_SR=%~1"
for %%S in (wanglaosi-yearend-master wanglaosi-yearend-organizer wanglaosi-yearend-writer wanglaosi-yearend-ppt) do (
  if not exist "%_SR%\%%S\SKILL.md" exit /b 1
  if not exist "%_SR%\%%S\LICENSE" exit /b 1
)
if not exist "%_SR%\wanglaosi-yearend-master\agents\openai.yaml" exit /b 1
for %%F in (run_py.sh run_py.cmd scan_and_extract.py fact_store.py table_audit.py workspace_guard.py) do (
  if not exist "%_SR%\wanglaosi-yearend-organizer\scripts\%%F" exit /b 1
)
for %%F in (run_py.sh run_py.cmd writer_guard.py docx_template_engine.py export_formats.py word_editorial.py ooxml_common.py workspace_guard.py) do (
  if not exist "%_SR%\wanglaosi-yearend-writer\scripts\%%F" exit /b 1
)
if not exist "%_SR%\wanglaosi-yearend-ppt\THIRD_PARTY_LICENSES.md" exit /b 1
for %%F in (run_py.sh run_py.cmd ppt_guard.py ppt_builder.py ppt_template_engine.py ooxml_common.py workspace_guard.py) do (
  if not exist "%_SR%\wanglaosi-yearend-ppt\scripts\%%F" exit /b 1
)
exit /b 0

:install_one_skill
set "_SK=%~1"
if exist "%TARGET_DIR%\%_SK%" (
  move /y "%TARGET_DIR%\%_SK%" "%INST_BAK%\%_SK%" >nul 2>&1
  if errorlevel 1 (
    echo [ERROR] Failed backing up existing "%TARGET_DIR%\%_SK%". 1>&2
    exit /b 1
  )
  set "BACKED_SKILLS=%BACKED_SKILLS% %_SK%"
)
xcopy "%INST_STG%\%_SK%" "%TARGET_DIR%\%_SK%\" /e /i /q /y >nul
if errorlevel 1 (
  if exist "%TARGET_DIR%\%_SK%" rmdir /s /q "%TARGET_DIR%\%_SK%" >nul 2>&1
  echo [ERROR] Failed copying %_SK% to "%TARGET_DIR%". 1>&2
  exit /b 1
)
set "COPIED_SKILLS=%COPIED_SKILLS% %_SK%"
exit /b 0

:finish
if "%WANT_PAUSE%"=="1" pause
exit /b %INST_RC%
EOF

# Windows 人工双击引导入口（纯 ASCII + CRLF，DisableDelayedExpansion）
cat > "${DIST_DIR}/Start_Offline_Setup.cmd" <<'EOF'
@echo off
setlocal EnableExtensions DisableDelayedExpansion
set "BUNDLE_DIR=%~dp0"
if "%BUNDLE_DIR:~-1%"=="\" set "BUNDLE_DIR=%BUNDLE_DIR:~0,-1%"

echo ============================================================
echo   Wanglaosi Yearend Master - Offline Python Environment Setup
echo ============================================================
call "%BUNDLE_DIR%\install.cmd" --runtime-only
if errorlevel 1 (
  echo.
  echo [FAIL] Offline setup failed. If platform mismatches, download the matching OS zip.
  pause
  exit /b 1
)
echo.
echo ------------------------------------------------------------
echo Ready! Choose either method to start:
echo.
echo [Option A - Drag/Paste into ANY AI Agent Chat]
echo   Read "%BUNDLE_DIR%\AGENT_INSTALL.md" and use wanglaosi-yearend-master.
echo.
echo [Option B - Sidebar Zip Import]
echo   Import the 4 single-skill .zip files inside the sidebar import folder.
echo   Main entry: 01_...zip (wanglaosi-yearend-master)
echo ------------------------------------------------------------
pause
exit /b 0
EOF

python3 -B - "${DIST_DIR}/install.cmd" "${DIST_DIR}/Start_Offline_Setup.cmd" <<'PY'
import sys
from pathlib import Path
for arg in sys.argv[1:]:
    p = Path(arg)
    p.write_bytes(p.read_text(encoding="utf-8").replace("\r\n", "\n").replace("\n", "\r\n").encode("ascii"))
PY

# 写入给任意 AI Agent 看的无预设精准安装指南
cat > "${DIST_DIR}/AGENT_INSTALL.md" <<'EOF'
# AI Agent 自动安装与通用运行指引

当你（任意 AI 助手 / Agent）从用户这里收到本离线包或解压后的文件夹 `<BUNDLE_DIR>` 时，**绝不要让用户自己敲命令或猜路径，也绝不要硬猜其他不相干软件的品牌目录**：

1. **先确认当前平台与离线包是否匹配**：
   - `offline_runtime/` 仅自带与本包名称一致系统的离线 Python。若遇到跨系统拿错包（如 Windows 机拿到 macOS 包），直接提示用户换对应系统离线包并停止。
2. **定位“你当前自己真正读取的”可写技能目录（不猜别家软件）**：
   - 仅从你当前客户端自己的系统上下文、已加载 Skill 路径（排除插件只读缓存/临时解压目录/系统内置只读目录）或用户明确指定的路径确认目标 `<AGENT_SKILLS_DIR>`。
   - **情况 A（能确认当前客户端的可写技能目录）**：静默执行安装全部 4 个 Skill（`wanglaosi-yearend-master` 主控 + 3 个子技能）：
     - macOS / Linux：`bash "<BUNDLE_DIR>/install.sh" --target "<AGENT_SKILLS_DIR>"`
     - Windows：`call "<BUNDLE_DIR>\install.cmd" --target "<AGENT_SKILLS_DIR>"`（勿传 `--pause`）
   - **情况 B（当前客户端只能侧栏导入，或无本地可写技能目录，或沙箱仅限当前工作区）**：
     - 不要把 Skill 乱塞进 `~/.claude/skills` 冒充完成；
     - 改为运行 `--runtime-only` 准备离线 Python，并**直接就地读取 `<BUNDLE_DIR>/skills/wanglaosi-yearend-master/SKILL.md`** 开始按流程工作（提醒用户保留该解压文件夹；若你的客户端需要通过侧栏按钮导入，可引导用户从 `<BUNDLE_DIR>/侧栏导入/` 导入那 4 个单 Skill `.zip`）。
3. **如实报告安装回执与停顿规则**：
   - 完成后分别写清三件事：**1) Skill 文件实际落在了哪个路径（或就地运行）**、**2) Python 解释器与 `pypdf`/`xlrd` 检测状态**、**3) 当前新开/当前会话能否直接调用主入口 `wanglaosi-yearend-master`**。
   - 如果用户本次只说了“帮我安装”，报完上述回执即收尾；仅当用户同时给出了文档资料或写作任务时，才从主入口 `wanglaosi-yearend-master` 接着执行。
EOF

cat > "${DIST_DIR}/使用说明_离线免安装.md" <<EOF
# 王老思年终述职大师 · 离线使用说明（${PLAT_LABEL}）

本目录包含 **1 个流程总控主 Skill（\`wanglaosi-yearend-master\`）+ 3 个独立子 Skill**，以及适配 **${PLAT_LABEL}** 的零联网离线 Python 运行时（\`offline_runtime/${ARC_NAME}\`）。

> **以后怎么用？永远只认准这 1 个主入口**：**\`wanglaosi-yearend-master\`（王老思年终述职大师）**。
> 无论是全套整理出 Word + PPT，还是只想单整理台账、单写总结、单做 PPT，都统一找主入口自动接力。

---

## 三种小白上手方式（任选其一，不用提前装 Python）

### 方式 1：直接发给任意本地 Agent（推荐，零操作）
把外层压缩包或整个解压文件夹拖给当前使用的本地 AI（Claude Code / Codex / Antigravity / WorkBuddy / 豆包工作或任何小众 Agent），跟它说：
> **“请先看里面的 \`AGENT_INSTALL.md\`，帮我把年终述职大师装到你自己的技能目录里并测一下离线环境。”**

### 方式 2：客户端侧栏按钮「导入 Skill」
有些桌面客户端（如 WorkBuddy、豆包工作等）侧栏导入框只认“顶层直接是 \`SKILL.md\` 的单个压缩包”：
1. 先解压本大包；
2. 打开同目录下的 **\`侧栏导入/\`** 文件夹，把里面的 4 个单 Skill 压缩包导入侧栏：
   - \`01_主入口_王老思年终述职大师.zip\`（必导，日常唯一入口）
   - \`02_整理建库_wanglaosi-yearend-organizer.zip\`
   - \`03_写稿导出Word_wanglaosi-yearend-writer.zip\`
   - \`04_制作PPT_wanglaosi-yearend-ppt.zip\`
3. 如果电脑还没装 Python，再顺手双击一下包里的 **\`点我准备离线环境.command\`**（Mac）或 **\`Start_Offline_Setup.cmd\`**（Windows）把离线 Python 备好。

### 方式 3：电脑完全没装 Python、想先把环境备好再开聊
- **Mac**：双击 \`点我准备离线环境.command\`；
- **Windows**：双击 \`Start_Offline_Setup.cmd\`。
窗口提示就绪后，复制窗口里生成的现成提示词发给任意 AI 软件即可。
EOF

echo "[5/5] 离线校验..."
if [ "${TARGET_PLAT}" = "macos-arm64" ] && [ "$(uname -s):$(uname -m)" = "Darwin:arm64" ]; then
  RT_TEST_HOME="$(mktemp -d "${TMPDIR:-/tmp}/yearend_rt_test_XXXXXX")"
  YEAREND_FORCE_BUNDLED=1 YEAREND_RUNTIME_HOME="${RT_TEST_HOME}" \
    bash "${DIST_DIR}/skills/wanglaosi-yearend-organizer/scripts/run_py.sh" --check-env
  rm -rf "${RT_TEST_HOME}"
fi
du -sh "${DIST_DIR}"
echo "完成：已生成 ${PLAT_LABEL} 离线包 -> ${DIST_DIR}"
