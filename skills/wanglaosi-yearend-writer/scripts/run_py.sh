#!/usr/bin/env bash
set -euo pipefail

export PYTHONUTF8=1
export PYTHONIOENCODING=utf-8

# 跨平台自适应 Python 运行器（macOS / Linux）：
# 1) 优先复用本机已安装的可用 Python 3.8+（版本高者优先；绝不触碰 macOS 无 CLT 的 /usr/bin/python3 弹窗占位符）；
# 2) 若只有 3.8/3.9 且缺少 PDF 支持，优先尝试随包离线运行时，若无离线包再回落兼容使用本机 3.8/3.9；
# 3) 若本机无可用 Python，则从随包 offline_runtime/ 零联网自动解压离线运行时后再运行。

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
SKILL_DIR="$(cd "${SCRIPT_DIR}/.." && pwd)"
RUNTIME_HOME="${YEAREND_RUNTIME_HOME:-${HOME}/.yearend-master/runtime}"

_probe_py() {
  local py="$1"
  [ -n "${py}" ] || return 1
  if [ ! -x "${py}" ] && ! command -v "${py}" >/dev/null 2>&1; then
    return 1
  fi
  if [ "${OS_NAME}" = "Darwin" ] && [ "${py}" = "/usr/bin/python3" ]; then
    xcode-select -p >/dev/null 2>&1 || return 1
  fi
  "${py}" -B -c '
import sys, json, zipfile, xml.etree.ElementTree
assert sys.version_info >= (3, 8)
has_pypdf = 0
try:
    import pypdf  # noqa
    has_pypdf = 1
except Exception:
    pass
print("%d.%d.%d|%d|%d" % (sys.version_info[0], sys.version_info[1], sys.version_info[2], sys.version_info[1], has_pypdf))
' 2>/dev/null || return 1
}

_platform_tag() {
  local arch
  arch="$(uname -m)"
  case "${OS_NAME}:${arch}" in
    Darwin:arm64|Darwin:aarch64) echo "macos-arm64" ;;
    Darwin:x86_64)               echo "macos-x86_64" ;;
    Linux:x86_64|Linux:amd64)    echo "linux-x86_64" ;;
    Linux:aarch64|Linux:arm64)   echo "linux-aarch64" ;;
    *)                           echo "${OS_NAME}-${arch}" ;;
  esac
}

_find_runtime_python() {
  local root="$1"
  local cand
  for cand in "${root}/bin/python3" "${root}/bin/python" "${root}/install/bin/python3"; do
    if [ -x "${cand}" ]; then
      echo "${cand}"
      return 0
    fi
  done
  local found
  found="$(find "${root}" -maxdepth 4 \( -type f -o -type l \) \( -name "python3" -o -name "python" \) 2>/dev/null | head -n 1 || true)"
  if [ -n "${found}" ] && [ -x "${found}" ]; then
    echo "${found}"
    return 0
  fi
  return 1
}

_install_from_offline_dir() {
  local odir="$1"
  [ -d "${odir}" ] || return 1
  local archive=""
  local ptag
  ptag="$(_platform_tag)"

  # Prefer archive matching current OS+arch, then fallback to generic tarballs inside offline_runtime
  for pat in "*${ptag}*.tar.gz" "*${ptag}*.tgz" "*${ptag}*.tar.xz" "*.tar.gz" "*.tgz" "*.tar.xz"; do
    archive="$(ls -1 "${odir}"/${pat} 2>/dev/null | head -n 1 || true)"
    [ -n "${archive}" ] && break
  done
  [ -n "${archive}" ] && [ -f "${archive}" ] || return 1

  local parent_rt
  parent_rt="$(dirname "${RUNTIME_HOME}")"
  mkdir -p "${parent_rt}"
  local stg="${parent_rt}/.rt_staging_$$"
  rm -rf "${stg}"
  mkdir -p "${stg}"
  if ! tar -xf "${archive}" -C "${stg}" 2>/dev/null; then
    rm -rf "${stg}"
    return 1
  fi
  if [ "${OS_NAME}" = "Darwin" ] && command -v xattr >/dev/null 2>&1; then
    xattr -dr com.apple.quarantine "${stg}" 2>/dev/null || true
  fi

  local py_in_stg=""
  py_in_stg="$(_find_runtime_python "${stg}" || true)"
  if [ -z "${py_in_stg}" ]; then
    rm -rf "${stg}"
    return 1
  fi
  # Normalize extracted root so <RUNTIME_HOME>/bin/python3 always works cleanly
  local prefix_dir
  prefix_dir="$(cd "$(dirname "${py_in_stg}")/.." && pwd)"
  rm -rf "${RUNTIME_HOME}"
  mv "${prefix_dir}" "${RUNTIME_HOME}"
  rm -rf "${stg}"
  local final_py="${RUNTIME_HOME}/bin/python3"
  _probe_py "${final_py}" >/dev/null 2>&1 || return 1
  echo "${final_py}"
}

OS_NAME="$(uname -s)"
CHOSEN_PY=""
PY_SOURCE=""

# 1. Explicit override via YEAREND_PYTHON
if [ -n "${YEAREND_PYTHON:-}" ]; then
  if _probe_py "${YEAREND_PYTHON}" >/dev/null; then
    CHOSEN_PY="${YEAREND_PYTHON}"
    PY_SOURCE="override"
  fi
fi

# 2. Reuse existing host Python (>= 3.8; prefer >= 3.10 or working PDF support)
BEST_COMPAT_PATH=""
BEST_COMPAT_MINOR=-1
if [ -z "${CHOSEN_PY}" ] && [ "${YEAREND_FORCE_BUNDLED:-0}" != "1" ]; then
  best_full_minor=-1
  best_full_path=""
  host_candidates=(
    "$(command -v python3 2>/dev/null || true)"
    "$(command -v python 2>/dev/null || true)"
    "/opt/homebrew/bin/python3"
    "/opt/homebrew/bin/python3.13"
    "/opt/homebrew/bin/python3.12"
    "/opt/homebrew/bin/python3.11"
    "/opt/homebrew/bin/python3.10"
    "/opt/homebrew/bin/python3.9"
    "/opt/homebrew/bin/python3.8"
    "/usr/local/bin/python3"
    "${HOME}/.local/bin/python3"
    "${HOME}/.pyenv/shims/python3"
    "/usr/bin/python3"
  )
  seen_real="|"
  for c in "${host_candidates[@]}"; do
    [ -n "${c}" ] || continue
    # Do not treat previously bundled runtime inside RUNTIME_HOME as host if evaluating bundled next
    case "${c}" in
      "${RUNTIME_HOME}"*) continue ;;
    esac
    info="$(_probe_py "${c}" || true)"
    [ -n "${info}" ] || continue
    IFS='|' read -r _ver minor has_pypdf <<EOF
${info}
EOF
    real_c="$("${c}" -B -c 'import sys; print(sys.executable)' 2>/dev/null || echo "${c}")"
    case "${seen_real}" in
      *"|${real_c}|"*) continue ;;
    esac
    seen_real="${seen_real}${real_c}|"
    if [ "${minor}" -gt "${BEST_COMPAT_MINOR}" ]; then
      BEST_COMPAT_MINOR="${minor}"
      BEST_COMPAT_PATH="${real_c}"
    fi
    if [ "${minor}" -ge 10 ] || [ "${has_pypdf:-0}" = "1" ] || [ "${OS_NAME}" = "Darwin" ]; then
      if [ "${minor}" -gt "${best_full_minor}" ]; then
        best_full_minor="${minor}"
        best_full_path="${real_c}"
      fi
    fi
  done
  if [ -n "${best_full_path}" ]; then
    CHOSEN_PY="${best_full_path}"
    PY_SOURCE="host"
  fi
fi

# 3. Pre-installed bundled/offline runtime
if [ -z "${CHOSEN_PY}" ]; then
  for rt_dir in "${SKILL_DIR}/runtime" "${SKILL_DIR}/../runtime" "${SKILL_DIR}/../../runtime" "${RUNTIME_HOME}"; do
    [ -d "${rt_dir}" ] || continue
    rt_py="$(_find_runtime_python "${rt_dir}" || true)"
    if [ -n "${rt_py}" ] && _probe_py "${rt_py}" >/dev/null; then
      CHOSEN_PY="${rt_py}"
      PY_SOURCE="bundled_cached"
      break
    fi
  done
fi

# 4. Zero-network offline auto-install from bundled offline_runtime/
if [ -z "${CHOSEN_PY}" ]; then
  for odir in "${YEAREND_OFFLINE_RUNTIME_DIR:-}" "${SKILL_DIR}/offline_runtime" "${SKILL_DIR}/../offline_runtime" "${SKILL_DIR}/../../offline_runtime" "$(dirname "${RUNTIME_HOME}")/offline_runtime" "${HOME}/.yearend-master/offline_runtime"; do
    [ -n "${odir}" ] && [ -d "${odir}" ] || continue
    inst_py="$(_install_from_offline_dir "${odir}" || true)"
    if [ -n "${inst_py}" ]; then
      CHOSEN_PY="${inst_py}"
      PY_SOURCE="offline_installed"
      break
    fi
  done
fi

# 5. Fallback to host Python 3.8/3.9 (without pypdf) if no offline runtime archive is present
if [ -z "${CHOSEN_PY}" ] && [ -n "${BEST_COMPAT_PATH}" ]; then
  CHOSEN_PY="${BEST_COMPAT_PATH}"
  PY_SOURCE="host_compat"
fi

if [ -z "${CHOSEN_PY}" ]; then
  echo "[ERROR] 未在本机检测到可用 Python (>= 3.8)，也未在 offline_runtime/ 找到适配当前设备 ($(_platform_tag)) 的离线运行时。" >&2
  exit 1
fi

if [ "${1:-}" = "--check-env" ]; then
  exec "${CHOSEN_PY}" -B - "${PY_SOURCE}" "${SKILL_DIR}" <<'PY'
import json, platform, sys
from pathlib import Path
src = sys.argv[1]
skill_dir = Path(sys.argv[2])
vendor_dir = skill_dir / "scripts" / "vendor"
if vendor_dir.is_dir():
    sys.path.insert(0, str(vendor_dir))
else:
    org_v = skill_dir.parent / "wanglaosi-yearend-organizer" / "scripts" / "vendor"
    if org_v.is_dir():
        sys.path.insert(0, str(org_v))
xlrd_ok = False
pypdf_ok = False
try:
    import xlrd  # noqa
    xlrd_ok = True
except Exception:
    pass
if sys.version_info >= (3, 10):
    try:
        import pypdf  # noqa
        pypdf_ok = True
    except Exception:
        pass
print(json.dumps({
    "ok": True,
    "source": src,
    "python": sys.executable,
    "version": platform.python_version(),
    "platform": f"{platform.system().lower()}-{platform.machine().lower()}",
    "pypdf_supported": pypdf_ok,
    "xlrd_supported": xlrd_ok,
}, ensure_ascii=False, indent=2))
PY
fi

exec "${CHOSEN_PY}" -B "$@"
