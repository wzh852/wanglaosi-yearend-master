#!/usr/bin/env bash
set -euo pipefail

export PYTHONUTF8=1
export PYTHONIOENCODING=utf-8

# 跨平台自适应 Python 运行器（macOS / Linux）：
# 1) 优先复用本机已安装的可用 Python 3.8+（版本高者优先；绝不触碰 macOS 无 CLT 的 /usr/bin/python3 弹窗占位符）；
# 2) 若只有 3.8/3.9 且缺少 PDF 支持，优先尝试随包离线运行时，若无离线包再回落兼容使用本机 3.8/3.9；
# 3) 若本机无可用 Python，仅解压匹配当前系统与架构的 offline_runtime/ 归档并先验证再原子替换。

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
SKILL_DIR="$(cd "${SCRIPT_DIR}/.." && pwd)"
RUNTIME_HOME="${YEAREND_RUNTIME_HOME:-${HOME}/.yearend-master/runtime}"
RUNTIME_HOME="${RUNTIME_HOME%/}"
WRONG_PLAT_ARCHIVE=""

_run_with_timeout() {
  local secs="$1"
  local out_file="$2"
  shift 2
  local rc=0
  "$@" >"${out_file}" 2>/dev/null </dev/null &
  local pid=$!
  (
    local i=0
    local max=$((secs * 10))
    while [ "${i}" -lt "${max}" ]; do
      kill -0 "${pid}" 2>/dev/null || exit 0
      sleep 0.1
      i=$((i + 1))
    done
    kill -KILL "${pid}" 2>/dev/null || true
  ) >/dev/null 2>&1 </dev/null &
  local wpid=$!
  wait "${pid}" 2>/dev/null || rc=$?
  kill "${wpid}" 2>/dev/null || true
  wait "${wpid}" 2>/dev/null || true
  return "${rc}"
}

_probe_py() {
  local py="$1"
  [ -n "${py}" ] || return 1
  if [ ! -x "${py}" ] && ! command -v "${py}" >/dev/null 2>&1; then
    return 1
  fi
  if [ "${OS_NAME}" = "Darwin" ] && [ "${py}" = "/usr/bin/python3" ]; then
    xcode-select -p >/dev/null 2>&1 || return 1
  fi
  local probe_src='
import sys, json, zipfile, xml.etree.ElementTree
assert sys.version_info >= (3, 8)
has_pypdf = 0
try:
    import pypdf  # noqa
    has_pypdf = 1
except Exception:
    pass
print("%d.%d.%d|%d|%d" % (sys.version_info[0], sys.version_info[1], sys.version_info[2], sys.version_info[1], has_pypdf))
'
  local tmp_out=""
  tmp_out="$(mktemp "${TMPDIR:-/tmp}/yearend_probe_XXXXXX")" || return 1
  local rc=0
  _run_with_timeout 15 "${tmp_out}" "${py}" -B -c "${probe_src}" || rc=$?
  if [ "${rc}" -eq 0 ]; then
    cat "${tmp_out}" 2>/dev/null || rc=1
  fi
  rm -f "${tmp_out}"
  return "${rc}"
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

_recover_bak_runtime() {
  local parent_rt="$1"
  [ ! -L "${RUNTIME_HOME}" ] || return 1
  local bd=""
  local bpy=""
  local recover_py='
import fcntl, os, shutil, subprocess, sys, time, uuid
from pathlib import Path

lock_p, parent_s, rt_s = sys.argv[1], sys.argv[2], sys.argv[3]
rt_hex = os.fsencode(rt_s).hex()

def _probe_py_dir(dir_s: str) -> bool:
    for rel in (("bin", "python3"), ("bin", "python"), ("install", "bin", "python3")):
        c = os.path.join(dir_s, *rel)
        if os.path.exists(c) and os.access(c, os.X_OK):
            try:
                return subprocess.run(
                    [c, "-B", "-c", "import sys,json,zipfile,xml.etree.ElementTree; assert sys.version_info>=(3,8)"],
                    stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=15,
                ).returncode == 0
            except (OSError, subprocess.SubprocessError):
                return False
    return False

rt_uv_hexes = {os.fsencode(p).hex() for p in (rt_s, os.path.normpath(rt_s), os.path.realpath(rt_s)) if p}

def is_own_unverified(dir_p: str) -> bool:
    uv = os.path.join(dir_p, ".rt_unverified")
    if os.path.islink(uv) or not os.path.isfile(uv):
        return False
    try:
        return Path(uv).read_text(encoding="ascii") in rt_uv_hexes
    except (OSError, UnicodeDecodeError):
        return False

def unique_sibling(prefix: str) -> str:
    while True:
        cand = os.path.join(parent_s, f"{prefix}{os.getpid()}_{uuid.uuid4().hex[:8]}")
        if not os.path.lexists(cand):
            return cand

def write_safe_marker(dir_p: str, fname: str, data_b: bytes):
    mp = os.path.join(dir_p, fname)
    prev = None
    if os.path.lexists(mp):
        if os.path.islink(mp) or not os.path.isfile(mp):
            raise OSError(f"Refusing unsafe marker target: {mp}")
        with open(mp, "rb") as rf:
            prev = rf.read()
    tmp_mp = os.path.join(dir_p, f".{fname}.tmp_{os.getpid()}_{uuid.uuid4().hex[:8]}")
    flags = os.O_WRONLY | os.O_CREAT | os.O_EXCL | getattr(os, "O_NOFOLLOW", 0) | getattr(os, "O_BINARY", 0)
    try:
        mfd = os.open(tmp_mp, flags, 0o644)
        try:
            view = memoryview(data_b)
            while view:
                written = os.write(mfd, view)
                if written <= 0:
                    raise OSError("short write")
                view = view[written:]
        finally:
            os.close(mfd)
        if os.path.lexists(mp) and (os.path.islink(mp) or not os.path.isfile(mp)):
            raise OSError(f"Refusing unsafe marker target: {mp}")
        os.replace(tmp_mp, mp)
    except BaseException:
        try:
            if os.path.lexists(tmp_mp):
                os.remove(tmp_mp)
        except OSError:
            pass
        raise
    return prev

def restore_marker_file(dir_p: str, fname: str, prev) -> None:
    try:
        if prev is not None:
            write_safe_marker(dir_p, fname, prev)
        else:
            mp = os.path.join(dir_p, fname)
            if os.path.lexists(mp) and not os.path.islink(mp):
                os.remove(mp)
    except OSError:
        pass

def finalize_restored_markers(dir_p: str) -> None:
    prev_p = os.path.join(dir_p, ".rt_prev_target_home")
    mk_p = os.path.join(dir_p, ".target_home")
    if os.path.lexists(prev_p) and not os.path.islink(prev_p) and os.path.isfile(prev_p):
        if not (os.path.lexists(mk_p) and (os.path.islink(mk_p) or not os.path.isfile(mk_p))):
            try:
                os.replace(prev_p, mk_p)
            except OSError:
                pass
    elif os.path.lexists(mk_p) and not os.path.islink(mk_p):
        try:
            os.remove(mk_p)
        except OSError:
            pass

os.makedirs(parent_s, exist_ok=True)
fd = os.open(lock_p, os.O_CREAT | os.O_RDWR, 0o644)
try:
    locked = False
    for _ in range(450):
        try:
            fcntl.flock(fd, fcntl.LOCK_EX | fcntl.LOCK_NB)
            locked = True
            break
        except BlockingIOError:
            time.sleep(0.2)
    if not locked:
        sys.exit(1)
    if os.path.islink(rt_s):
        sys.exit(1)
    unverified_rt = os.path.isdir(rt_s) and is_own_unverified(rt_s)
    if os.path.lexists(rt_s) and not unverified_rt:
        sys.exit(1)
    parent = Path(parent_s)
    for cand in sorted(parent.glob(".rt_bak_*")):
        if cand.is_symlink() or not cand.is_dir():
            continue
        mark = cand / ".target_home"
        if mark.is_symlink() or not mark.is_file():
            continue
        try:
            if mark.read_text(encoding="ascii") != rt_hex:
                continue
        except (OSError, UnicodeDecodeError):
            continue
        py_cands = [cand / "bin" / "python3", cand / "bin" / "python", cand / "install" / "bin" / "python3"]
        py_exe = next((str(p) for p in py_cands if p.exists() and os.access(str(p), os.X_OK)), "")
        if not py_exe:
            continue
        try:
            pr = subprocess.run(
                [py_exe, "-B", "-c", "import sys,json,zipfile,xml.etree.ElementTree; assert sys.version_info>=(3,8)"],
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=15,
            )
            ok = (pr.returncode == 0)
        except (OSError, subprocess.SubprocessError):
            ok = False
        if not ok:
            continue
        try:
            rec_prev_uv = write_safe_marker(str(cand), ".rt_unverified", os.fsencode(os.path.realpath(rt_s)).hex().encode("ascii"))
        except OSError:
            continue
        dead_rec = ""
        if unverified_rt and os.path.lexists(rt_s):
            dead_rec = unique_sibling(".rt_dead_")
            try:
                os.rename(rt_s, dead_rec)
            except OSError:
                restore_marker_file(str(cand), ".rt_unverified", rec_prev_uv)
                sys.exit(1)
        try:
            os.rename(str(cand), rt_s)
        except OSError:
            restore_marker_file(str(cand), ".rt_unverified", rec_prev_uv)
            if dead_rec and os.path.exists(dead_rec) and not os.path.lexists(rt_s):
                try:
                    os.rename(dead_rec, rt_s)
                except OSError:
                    pass
            continue
        except BaseException:
            restore_marker_file(str(cand), ".rt_unverified", rec_prev_uv)
            if dead_rec and os.path.exists(dead_rec) and not os.path.lexists(rt_s):
                try:
                    os.rename(dead_rec, rt_s)
                except OSError:
                    pass
            raise
        commit_ok = False
        if _probe_py_dir(rt_s):
            try:
                os.remove(os.path.join(rt_s, ".rt_unverified"))
                commit_ok = True
            except OSError:
                commit_ok = False
        if not commit_ok:
            try:
                if os.path.lexists(rt_s) and not os.path.exists(str(cand)):
                    os.rename(rt_s, str(cand))
                    restore_marker_file(str(cand), ".rt_unverified", rec_prev_uv)
            except OSError:
                pass
            if dead_rec and os.path.exists(dead_rec) and not os.path.lexists(rt_s):
                try:
                    os.rename(dead_rec, rt_s)
                except OSError:
                    pass
            continue
        finalize_restored_markers(rt_s)
        if dead_rec and os.path.exists(dead_rec):
            shutil.rmtree(dead_rec, ignore_errors=True)
        sys.exit(0)
    sys.exit(1)
finally:
    os.close(fd)
'
  for bd in "${parent_rt}"/.rt_bak_*; do
    [ ! -L "${bd}" ] && [ -d "${bd}" ] && [ ! -L "${bd}/.target_home" ] && [ -f "${bd}/.target_home" ] || continue
    bpy="$(_find_runtime_python "${bd}" || true)"
    [ -n "${bpy}" ] || continue
    if _run_with_timeout 120 /dev/null "${bpy}" -B -c "${recover_py}" "${parent_rt}/.rt_install.flock" "${parent_rt}" "${RUNTIME_HOME}"; then
      return 0
    fi
  done
  return 1
}

_install_from_offline_dir() {
  local odir="$1"
  [ -d "${odir}" ] || return 1
  local archive=""
  local ptag
  ptag="$(_platform_tag)"

  # 严格匹配当前系统与 CPU 架构，拒绝错平台归档
  for pat in "*${ptag}*.tar.gz" "*${ptag}*.tgz" "*${ptag}*.tar.xz"; do
    archive="$(ls -1 "${odir}"/${pat} 2>/dev/null | head -n 1 || true)"
    [ -n "${archive}" ] && break
  done
  if [ -z "${archive}" ] || [ ! -f "${archive}" ]; then
    local foreign
    foreign="$(ls -1 "${odir}"/*.tar.gz "${odir}"/*.tgz "${odir}"/*.tar.xz "${odir}"/*.zip 2>/dev/null | head -n 1 || true)"
    if [ -n "${foreign}" ] && [ -z "${WRONG_PLAT_ARCHIVE}" ]; then
      WRONG_PLAT_ARCHIVE="$(basename "${foreign}")"
    fi
    return 1
  fi

  local parent_rt
  parent_rt="$(dirname "${RUNTIME_HOME}")"
  mkdir -p "${parent_rt}" 2>/dev/null || return 1
  local stg=""
  stg="$(mktemp -d "${parent_rt}/.rt_staging_XXXXXX")" || return 1
  if ! tar -xf "${archive}" -C "${stg}" 2>/dev/null; then
    rm -rf "${stg}"
    return 1
  fi
  if [ "${OS_NAME}" = "Darwin" ] && command -v xattr >/dev/null 2>&1; then
    xattr -dr com.apple.quarantine "${stg}" 2>/dev/null || true
  fi

  local py_in_stg=""
  py_in_stg="$(_find_runtime_python "${stg}" || true)"
  if [ -z "${py_in_stg}" ] || ! _probe_py "${py_in_stg}" >/dev/null 2>&1; then
    rm -rf "${stg}"
    return 1
  fi

  # 借助已解包的 Python 内核 fcntl.flock(LOCK_EX) 原子互斥 + 进程内同卷 os.rename 完成切换与回滚
  local prefix_dir
  prefix_dir="$(cd "$(dirname "${py_in_stg}")/.." && pwd)"
  local swap_py='
import errno, fcntl, os, shutil, subprocess, sys, time, uuid
from pathlib import Path

lock_p, parent_s, rt_s, prefix_s = sys.argv[1:5]
rt_hex = os.fsencode(rt_s).hex()
os.makedirs(parent_s, exist_ok=True)
fd = os.open(lock_p, os.O_CREAT | os.O_RDWR, 0o644)

def find_py(root_s: str) -> str:
    r = Path(root_s)
    for rel in (("bin", "python3"), ("bin", "python"), ("install", "bin", "python3")):
        c = r.joinpath(*rel)
        if c.exists() and os.access(str(c), os.X_OK):
            return str(c)
    for cur, _, files in os.walk(r):
        if len(Path(cur).relative_to(r).parts) > 3:
            continue
        for fn in ("python3", "python"):
            p = Path(cur) / fn
            if p.exists() and os.access(str(p), os.X_OK):
                return str(p)
    return ""

def probe_ok(py_exe: str) -> bool:
    if not py_exe:
        return False
    try:
        return subprocess.run(
            [py_exe, "-B", "-c", "import sys,json,zipfile,xml.etree.ElementTree; assert sys.version_info>=(3,8)"],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=15,
        ).returncode == 0
    except (OSError, subprocess.SubprocessError):
        return False

def unique_sibling(prefix: str) -> str:
    while True:
        cand = os.path.join(parent_s, f"{prefix}{os.getpid()}_{uuid.uuid4().hex[:8]}")
        if not os.path.lexists(cand):
            return cand

def _probe_py_dir(dir_s: str) -> bool:
    for rel in (("bin", "python3"), ("bin", "python"), ("install", "bin", "python3")):
        c = os.path.join(dir_s, *rel)
        if os.path.exists(c) and os.access(c, os.X_OK):
            try:
                return subprocess.run(
                    [c, "-B", "-c", "import sys,json,zipfile,xml.etree.ElementTree; assert sys.version_info>=(3,8)"],
                    stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=15,
                ).returncode == 0
            except (OSError, subprocess.SubprocessError):
                return False
    return False

rt_uv_hexes = {os.fsencode(p).hex() for p in (rt_s, os.path.normpath(rt_s), os.path.realpath(rt_s)) if p}

def is_own_unverified(dir_p: str) -> bool:
    uv = os.path.join(dir_p, ".rt_unverified")
    if os.path.islink(uv) or not os.path.isfile(uv):
        return False
    try:
        return Path(uv).read_text(encoding="ascii") in rt_uv_hexes
    except (OSError, UnicodeDecodeError):
        return False

def write_safe_marker(dir_p: str, fname: str, data_b: bytes):
    mp = os.path.join(dir_p, fname)
    prev = None
    if os.path.lexists(mp):
        if os.path.islink(mp) or not os.path.isfile(mp):
            raise OSError(f"Refusing unsafe marker target: {mp}")
        with open(mp, "rb") as rf:
            prev = rf.read()
    tmp_mp = os.path.join(dir_p, f".{fname}.tmp_{os.getpid()}_{uuid.uuid4().hex[:8]}")
    flags = os.O_WRONLY | os.O_CREAT | os.O_EXCL | getattr(os, "O_NOFOLLOW", 0) | getattr(os, "O_BINARY", 0)
    try:
        mfd = os.open(tmp_mp, flags, 0o644)
        try:
            view = memoryview(data_b)
            while view:
                written = os.write(mfd, view)
                if written <= 0:
                    raise OSError("short write")
                view = view[written:]
        finally:
            os.close(mfd)
        if os.path.lexists(mp) and (os.path.islink(mp) or not os.path.isfile(mp)):
            raise OSError(f"Refusing unsafe marker target: {mp}")
        os.replace(tmp_mp, mp)
    except BaseException:
        try:
            if os.path.lexists(tmp_mp):
                os.remove(tmp_mp)
        except OSError:
            pass
        raise
    return prev

def restore_marker_state(dir_p: str, prev) -> None:
    try:
        pv_p = os.path.join(dir_p, ".rt_prev_target_home")
        if os.path.lexists(pv_p) and not os.path.islink(pv_p):
            os.remove(pv_p)
    except OSError:
        pass
    try:
        if prev is not None:
            write_safe_marker(dir_p, ".target_home", prev)
        else:
            mk = os.path.join(dir_p, ".target_home")
            if os.path.lexists(mk) and not os.path.islink(mk):
                os.remove(mk)
    except OSError:
        pass

def finalize_restored_markers(dir_p: str) -> None:
    prev_p = os.path.join(dir_p, ".rt_prev_target_home")
    mk_p = os.path.join(dir_p, ".target_home")
    if os.path.lexists(prev_p) and not os.path.islink(prev_p) and os.path.isfile(prev_p):
        if not (os.path.lexists(mk_p) and (os.path.islink(mk_p) or not os.path.isfile(mk_p))):
            try:
                os.replace(prev_p, mk_p)
            except OSError:
                pass
    elif os.path.lexists(mk_p) and not os.path.islink(mk_p):
        try:
            os.remove(mk_p)
        except OSError:
            pass

def run_locked() -> int:
    # 0) 绝不跟随符号链接或普通文件目标
    if os.path.lexists(rt_s) and (os.path.islink(rt_s) or not os.path.isdir(rt_s)):
        return 1

    unverified_rt = os.path.isdir(rt_s) and is_own_unverified(rt_s)

    # 1) 若目标缺失或存在属于本目标的 .rt_unverified，先写好自身 .rt_unverified 防并发缓存误认，移走残余目录，再从备份恢复；最终路径验活并摘除 .rt_unverified 后才删 .rt_dead_*
    if not os.path.lexists(rt_s) or unverified_rt:
        for cand in sorted(Path(parent_s).glob(".rt_bak_*")):
            if cand.is_symlink() or not cand.is_dir():
                continue
            mark = cand / ".target_home"
            if mark.is_symlink() or not mark.is_file():
                continue
            try:
                if mark.read_text(encoding="ascii") != rt_hex:
                    continue
            except (OSError, UnicodeDecodeError):
                continue
            bpy = find_py(str(cand))
            if not probe_ok(bpy):
                continue
            try:
                rec_prev_uv = write_safe_marker(str(cand), ".rt_unverified", os.fsencode(os.path.realpath(rt_s)).hex().encode("ascii"))
            except OSError:
                continue
            dead_rec = ""
            if unverified_rt and os.path.lexists(rt_s):
                dead_rec = unique_sibling(".rt_dead_")
                try:
                    os.rename(rt_s, dead_rec)
                except OSError:
                    if rec_prev_uv is not None:
                        try:
                            write_safe_marker(str(cand), ".rt_unverified", rec_prev_uv)
                        except OSError:
                            pass
                    else:
                        try:
                            os.remove(os.path.join(str(cand), ".rt_unverified"))
                        except OSError:
                            pass
                    return 1
            try:
                os.rename(str(cand), rt_s)
            except OSError:
                if rec_prev_uv is not None:
                    try:
                        write_safe_marker(str(cand), ".rt_unverified", rec_prev_uv)
                    except OSError:
                        pass
                else:
                    try:
                        os.remove(os.path.join(str(cand), ".rt_unverified"))
                    except OSError:
                        pass
                if dead_rec and os.path.exists(dead_rec) and not os.path.lexists(rt_s):
                    try:
                        os.rename(dead_rec, rt_s)
                    except OSError:
                        pass
                continue
            except BaseException:
                if rec_prev_uv is not None:
                    try:
                        write_safe_marker(str(cand), ".rt_unverified", rec_prev_uv)
                    except OSError:
                        pass
                else:
                    try:
                        os.remove(os.path.join(str(cand), ".rt_unverified"))
                    except OSError:
                        pass
                if dead_rec and os.path.exists(dead_rec) and not os.path.lexists(rt_s):
                    try:
                        os.rename(dead_rec, rt_s)
                    except OSError:
                        pass
                raise
            final_py = find_py(rt_s)
            commit_ok = False
            if probe_ok(final_py):
                try:
                    os.remove(os.path.join(rt_s, ".rt_unverified"))
                    commit_ok = True
                except OSError:
                    commit_ok = False
            if not commit_ok:
                try:
                    if os.path.lexists(rt_s) and not os.path.exists(str(cand)):
                        os.rename(rt_s, str(cand))
                        if rec_prev_uv is not None:
                            write_safe_marker(str(cand), ".rt_unverified", rec_prev_uv)
                        else:
                            uvc = os.path.join(str(cand), ".rt_unverified")
                            if os.path.lexists(uvc) and not os.path.islink(uvc):
                                os.remove(uvc)
                except OSError:
                    pass
                if dead_rec and os.path.exists(dead_rec) and not os.path.lexists(rt_s):
                    try:
                        os.rename(dead_rec, rt_s)
                    except OSError:
                        pass
                continue
            finalize_restored_markers(rt_s)
            if dead_rec and os.path.exists(dead_rec):
                shutil.rmtree(dead_rec, ignore_errors=True)
            print(final_py)
            return 0

    # 2) 若已有已验证的有效运行时，直接复用（仅跳过归属本目标的 .rt_unverified）
    if os.path.isdir(rt_s) and not unverified_rt:
        ep = find_py(rt_s)
        if probe_ok(ep):
            print(ep)
            return 0

    # 3) 进程内同卷预备与原子切换：写标记并将原 .target_home 持久化到 .rt_prev_target_home，提交时必须成功删掉 .rt_unverified 才算完成；任意异常一律回滚
    bak_s = unique_sibling(".rt_bak_")
    dead_s = unique_sibling(".rt_dead_")
    stg_samevol = unique_sibling(".rt_new_")
    swap_armed = False
    verified_ok = False
    prev_mark = None
    try:
        try:
            os.rename(prefix_s, stg_samevol)
        except OSError as exc:
            if exc.errno != errno.EXDEV:
                raise
            shutil.copytree(prefix_s, stg_samevol, symlinks=True)

        write_safe_marker(stg_samevol, ".rt_unverified", os.fsencode(os.path.realpath(rt_s)).hex().encode("ascii"))

        if os.path.lexists(rt_s):
            if unverified_rt:
                os.rename(rt_s, dead_s)
            else:
                mk_p = os.path.join(rt_s, ".target_home")
                if os.path.lexists(mk_p):
                    if os.path.islink(mk_p) or not os.path.isfile(mk_p):
                        raise OSError(f"Refusing unsafe marker target: {mk_p}")
                    with open(mk_p, "rb") as rf:
                        prev_mark = rf.read()
                    write_safe_marker(rt_s, ".rt_prev_target_home", prev_mark)
                try:
                    write_safe_marker(rt_s, ".target_home", rt_hex.encode("ascii"))
                    os.rename(rt_s, bak_s)
                except BaseException:
                    restore_marker_state(rt_s, prev_mark)
                    raise

        swap_armed = True
        os.rename(stg_samevol, rt_s)
        ip = find_py(rt_s)
        if probe_ok(ip):
            os.remove(os.path.join(rt_s, ".rt_unverified"))
            verified_ok = True
            if os.path.exists(bak_s):
                shutil.rmtree(bak_s, ignore_errors=True)
            if os.path.exists(dead_s):
                shutil.rmtree(dead_s, ignore_errors=True)
            print(ip)
            return 0
    except BaseException:
        pass
    finally:
        if not verified_ok:
            if swap_armed and os.path.lexists(rt_s) and not os.path.lexists(stg_samevol):
                shutil.rmtree(rt_s, ignore_errors=True)
            try:
                if os.path.lexists(stg_samevol):
                    shutil.rmtree(stg_samevol, ignore_errors=True)
            except OSError:
                pass
            if os.path.exists(bak_s) and not os.path.lexists(rt_s):
                try:
                    os.rename(bak_s, rt_s)
                    finalize_restored_markers(rt_s)
                except OSError:
                    pass
            elif os.path.exists(dead_s) and not os.path.lexists(rt_s):
                try:
                    os.rename(dead_s, rt_s)
                except OSError:
                    pass
    return 1

try:
    locked = False
    for _ in range(450):
        try:
            fcntl.flock(fd, fcntl.LOCK_EX | fcntl.LOCK_NB)
            locked = True
            break
        except BlockingIOError:
            time.sleep(0.2)
    if not locked:
        sys.exit(1)
    sys.exit(run_locked())
finally:
    os.close(fd)
'
  local swap_out=""
  swap_out="$(mktemp "${TMPDIR:-/tmp}/yearend_swap_XXXXXX")" || { rm -rf "${stg}"; return 1; }
  local swap_rc=0
  _run_with_timeout 120 "${swap_out}" "${py_in_stg}" -B -c "${swap_py}" "${parent_rt}/.rt_install.flock" "${parent_rt}" "${RUNTIME_HOME}" "${prefix_dir}" || swap_rc=$?
  local out_py=""
  if [ "${swap_rc}" -eq 0 ]; then
    out_py="$(cat "${swap_out}" 2>/dev/null || true)"
  fi
  rm -f "${swap_out}"
  if [ "${swap_rc}" -eq 0 ] && [ -n "${out_py}" ] && [ -x "${out_py}" ]; then
    rm -rf "${stg}"
    _INST_PY="${out_py}"
    return 0
  fi

  rm -rf "${stg}"
  return 1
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
  for cand in "${host_candidates[@]}"; do
    [ -n "${cand}" ] || continue
    probe_out="$(_probe_py "${cand}" || true)"
    [ -n "${probe_out}" ] || continue
    minor="$(printf '%s' "${probe_out}" | cut -d'|' -f2)"
    has_pypdf="$(printf '%s' "${probe_out}" | cut -d'|' -f3)"
    if [ "${minor}" -gt "${BEST_COMPAT_MINOR}" ]; then
      BEST_COMPAT_MINOR="${minor}"
      BEST_COMPAT_PATH="${cand}"
    fi
    if [ "${minor}" -ge 10 ] || [ "${has_pypdf}" = "1" ]; then
      if [ "${minor}" -gt "${best_full_minor}" ]; then
        best_full_minor="${minor}"
        best_full_path="${cand}"
      fi
    fi
  done
  if [ -n "${best_full_path}" ]; then
    CHOSEN_PY="${best_full_path}"
    PY_SOURCE="host"
  fi
fi

_hex_of() {
  printf '%s' "$1" | od -v -An -tx1 | tr -d ' \n\t'
}

_has_own_unverified() {
  local d="$1"
  [ -f "${d}/.rt_unverified" ] && [ ! -L "${d}/.rt_unverified" ] || return 1
  local got=""
  got="$(head -c 4096 "${d}/.rt_unverified" 2>/dev/null || true)"
  [ -n "${got}" ] || return 1
  local p="" logp="" physp="" cand_p="" cand_hex=""
  logp="$(cd -L "${d}" 2>/dev/null && pwd -L || true)"
  physp="$(cd -P "${d}" 2>/dev/null && pwd -P || true)"
  for cand_p in "${d}" "${logp}" "${physp}"; do
    [ -n "${cand_p}" ] || continue
    cand_hex="$(_hex_of "${cand_p}")"
    if [ -n "${cand_hex}" ] && [ "${got}" = "${cand_hex}" ]; then
      return 0
    fi
  done
  return 1
}

# 3. Pre-installed bundled/offline runtime (auto-recover orphaned .rt_bak_* on missing or own .rt_unverified runtime)
if [ -z "${CHOSEN_PY}" ]; then
  _rt_par="$(dirname "${RUNTIME_HOME}")"
  if [ ! -L "${RUNTIME_HOME}" ] && { [ ! -e "${RUNTIME_HOME}" ] || _has_own_unverified "${RUNTIME_HOME}"; } && ls -d "${_rt_par}"/.rt_bak_* >/dev/null 2>&1; then
    _recover_bak_runtime "${_rt_par}" || true
  fi
  for rt_dir in "${SKILL_DIR}/runtime" "${SKILL_DIR}/../runtime" "${SKILL_DIR}/../../runtime" "${RUNTIME_HOME}"; do
    [ ! -L "${rt_dir}" ] && [ -d "${rt_dir}" ] && ! _has_own_unverified "${rt_dir}" || continue
    rt_py="$(_find_runtime_python "${rt_dir}" || true)"
    if [ -n "${rt_py}" ] && _probe_py "${rt_py}" >/dev/null; then
      CHOSEN_PY="${rt_py}"
      PY_SOURCE="bundled_cached"
      break
    fi
  done
fi

# 4. Zero-network offline auto-install from matching offline_runtime/
if [ -z "${CHOSEN_PY}" ]; then
  for odir in "${YEAREND_OFFLINE_RUNTIME_DIR:-}" "${SKILL_DIR}/offline_runtime" "${SKILL_DIR}/../offline_runtime" "${SKILL_DIR}/../../offline_runtime" "$(dirname "${RUNTIME_HOME}")/offline_runtime" "${HOME}/.yearend-master/offline_runtime"; do
    [ -n "${odir}" ] && [ -d "${odir}" ] || continue
    _INST_PY=""
    if _install_from_offline_dir "${odir}"; then
      if [ -n "${_INST_PY}" ]; then
        CHOSEN_PY="${_INST_PY}"
        PY_SOURCE="offline_installed"
        break
      fi
    fi
  done
fi

# 5. Fallback to host Python 3.8/3.9 (without pypdf) if no offline runtime archive is present
if [ -z "${CHOSEN_PY}" ] && [ -n "${BEST_COMPAT_PATH}" ]; then
  CHOSEN_PY="${BEST_COMPAT_PATH}"
  PY_SOURCE="host_compat"
fi

if [ -z "${CHOSEN_PY}" ]; then
  if [ -n "${WRONG_PLAT_ARCHIVE}" ]; then
    echo "[ERROR] 离线包平台不匹配：当前设备需要 $(_platform_tag) 运行时，但 offline_runtime/ 中仅有 ${WRONG_PLAT_ARCHIVE}；请改用对应当前系统与芯片的离线包。" >&2
  else
    echo "[ERROR] 未在本机检测到可用 Python (>= 3.8)，也未在 offline_runtime/ 找到适配当前设备 ($(_platform_tag)) 的离线运行时。" >&2
  fi
  exit 1
fi

if [ "${1:-}" = "--check-env" ]; then
  exec "${CHOSEN_PY}" -B - "${PY_SOURCE}" "${SKILL_DIR}" <<'PY'
import json, platform, sys
from pathlib import Path

src = sys.argv[1]
skill_dir = Path(sys.argv[2])
vendor_dir = skill_dir / "scripts" / "vendor"
out = {
    "ok": True,
    "skill": skill_dir.name,
    "source": src,
    "python": sys.executable,
    "version": platform.python_version(),
    "platform": f"{platform.system().lower()}-{platform.machine().lower()}",
}
# 仅在自身目录自带 vendor/ 时（如 Organizer）检测第三方解析库，绝不跨目录导入兄弟 Skill 的 xlrd/pypdf
if vendor_dir.is_dir():
    sys.path.insert(0, str(vendor_dir))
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
    out["pypdf_supported"] = pypdf_ok
    out["xlrd_supported"] = xlrd_ok
print(json.dumps(out, ensure_ascii=False, indent=2))
PY
fi

exec "${CHOSEN_PY}" -B "$@"
