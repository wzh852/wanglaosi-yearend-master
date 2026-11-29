#!/usr/bin/env python3
"""
Shared workspace isolation, symlink/path safety, directory-fd I/O, managed-file registry,
POSIX file locking, and atomic exclusive versioned release manager for wanglaosi-yearend-master.

Bundled identically inside both wanglaosi-yearend-organizer and wanglaosi-yearend-writer
so each skill works standalone when copied into any client skills directory.

Platform scope: File locking (fcntl.flock), dir_fd operations, and O_NOFOLLOW guarantees
target verified POSIX environments (macOS / Linux).
"""

from __future__ import annotations

import contextlib
import ctypes
import datetime as dt
import errno
import hashlib
import json
import os
import re
import shutil
import stat
import sys
import threading
import time
import uuid

try:
    import fcntl
except ImportError:  # pragma: no cover - Windows
    fcntl = None  # type: ignore
if os.name == "nt":
    import msvcrt  # pragma: no cover

IS_WINDOWS = os.name == "nt"
IS_POSIX_DIRFD = (not IS_WINDOWS) and (os.open in getattr(os, "supports_dir_fd", set()))
from pathlib import Path
from typing import Any, Callable, Dict, Iterator, List, Optional, Set, Tuple, Union

SUITE_NAME = "wanglaosi-yearend-master"
DEFAULT_WORKSPACE_DIRNAME = "年度总结工作区"
ORGANIZER_RELEASE_ROOT = "整理交付"
WRITER_RELEASE_ROOT = "写作交付"
PPT_RELEASE_ROOT = "PPT交付"

MANAGED_REGISTRY_REL = ".cache/managed_files.json"
RELEASES_REGISTRY_REL = ".cache/releases.json"
WORKFLOW_STATE_REL = ".cache/workflow_state.json"

CORE_RELATIVE_PATHS = (
    ".cache",
    ".cache/extracted",
    ".cache/tmp",
    ".cache/tmp_releases",
    ".cache/manifest.json",
    ".cache/extract_cache.json",
    ".cache/scan_receipt.json",
    ".cache/submission_map.json",
    ".cache/vision_status.json",
    ".cache/style_profile.json",
    ".cache/table_audits.json",
    MANAGED_REGISTRY_REL,
    RELEASES_REGISTRY_REL,
    WORKFLOW_STATE_REL,
    ".cache/review_snapshot.json",
    ".cache/writer_state.json",
    ".cache/writer_outline.md",
    ".cache/writer_audit_snapshot.json",
    ".cache/ppt_state.json",
    ".store.lock",
    ".store_txn.json",
    "meta.json",
    "facts.jsonl",
    "user_decisions.json",
    ORGANIZER_RELEASE_ROOT,
    WRITER_RELEASE_ROOT,
)

VERSION_DIR_RE = re.compile(r"^版本_v(\d+)$")


class WorkspaceError(RuntimeError):
    """Structured workspace/safety error carrying machine-readable error code."""

    def __init__(self, code: str, message: str, extra: Optional[Dict[str, Any]] = None) -> None:
        super().__init__(message)
        self.code = code
        self.message = message
        self.extra = extra or {}

    def to_dict(self) -> Dict[str, Any]:
        payload: Dict[str, Any] = {"error_code": self.code, "message": self.message}
        payload.update(self.extra)
        return payload


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_str(s: str) -> str:
    return hashlib.sha256(s.encode("utf-8")).hexdigest()


def _dir_identity(path: Path) -> Optional[Tuple[int, int]]:
    try:
        st = path.stat()
        return (st.st_dev, st.st_ino)
    except OSError:
        return None


def _ancestor_identities(path: Path) -> Set[Tuple[int, int]]:
    """Collect (st_dev, st_ino) for path and all its existing ancestors (handles case-insensitive FS)."""
    ids: Set[Tuple[int, int]] = set()
    cur = path.resolve()
    while True:
        did = _dir_identity(cur)
        if did is not None:
            ids.add(did)
        if cur.parent == cur:
            break
        cur = cur.parent
    return ids


def is_subpath(child: Path, parent: Path) -> bool:
    c_res = child.resolve()
    p_res = parent.resolve()
    try:
        c_res.relative_to(p_res)
        return True
    except ValueError:
        pass
    # Fallback for case-insensitive filesystems (e.g. macOS APFS)
    c_norm = os.path.normcase(str(c_res))
    p_norm = os.path.normcase(str(p_res))
    if c_norm == p_norm or c_norm.startswith(p_norm.rstrip(os.sep) + os.sep):
        return True
    p_id = _dir_identity(p_res)
    if p_id is not None and p_id in _ancestor_identities(c_res):
        return True
    return False


def _norm_sources(sources: Optional[List[str | Path]]) -> List[Path]:
    """Preserve exact path characters (including valid trailing spaces); never strip()."""
    out: List[Path] = []
    for s in sources or []:
        if s is None:
            continue
        raw = str(s)
        if raw == "":
            continue
        out.append(Path(raw).expanduser().resolve())
    return out


def _is_reparse_or_symlink(path: Path) -> bool:
    """Detect POSIX symlinks as well as Windows NTFS symlinks/junctions (reparse points)."""
    try:
        st = os.lstat(str(path))
    except OSError:
        return path.is_symlink()
    if stat.S_ISLNK(st.st_mode):
        return True
    attrs = getattr(st, "st_file_attributes", 0)
    return bool(attrs & 0x0400)


def _check_raw_leaf_not_symlink(raw_path: Path, label: str) -> None:
    if _is_reparse_or_symlink(raw_path):
        raise WorkspaceError("SYMLINK_FORBIDDEN", f"{label} cannot be a symlink: {raw_path}")


def check_disjoint_from_sources(candidate_out: Path, source_dirs: List[Path]) -> None:
    """
    Enforce strict disjointness between candidate_out and EVERY source directory S,
    using both normalized paths and filesystem (st_dev, st_ino) identity checks:
    - candidate_out != S
    - candidate_out is NOT inside S
    - S is NOT inside candidate_out
    """
    cand = candidate_out.resolve()
    cand_id = _dir_identity(cand)
    cand_ancestors = _ancestor_identities(cand)

    for src in source_dirs:
        s_res = src.resolve()
        s_id = _dir_identity(s_res)
        s_ancestors = _ancestor_identities(s_res)

        if cand == s_res or os.path.normcase(str(cand)) == os.path.normcase(str(s_res)) or (
            cand_id is not None and s_id is not None and cand_id == s_id
        ):
            raise WorkspaceError(
                "NEEDS_USER_OUTPUT_DIR",
                f"Output directory '{cand}' cannot be the same as source directory '{s_res}'.",
                {"candidate_output": str(cand), "source_dir": str(s_res)},
            )
        if is_subpath(cand, s_res) or (s_id is not None and s_id in cand_ancestors):
            raise WorkspaceError(
                "NEEDS_USER_OUTPUT_DIR",
                f"Output directory '{cand}' cannot be inside source directory '{s_res}'.",
                {"candidate_output": str(cand), "source_dir": str(s_res)},
            )
        if is_subpath(s_res, cand) or (cand_id is not None and cand_id in s_ancestors):
            raise WorkspaceError(
                "NEEDS_USER_OUTPUT_DIR",
                f"Output directory '{cand}' cannot enclose source directory '{s_res}'.",
                {"candidate_output": str(cand), "source_dir": str(s_res)},
            )


def assert_no_symlink_chain(base_dir: Path, rel_path: str | Path) -> Path:
    """
    Verify every existing component from base_dir down through rel_path is NOT a symlink/reparse point,
    and resolves strictly inside base_dir.resolve().
    """
    if _is_reparse_or_symlink(base_dir):
        raise WorkspaceError("SYMLINK_FORBIDDEN", f"Workspace directory cannot be a symlink: {base_dir}")
    base_res = base_dir.resolve()

    rel = Path(rel_path)
    if rel.is_absolute() or ".." in rel.parts:
        raise WorkspaceError("PATH_ESCAPE_FORBIDDEN", f"Disallowed relative path: {rel_path}")

    cur = base_dir
    for part in rel.parts:
        if part in ("", "."):
            continue
        cur = cur / part
        if _is_reparse_or_symlink(cur):
            raise WorkspaceError("SYMLINK_FORBIDDEN", f"Symlink disallowed inside workspace: {cur}")
        if cur.exists() and not is_subpath(cur, base_res):
            raise WorkspaceError("PATH_ESCAPE_FORBIDDEN", f"Path escaped workspace boundary: {cur}")
    return cur


def _open_nofollow_flags(base_flags: int) -> int:
    return base_flags | getattr(os, "O_NOFOLLOW", 0) | getattr(os, "O_BINARY", 0)


def _close_dir_handle(dh: Any) -> None:
    if isinstance(dh, int):
        try:
            os.close(dh)
        except OSError:
            pass


def _fs_open_dir_child(dh: Any, name: str) -> Any:
    if isinstance(dh, int):
        flags = _open_nofollow_flags(os.O_RDONLY | getattr(os, "O_DIRECTORY", 0))
        fd = os.open(name, flags, dir_fd=dh)
        try:
            st = os.fstat(fd)
            if not stat.S_ISDIR(st.st_mode):
                raise WorkspaceError("NOT_A_DIRECTORY", f"Expected directory: {name}")
            return fd
        except Exception:
            os.close(fd)
            raise
    child = dh / name
    if not child.exists():
        raise FileNotFoundError(errno.ENOENT, os.strerror(errno.ENOENT), str(child))
    if _is_reparse_or_symlink(child):
        raise WorkspaceError("SYMLINK_FORBIDDEN", f"Symlink disallowed inside workspace: {child}")
    if not child.is_dir():
        raise WorkspaceError("NOT_A_DIRECTORY", f"Expected directory: {child}")
    return child.resolve()


def _fs_open_file(dh: Any, name: str, flags: int, mode: int = 0o600) -> int:
    if isinstance(dh, int):
        return os.open(name, _open_nofollow_flags(flags), mode, dir_fd=dh)
    target = dh / name
    if _is_reparse_or_symlink(target):
        raise WorkspaceError("SYMLINK_FORBIDDEN", f"Symlink disallowed: {target}")
    return os.open(str(target), _open_nofollow_flags(flags), mode)


def _fs_stat(dh: Any, name: str) -> os.stat_result:
    if isinstance(dh, int):
        return os.stat(name, dir_fd=dh, follow_symlinks=False)
    return os.stat(str(dh / name), follow_symlinks=False)


def _fs_mkdir(dh: Any, name: str, mode: int = 0o700) -> None:
    if isinstance(dh, int):
        os.mkdir(name, mode, dir_fd=dh)
    else:
        os.mkdir(str(dh / name), mode)


def _fs_unlink(dh: Any, name: str) -> None:
    if isinstance(dh, int):
        os.unlink(name, dir_fd=dh)
    else:
        os.unlink(str(dh / name))


def _fs_rmdir(dh: Any, name: str) -> None:
    if isinstance(dh, int):
        os.rmdir(name, dir_fd=dh)
    else:
        os.rmdir(str(dh / name))


def _fs_replace(src_dh: Any, src_name: str, dst_dh: Any, dst_name: str) -> None:
    if isinstance(src_dh, int) and isinstance(dst_dh, int):
        os.replace(src_name, dst_name, src_dir_fd=src_dh, dst_dir_fd=dst_dh)
    else:
        src_p = src_dh if isinstance(src_dh, Path) else Path(".")
        dst_p = dst_dh if isinstance(dst_dh, Path) else Path(".")
        os.replace(str(src_p / src_name), str(dst_p / dst_name))


def _fs_link_excl(src_dh: Any, src_name: str, dst_dh: Any, dst_name: str) -> None:
    if isinstance(src_dh, int) and isinstance(dst_dh, int):
        os.link(src_name, dst_name, src_dir_fd=src_dh, dst_dir_fd=dst_dh)
    else:
        src_p = (src_dh / src_name) if isinstance(src_dh, Path) else Path(src_name)
        dst_p = (dst_dh / dst_name) if isinstance(dst_dh, Path) else Path(dst_name)
        if dst_p.exists() or _is_reparse_or_symlink(dst_p):
            raise FileExistsError(errno.EEXIST, os.strerror(errno.EEXIST), str(dst_p))
        try:
            os.link(str(src_p), str(dst_p))
        except (OSError, AttributeError):
            os.rename(str(src_p), str(dst_p))


def _fs_chmod(fd: int, mode: int) -> None:
    if not IS_WINDOWS:
        try:
            os.chmod(fd, mode)
        except OSError:
            pass


def _fs_sync_dir(dh: Any) -> None:
    if isinstance(dh, int):
        try:
            os.fsync(dh)
        except OSError:
            pass


def _open_dir_nofollow(path: Path) -> Any:
    """Open an existing directory handle (fd on POSIX, validated Path on non-POSIX), refusing symlinks."""
    _check_raw_leaf_not_symlink(path, "Directory")
    if IS_POSIX_DIRFD:
        flags = _open_nofollow_flags(os.O_RDONLY | getattr(os, "O_DIRECTORY", 0))
        fd = os.open(str(path), flags)
        try:
            st = os.fstat(fd)
            if not stat.S_ISDIR(st.st_mode):
                raise WorkspaceError("NOT_A_DIRECTORY", f"Expected directory: {path}")
            return fd
        except Exception:
            os.close(fd)
            raise
    if not path.exists() or not path.is_dir():
        raise WorkspaceError("NOT_A_DIRECTORY", f"Expected directory: {path}")
    return path.resolve()


def _open_dir_chain_nofollow(
    base_dir: Path,
    rel_parts: Tuple[str, ...],
    create: bool = False,
    mode: int = 0o700,
) -> Any:
    """
    Step down from base_dir through rel_parts holding pinned handles at every step,
    refusing symlinks/junctions. Caller must pass returned handle to _close_dir_handle().
    """
    cur_dh = _open_dir_nofollow(base_dir)
    for part in rel_parts:
        if part in ("", "."):
            continue
        if part == ".." or "/" in part or "\\" in part:
            _close_dir_handle(cur_dh)
            raise WorkspaceError("PATH_ESCAPE_FORBIDDEN", f"Invalid directory segment: {part}")
        try:
            nxt_dh = _fs_open_dir_child(cur_dh, part)
        except FileNotFoundError:
            if not create:
                _close_dir_handle(cur_dh)
                raise
            try:
                _fs_mkdir(cur_dh, part, mode)
            except FileExistsError:
                pass
            try:
                nxt_dh = _fs_open_dir_child(cur_dh, part)
            except Exception:
                _close_dir_handle(cur_dh)
                raise
        except Exception:
            _close_dir_handle(cur_dh)
            raise
        _close_dir_handle(cur_dh)
        cur_dh = nxt_dh
    return cur_dh


def open_nofollow_regular(path: Path, flags: int, mode: int = 0o600, dir_fd: Any = None) -> int:
    """Open path (optionally relative to dir handle) refusing symlinks and verifying S_ISREG."""
    if dir_fd is None or isinstance(dir_fd, int):
        target = path.name if dir_fd is not None else str(path)
        if dir_fd is None and _is_reparse_or_symlink(path):
            raise WorkspaceError("SYMLINK_FORBIDDEN", f"Symlink disallowed: {path}")
        fd = os.open(target, _open_nofollow_flags(flags), mode, dir_fd=dir_fd)
    else:
        full_p = dir_fd / path.name
        if _is_reparse_or_symlink(full_p):
            raise WorkspaceError("SYMLINK_FORBIDDEN", f"Symlink disallowed: {full_p}")
        fd = os.open(str(full_p), _open_nofollow_flags(flags), mode)
    try:
        st = os.fstat(fd)
        if not stat.S_ISREG(st.st_mode):
            raise WorkspaceError("NOT_REGULAR_FILE", f"Expected regular file, got special file/dir: {path}")
        return fd
    except Exception:
        os.close(fd)
        raise


def read_bytes_nofollow(base_dir: Path, rel_path: str) -> bytes:
    assert_no_symlink_chain(base_dir, rel_path)
    rel = Path(rel_path)
    if rel.is_absolute() or ".." in rel.parts or not rel.parts:
        raise WorkspaceError("PATH_ESCAPE_FORBIDDEN", f"Invalid relative read target: {rel_path}")
    dir_fd = _open_dir_chain_nofollow(base_dir.resolve(), rel.parts[:-1], create=False)
    try:
        fd = open_nofollow_regular(Path(rel.name), os.O_RDONLY, dir_fd=dir_fd)
        with os.fdopen(fd, "rb") as fh:
            return fh.read()
    finally:
        _close_dir_handle(dir_fd)


def read_text_nofollow(base_dir: Path, rel_path: str, encoding: str = "utf-8") -> str:
    return read_bytes_nofollow(base_dir, rel_path).decode(encoding)


def ensure_dir_no_symlink(base_dir: Path, rel_dir: str, mode: int = 0o700) -> Path:
    """Create each directory component under base_dir safely, refusing symlinks."""
    _check_raw_leaf_not_symlink(base_dir, "Workspace directory")
    if not base_dir.exists() or not base_dir.is_dir():
        raise WorkspaceError("INVALID_WORKSPACE", f"Workspace directory invalid: {base_dir}")
    rel = Path(rel_dir)
    if rel.is_absolute() or ".." in rel.parts:
        raise WorkspaceError("PATH_ESCAPE_FORBIDDEN", f"Disallowed relative directory: {rel_dir}")
    dfd = _open_dir_chain_nofollow(base_dir.resolve(), rel.parts, create=True, mode=mode)
    _close_dir_handle(dfd)
    return (base_dir.resolve() / rel)


def has_incomplete_store_trace(path: Path) -> bool:
    """True if path contains partial Organizer store or txn artifacts without a complete core store."""
    if not path.exists() or path.is_symlink() or not path.is_dir():
        return False
    core = [path / "meta.json", path / "facts.jsonl", path / "user_decisions.json"]
    sub_map = path / ".cache" / "submission_map.json"
    txn_p = path / ".store_txn.json"
    any_trace = any(p.exists() or p.is_symlink() for p in (*core, sub_map, txn_p))
    all_core = all(p.exists() and not p.is_symlink() for p in core)
    return any_trace and not all_core


def is_verified_workspace(path: Path) -> bool:
    """
    True ONLY if path is a non-symlink directory carrying verifiable wanglaosi-yearend-master
    metadata (meta.json with suite == SUITE_NAME, writer_state.json with suite == SUITE_NAME,
    or matching manifest.json + scan_receipt.json). Rejects corrupt/unverified directories.
    """
    if not path.exists() or path.is_symlink() or not path.is_dir():
        return False
    if has_incomplete_store_trace(path):
        return False
    path_res = path.resolve()
    meta_p = path_res / "meta.json"
    _non_io_err = (WorkspaceError, ValueError, UnicodeDecodeError, FileNotFoundError, NotADirectoryError, IsADirectoryError)
    if meta_p.exists():
        if meta_p.is_symlink() or not meta_p.is_file():
            return False
        try:
            data = json.loads(read_text_nofollow(path_res, "meta.json"))
            return isinstance(data, dict) and data.get("suite") == SUITE_NAME
        except _non_io_err:
            return False
    wstate_p = path_res / ".cache" / "writer_state.json"
    if wstate_p.exists():
        try:
            data = json.loads(read_text_nofollow(path_res, ".cache/writer_state.json"))
            return isinstance(data, dict) and data.get("suite") == SUITE_NAME
        except _non_io_err:
            return False
    pstate_p = path_res / ".cache" / "ppt_state.json"
    if pstate_p.exists():
        try:
            data = json.loads(read_text_nofollow(path_res, ".cache/ppt_state.json"))
            return isinstance(data, dict) and data.get("suite") == SUITE_NAME
        except _non_io_err:
            return False
    manifest_p = path_res / ".cache" / "manifest.json"
    receipt_p = path_res / ".cache" / "scan_receipt.json"
    if manifest_p.exists() and receipt_p.exists():
        try:
            mdata = json.loads(read_text_nofollow(path_res, ".cache/manifest.json"))
            rdata = json.loads(read_text_nofollow(path_res, ".cache/scan_receipt.json"))
            return (
                isinstance(mdata, dict)
                and isinstance(rdata, dict)
                and mdata.get("output_dir") == str(path_res)
                and rdata.get("actual_output_dir") == str(path_res)
            )
        except _non_io_err:
            return False
    return False


def is_recoverable_incomplete_store(path: Path) -> bool:
    """
    True ONLY when an incomplete Organizer store has a valid prepared .store_txn.json
    and verifiable suite identity (in meta.json, a staged .txn_* meta.json, or manifest+receipt),
    so `fact_store.py recover` can finish recovery without admitting arbitrary directories.
    """
    if not path.exists() or path.is_symlink() or not path.is_dir():
        return False
    if not has_incomplete_store_trace(path):
        return False
    path_res = path.resolve()
    txn_p = path_res / ".store_txn.json"
    if not txn_p.exists() or txn_p.is_symlink():
        return False
    try:
        txn = json.loads(read_text_nofollow(path_res, ".store_txn.json"))
    except Exception:
        return False
    if not isinstance(txn, dict) or txn.get("state") != "prepared" or not isinstance(txn.get("ops"), list) or not txn["ops"]:
        return False

    suite_ok = False
    meta_p = path_res / "meta.json"
    if meta_p.exists() and not meta_p.is_symlink():
        try:
            m = json.loads(read_text_nofollow(path_res, "meta.json"))
            suite_ok = isinstance(m, dict) and m.get("suite") == SUITE_NAME
        except Exception:
            pass
    if not suite_ok:
        for op in txn["ops"]:
            if isinstance(op, dict) and op.get("target") == "meta.json" and op.get("staged"):
                st_rel = str(op["staged"])
                if not st_rel.startswith("/") and ".." not in Path(st_rel).parts:
                    sp = path_res / st_rel
                    if sp.exists() and not sp.is_symlink():
                        try:
                            sm = json.loads(read_text_nofollow(path_res, st_rel))
                            suite_ok = isinstance(sm, dict) and sm.get("suite") == SUITE_NAME
                        except Exception:
                            pass
    if not suite_ok:
        manifest_p = path_res / ".cache" / "manifest.json"
        receipt_p = path_res / ".cache" / "scan_receipt.json"
        if manifest_p.exists() and receipt_p.exists():
            try:
                mdata = json.loads(read_text_nofollow(path_res, ".cache/manifest.json"))
                rdata = json.loads(read_text_nofollow(path_res, ".cache/scan_receipt.json"))
                suite_ok = (
                    isinstance(mdata, dict)
                    and isinstance(rdata, dict)
                    and mdata.get("output_dir") == str(path_res)
                    and rdata.get("actual_output_dir") == str(path_res)
                )
            except Exception:
                pass
    return suite_ok


def workspace_matches_sources(path: Path, source_dirs: List[Path]) -> bool:
    """Check whether an existing verified workspace belongs to the exact same source_dirs across meta & manifest."""
    if not source_dirs:
        return True
    path_res = path.resolve()
    target_ids = {_dir_identity(s) or os.path.normcase(str(s.resolve())) for s in source_dirs}

    recorded_sets: List[Set[Any]] = []
    if (path_res / "meta.json").exists():
        try:
            meta = json.loads(read_text_nofollow(path_res, "meta.json"))
            if meta.get("source_dirs"):
                rec_paths = _norm_sources(meta["source_dirs"])
                recorded_sets.append({_dir_identity(s) or os.path.normcase(str(s.resolve())) for s in rec_paths})
        except Exception:
            return False
    if (path_res / ".cache" / "manifest.json").exists():
        try:
            man = json.loads(read_text_nofollow(path_res, ".cache/manifest.json"))
            if man.get("source_dirs"):
                rec_paths = _norm_sources(man["source_dirs"])
                recorded_sets.append({_dir_identity(s) or os.path.normcase(str(s.resolve())) for s in rec_paths})
        except Exception:
            return False
    if not recorded_sets:
        return False
    return all(rset == target_ids for rset in recorded_sets)


def _unique_child_candidate(
    parent_dir: Path,
    source_dirs: List[Path],
    allow_reuse_matching_verified: bool = False,
) -> Tuple[Path, bool]:
    """
    Pick a dedicated child folder inside parent_dir that is strictly disjoint from source_dirs.
    Default reuse only happens when base_cand is a verified workspace for the EXACT SAME source_dirs.
    """
    base_cand = parent_dir / DEFAULT_WORKSPACE_DIRNAME
    if base_cand.exists():
        if (
            allow_reuse_matching_verified
            and not base_cand.is_symlink()
            and is_verified_workspace(base_cand)
            and workspace_matches_sources(base_cand, source_dirs)
        ):
            try:
                check_disjoint_from_sources(base_cand, source_dirs)
                return base_cand.resolve(), False
            except WorkspaceError:
                pass
    else:
        try:
            check_disjoint_from_sources(base_cand, source_dirs)
            return base_cand, True
        except WorkspaceError:
            pass

    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    for idx in range(0, 100):
        suffix = f"_{stamp}" if idx == 0 else f"_{stamp}_{idx}"
        cand = parent_dir / f"{DEFAULT_WORKSPACE_DIRNAME}{suffix}"
        if cand.exists() or cand.is_symlink():
            continue
        try:
            check_disjoint_from_sources(cand, source_dirs)
            return cand, True
        except WorkspaceError:
            continue
    raise WorkspaceError(
        "NEEDS_USER_OUTPUT_DIR",
        f"Unable to allocate a disjoint dedicated workspace folder inside '{parent_dir}'.",
    )


def _exclusive_mkdir_with_fallback(parent_dir: Path, initial_cand: Path, source_dirs: List[Path]) -> Path:
    """Create initial_cand exclusively; if raced, retry timestamped disjoint siblings."""
    parent_dir.mkdir(parents=True, exist_ok=True)
    _check_raw_leaf_not_symlink(parent_dir, "Parent directory")
    parent_fd = _open_dir_nofollow(parent_dir.resolve())
    try:
        cand = initial_cand
        for attempt in range(50):
            check_disjoint_from_sources(cand, source_dirs)
            if _is_reparse_or_symlink(cand):
                raise WorkspaceError("SYMLINK_FORBIDDEN", f"Candidate output cannot be a symlink: {cand}")
            try:
                _fs_mkdir(parent_fd, cand.name, 0o700)
                return cand.resolve()
            except FileExistsError:
                stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
                cand = parent_dir / f"{DEFAULT_WORKSPACE_DIRNAME}_{stamp}_{attempt + 1}"
    finally:
        _close_dir_handle(parent_fd)
    raise WorkspaceError("NEEDS_USER_OUTPUT_DIR", f"Could not exclusively create workspace under '{parent_dir}'.")


def resolve_workspace_dir(
    sources: Optional[List[str | Path]],
    output: Optional[str | Path],
    initial_cwd: Optional[str | Path] = None,
    create: bool = False,
) -> Dict[str, Any]:
    """
    Resolve and validate the workspace directory BEFORE any file/lock creation.
    """
    src_paths = _norm_sources(sources)
    cwd_raw = Path(str(initial_cwd)).expanduser() if (initial_cwd is not None and str(initial_cwd) != "") else Path.cwd()
    _check_raw_leaf_not_symlink(cwd_raw, "Working directory")
    cwd_res = cwd_raw.resolve()

    if output is None or str(output) == "":
        for src in src_paths:
            src_id = _dir_identity(src)
            cwd_id = _dir_identity(cwd_res)
            if (
                cwd_res == src
                or is_subpath(cwd_res, src)
                or (src_id is not None and cwd_id is not None and src_id == cwd_id)
            ):
                raise WorkspaceError(
                    "NEEDS_USER_OUTPUT_DIR",
                    (
                        f"Current working directory '{cwd_res}' is equal to or inside source directory '{src}'. "
                        "Refusing to create any files inside the source folder; please specify a separate output directory."
                    ),
                    {"initial_cwd": str(cwd_res), "source_dir": str(src)},
                )
        cand, needs_excl = _unique_child_candidate(cwd_res, src_paths, allow_reuse_matching_verified=True)
        check_disjoint_from_sources(cand, src_paths)
        if create:
            if needs_excl:
                final_out = _exclusive_mkdir_with_fallback(cwd_res, cand, src_paths)
            else:
                final_out = cand.resolve()
            validate_existing_workspace(final_out, src_paths, check_meta_sources=False, require_verified=False)
        else:
            final_out = cand.resolve() if cand.exists() else cand
        return {
            "actual_output_dir": str(final_out),
            "mode": "default_cwd_subfolder",
            "auto_nested_in_parent": True,
            "reused_existing": not needs_excl,
            "source_dirs": [str(s) for s in src_paths],
        }

    out_raw = Path(str(output)).expanduser()
    _check_raw_leaf_not_symlink(out_raw, "Output directory")
    out_res = out_raw.resolve()

    for src in src_paths:
        src_id = _dir_identity(src)
        out_id = _dir_identity(out_res)
        if (
            out_res == src
            or is_subpath(out_res, src)
            or (src_id is not None and out_id is not None and src_id == out_id)
        ):
            raise WorkspaceError(
                "NEEDS_USER_OUTPUT_DIR",
                f"Output directory '{out_res}' cannot be equal to or inside source directory '{src}'.",
                {"requested_output": str(out_res), "source_dir": str(src)},
            )

    if not out_res.exists():
        check_disjoint_from_sources(out_res, src_paths)
        race_exists = False
        if create:
            out_res.parent.mkdir(parents=True, exist_ok=True)
            _check_raw_leaf_not_symlink(out_res.parent, "Output parent directory")
            p_fd = _open_dir_nofollow(out_res.parent.resolve())
            try:
                try:
                    _fs_mkdir(p_fd, out_res.name, 0o700)
                except FileExistsError:
                    race_exists = True
            finally:
                _close_dir_handle(p_fd)
            if not race_exists:
                validate_existing_workspace(out_res, src_paths, check_meta_sources=False, require_verified=False)
        if not race_exists:
            return {
                "actual_output_dir": str(out_res),
                "mode": "explicit_output",
                "auto_nested_in_parent": False,
                "reused_existing": False,
                "source_dirs": [str(s) for s in src_paths],
            }
        # Re-validate after concurrent creation instead of blindly accepting it
        _check_raw_leaf_not_symlink(out_raw, "Output directory")

    if not out_res.is_dir():
        raise WorkspaceError("OUTPUT_NOT_A_DIRECTORY", f"Output path exists and is not a directory: {out_res}")

    is_empty = not any(out_res.iterdir())
    if not is_empty and has_incomplete_store_trace(out_res):
        raise WorkspaceError(
            "INCOMPLETE_WORKSPACE",
            f"Output directory '{out_res}' contains an incomplete fact store; restore missing core files or choose a new output directory.",
        )
    if is_empty or is_verified_workspace(out_res):
        try:
            check_disjoint_from_sources(out_res, src_paths)
            if create:
                validate_existing_workspace(out_res, src_paths, check_meta_sources=False, require_verified=False)
            return {
                "actual_output_dir": str(out_res),
                "mode": "explicit_output",
                "auto_nested_in_parent": False,
                "reused_existing": not is_empty,
                "source_dirs": [str(s) for s in src_paths],
            }
        except WorkspaceError:
            if not any(is_subpath(s, out_res) for s in src_paths):
                raise

    # Non-empty unrelated directory or ancestor enclosing a source dir -> allocate exclusive child subfolder!
    cand, _ = _unique_child_candidate(out_res, src_paths, allow_reuse_matching_verified=False)
    check_disjoint_from_sources(cand, src_paths)
    if create:
        final_out = _exclusive_mkdir_with_fallback(out_res, cand, src_paths)
        validate_existing_workspace(final_out, src_paths, check_meta_sources=False, require_verified=False)
    else:
        final_out = cand
    return {
        "actual_output_dir": str(final_out),
        "mode": "explicit_parent_nested",
        "auto_nested_in_parent": True,
        "reused_existing": False,
        "source_dirs": [str(s) for s in src_paths],
    }


def validate_existing_workspace(
    out_dir: Path,
    source_dirs: Optional[List[Path]] = None,
    check_meta_sources: bool = True,
    require_verified: bool = True,
) -> Path:
    """
    Validate an existing workspace directory strictly BEFORE creating any lock or file:
    - Exists, non-symlink directory (checked on raw out_dir BEFORE resolve!)
    - Verified workspace identity when require_verified=True (refuses plain/source dirs!)
    - No symlinks along any core relative paths inside out_dir
    - Disjoint from source_dirs and meta.json['source_dirs']
    """
    if out_dir.is_symlink():
        raise WorkspaceError("SYMLINK_FORBIDDEN", f"Workspace directory cannot be a symlink: {out_dir}")
    if not out_dir.exists():
        raise WorkspaceError("WORKSPACE_NOT_FOUND", f"Workspace directory does not exist: {out_dir}")
    if not out_dir.is_dir():
        raise WorkspaceError("OUTPUT_NOT_A_DIRECTORY", f"Workspace path is not a directory: {out_dir}")

    out_res = out_dir.resolve()
    for rel in CORE_RELATIVE_PATHS:
        assert_no_symlink_chain(out_res, rel)

    if require_verified and not is_verified_workspace(out_res):
        raise WorkspaceError(
            "UNVERIFIED_WORKSPACE",
            f"Directory '{out_res}' is not a verified {SUITE_NAME} workspace; refusing to create lock or store files.",
        )

    combined_sources: List[Path] = list(source_dirs or [])
    if check_meta_sources and (out_res / "meta.json").exists():
        meta = json.loads(read_text_nofollow(out_res, "meta.json"))
        if not isinstance(meta, dict):
            raise WorkspaceError("INVALID_WORKSPACE", "meta.json is malformed.")
        combined_sources.extend(_norm_sources(meta.get("source_dirs", [])))
    if combined_sources:
        check_disjoint_from_sources(out_res, combined_sources)
    return out_res


_LOCK_STATE_MU = threading.Lock()
_HELD_LOCK_MODES: Dict[Tuple[int, int, int], List[str]] = {}


@contextlib.contextmanager
def store_lock(out_dir: Path, require_verified: bool = True, shared: bool = False) -> Iterator[None]:
    """
    Acquire POSIX flock on <out_dir>/.store.lock safely via pinned dir_fd + O_NOFOLLOW.
    - Never runs before workspace identity is validated when require_verified=True.
    - Supports per-thread reentrancy cleanly (same thread holding LOCK_EX can re-enter LOCK_SH/LOCK_EX
      without self-deadlock), while distinct threads/processes serialize on separate flock descriptors.
    - When shared=True and require_verified=True, requires existing .store.lock (never runs locklessly).
    """
    out_res = validate_existing_workspace(out_dir, check_meta_sources=False, require_verified=require_verified)
    assert_no_symlink_chain(out_res, ".store.lock")
    out_fd = _open_dir_nofollow(out_res)
    tid = threading.get_ident()
    req_mode = "SH" if shared else "EX"
    held_key: Optional[Tuple[int, int, int]] = None
    fd: Optional[int] = None
    flocked = False
    try:
        if shared:
            try:
                fd = open_nofollow_regular(Path(".store.lock"), os.O_RDONLY, dir_fd=out_fd)
            except FileNotFoundError:
                if require_verified:
                    raise WorkspaceError(
                        "STORE_LOCK_MISSING",
                        f"Required .store.lock missing in verified workspace '{out_res}'.",
                    )
                yield
                return
        else:
            fd = open_nofollow_regular(Path(".store.lock"), os.O_CREAT | os.O_RDWR, 0o600, dir_fd=out_fd)

        l_st = os.fstat(fd)
        for core_rel in ("meta.json", "facts.jsonl", "user_decisions.json", ".store_txn.json"):
            cp = out_res / core_rel
            if cp.exists() and not cp.is_symlink():
                c_st = cp.lstat()
                if (l_st.st_dev, l_st.st_ino) == (c_st.st_dev, c_st.st_ino):
                    raise WorkspaceError("HARDLINK_FORBIDDEN", f".store.lock aliases {core_rel}")

        key = (tid, l_st.st_dev, l_st.st_ino)
        reentrant = False
        with _LOCK_STATE_MU:
            stack = _HELD_LOCK_MODES.get(key, [])
            if stack:
                if "EX" in stack or req_mode == "SH":
                    reentrant = True
                    stack.append(req_mode)
                else:
                    raise WorkspaceError("LOCK_UPGRADE_FORBIDDEN", "Cannot upgrade shared lock to exclusive in same thread.")

        if reentrant:
            os.close(fd)
            fd = None
            held_key = key
            try:
                yield
            finally:
                with _LOCK_STATE_MU:
                    st_list = _HELD_LOCK_MODES.get(held_key, [])
                    if st_list:
                        st_list.pop()
                        if not st_list:
                            _HELD_LOCK_MODES.pop(held_key, None)
            return

        if fcntl is not None:
            fcntl.flock(fd, fcntl.LOCK_SH if shared else fcntl.LOCK_EX)
        else:
            # Windows byte-range lock on byte 0 via msvcrt.locking
            if not shared and os.fstat(fd).st_size == 0:
                os.lseek(fd, 0, os.SEEK_SET)
                os.write(fd, b"\0")
            for _ in range(120):
                try:
                    os.lseek(fd, 0, os.SEEK_SET)
                    msvcrt.locking(fd, msvcrt.LK_NBLCK, 1)
                    break
                except OSError:
                    time.sleep(0.05)
            else:
                os.lseek(fd, 0, os.SEEK_SET)
                msvcrt.locking(fd, msvcrt.LK_LOCK, 1)
        flocked = True
        held_key = key
        with _LOCK_STATE_MU:
            _HELD_LOCK_MODES.setdefault(key, []).append(req_mode)
        yield
    finally:
        if flocked and held_key is not None:
            with _LOCK_STATE_MU:
                st_list = _HELD_LOCK_MODES.get(held_key, [])
                if st_list:
                    st_list.pop()
                    if not st_list:
                        _HELD_LOCK_MODES.pop(held_key, None)
            try:
                if fcntl is not None:
                    fcntl.flock(fd, fcntl.LOCK_UN)
                else:
                    os.lseek(fd, 0, os.SEEK_SET)
                    msvcrt.locking(fd, msvcrt.LK_UNLCK, 1)
            except OSError:
                pass
        if fd is not None:
            try:
                os.close(fd)
            except OSError:
                pass
        _close_dir_handle(out_fd)


def safe_atomic_write(
    out_dir: Path,
    rel_path: str,
    content: str,
    encoding: str = "utf-8",
    mode: int = 0o600,
    excl_new: bool = False,
    expected_dev_ino: Optional[Tuple[int, int]] = None,
    expected_sha256: Optional[str] = None,
    expected_mtime_ns: Optional[int] = None,
    before_write: Optional[Callable[[str, int, int], None]] = None,
) -> Dict[str, Any]:
    """
    Atomically write a text file strictly inside out_dir using pinned dir_fd at every step:
    - Refuses symlinks along rel_path or target parent
    - Creates exclusive empty temp file via dir_fd + O_EXCL + O_NOFOLLOW
    - If before_write is provided, invokes before_write(tmp_rel, tmp_dev, tmp_ino) BEFORE writing any content
    - When excl_new=True, links exclusively (EEXIST if any target appeared; ATOMIC_EXCL_UNSUPPORTED if link unsupported)
    - When expected_dev_ino/expected_sha256 is given, re-verifies target inode, mtime_ns, and sha256 right before os.replace
    - Unlinks temp file via dir_fd on any failure
    """
    out_res = validate_existing_workspace(out_dir, check_meta_sources=False, require_verified=False)
    rel = Path(rel_path)
    if rel.is_absolute() or ".." in rel.parts or not rel.parts:
        raise WorkspaceError("PATH_ESCAPE_FORBIDDEN", f"Invalid relative write target: {rel_path}")
    assert_no_symlink_chain(out_res, rel_path)

    parent_fd = _open_dir_chain_nofollow(out_res, rel.parts[:-1], create=True, mode=0o700)
    tmp_name = f".tmp_{os.getpid()}_{uuid.uuid4().hex[:8]}"
    tmp_rel = (rel.parent / tmp_name).as_posix() if rel.parent != Path(".") else tmp_name
    created_tmp = False
    try:
        try:
            t_st = _fs_stat(parent_fd, rel.name)
            if stat.S_ISLNK(t_st.st_mode):
                raise WorkspaceError("SYMLINK_FORBIDDEN", f"Target cannot be a symlink: {rel_path}")
            if stat.S_ISDIR(t_st.st_mode):
                raise WorkspaceError("IS_A_DIRECTORY", f"Cannot overwrite directory with file: {rel_path}")
            if excl_new:
                raise WorkspaceError("TARGET_ALREADY_EXISTS", f"Target already exists (excl_new): {rel_path}")
            if expected_dev_ino is not None and (t_st.st_dev, t_st.st_ino) != expected_dev_ino:
                raise WorkspaceError("MANAGED_FILE_CHANGED", f"Target changed outside managed state: {rel_path}")
            if expected_mtime_ns is not None and t_st.st_mtime_ns != expected_mtime_ns:
                raise WorkspaceError("MANAGED_FILE_CHANGED", f"Target mtime changed outside managed state: {rel_path}")
        except FileNotFoundError:
            if expected_dev_ino is not None or expected_sha256 is not None:
                raise WorkspaceError("MANAGED_FILE_CHANGED", f"Expected managed file disappeared: {rel_path}")

        fd = _fs_open_file(parent_fd, tmp_name, os.O_CREAT | os.O_EXCL | os.O_RDWR, mode)
        created_tmp = True
        tmp_st = os.fstat(fd)
        tmp_dev_ino = (tmp_st.st_dev, tmp_st.st_ino)
        wrapped = False
        try:
            _fs_chmod(fd, mode)
            if before_write is not None:
                before_write(tmp_rel, tmp_dev_ino[0], tmp_dev_ino[1])
            with os.fdopen(fd, "w", encoding=encoding, newline="") as fh:
                wrapped = True
                fh.write(content)
                fh.flush()
                os.fsync(fh.fileno())
        except Exception:
            if not wrapped:
                try:
                    os.close(fd)
                except OSError:
                    pass
            raise

        if excl_new:
            try:
                _fs_link_excl(parent_fd, tmp_name, parent_fd, rel.name)
                try:
                    _fs_unlink(parent_fd, tmp_name)
                except FileNotFoundError:
                    pass
                created_tmp = False
            except FileExistsError as exc:
                raise WorkspaceError("TARGET_ALREADY_EXISTS", f"Target appeared before publish: {rel_path}") from exc
            except OSError as exc:
                raise WorkspaceError(
                    "ATOMIC_EXCL_UNSUPPORTED",
                    f"Atomic exclusive file creation unsupported for '{rel_path}': {exc}",
                ) from exc
        else:
            pre_fd: Optional[int] = None
            try:
                try:
                    t_st2 = _fs_stat(parent_fd, rel.name)
                except FileNotFoundError:
                    if expected_dev_ino is not None or expected_sha256 is not None:
                        raise WorkspaceError("MANAGED_FILE_CHANGED", f"Expected managed file disappeared before replace: {rel_path}")
                    t_st2 = None

                if t_st2 is not None:
                    if stat.S_ISLNK(t_st2.st_mode):
                        raise WorkspaceError("SYMLINK_FORBIDDEN", f"Target became a symlink before replace: {rel_path}")
                    if stat.S_ISDIR(t_st2.st_mode):
                        raise WorkspaceError("IS_A_DIRECTORY", f"Target became a directory: {rel_path}")
                    if expected_dev_ino is not None or expected_sha256 is not None or expected_mtime_ns is not None:
                        pre_fd = open_nofollow_regular(Path(rel.name), os.O_RDONLY, dir_fd=parent_fd)
                        pre_st = os.fstat(pre_fd)
                        if expected_dev_ino is not None and (pre_st.st_dev, pre_st.st_ino) != expected_dev_ino:
                            raise WorkspaceError("MANAGED_FILE_CHANGED", f"Target inode changed before replace: {rel_path}")
                        if expected_mtime_ns is not None and pre_st.st_mtime_ns != expected_mtime_ns:
                            raise WorkspaceError("MANAGED_FILE_CHANGED", f"Target mtime changed before replace: {rel_path}")
                        if expected_sha256 is not None:
                            chunks: List[bytes] = []
                            while True:
                                chunk = os.read(pre_fd, 65536)
                                if not chunk:
                                    break
                                chunks.append(chunk)
                            if sha256_bytes(b"".join(chunks)) != expected_sha256:
                                raise WorkspaceError("MANAGED_FILE_CHANGED", f"Target contents edited in-place before replace: {rel_path}")

                # Windows os.replace fails with PermissionError if target fd is still open
                if pre_fd is not None:
                    try:
                        os.close(pre_fd)
                    except OSError:
                        pass
                    pre_fd = None
                _fs_replace(parent_fd, tmp_name, parent_fd, rel.name)
                created_tmp = False
            finally:
                if pre_fd is not None:
                    try:
                        os.close(pre_fd)
                    except OSError:
                        pass

        st_final = _fs_stat(parent_fd, rel.name)
        if not stat.S_ISREG(st_final.st_mode):
            raise WorkspaceError("SYMLINK_FORBIDDEN", f"Replaced target is not a regular file: {rel_path}")
        if (st_final.st_dev, st_final.st_ino) != tmp_dev_ino:
            raise WorkspaceError(
                "MANAGED_FILE_CHANGED",
                f"Target inode swapped after install before stat verification (expected {tmp_dev_ino}, got {(st_final.st_dev, st_final.st_ino)}): {rel_path}",
            )
        return {
            "rel_path": rel.as_posix(),
            "sha256": sha256_bytes(content.encode(encoding)),
            "dev": st_final.st_dev,
            "ino": st_final.st_ino,
            "mtime_ns": st_final.st_mtime_ns,
            "size": st_final.st_size,
        }
    except Exception:
        if created_tmp:
            try:
                _fs_unlink(parent_fd, tmp_name)
            except OSError:
                pass
        raise
    finally:
        _close_dir_handle(parent_fd)


def _load_json_safe(out_dir: Path, rel_path: str, default: Any) -> Any:
    target = assert_no_symlink_chain(out_dir, rel_path)
    if not target.exists():
        return default
    return json.loads(read_text_nofollow(out_dir, rel_path))


def load_managed_registry(out_dir: Path) -> Dict[str, Any]:
    data = _load_json_safe(out_dir, MANAGED_REGISTRY_REL, {"files": {}, "orphaned_temps": []})
    if not isinstance(data, dict) or not isinstance(data.get("files"), dict):
        return {"files": {}, "orphaned_temps": []}
    if not isinstance(data.get("orphaned_temps"), list):
        data["orphaned_temps"] = []
    return data


def save_managed_registry(out_dir: Path, reg: Dict[str, Any]) -> None:
    safe_atomic_write(out_dir, MANAGED_REGISTRY_REL, json.dumps(reg, ensure_ascii=False, indent=2))


def record_managed_entry(reg: Dict[str, Any], write_info: Dict[str, Any], kind: str) -> None:
    reg.setdefault("files", {})[write_info["rel_path"]] = {
        "kind": kind,
        "sha256": write_info["sha256"],
        "dev": write_info["dev"],
        "ino": write_info["ino"],
        "mtime_ns": write_info.get("mtime_ns"),
        "size": write_info.get("size"),
        "recorded_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }


def is_managed_file_intact(out_dir: Path, rel_path: str, reg: Dict[str, Any]) -> bool:
    """Verify file exists as a regular non-symlink file inside out_dir matching managed registry."""
    meta = reg.get("files", {}).get(rel_path)
    if not isinstance(meta, dict):
        return False
    if meta.get("dev") is None or meta.get("ino") is None:
        return False
    rel = Path(rel_path)
    if rel.is_absolute() or ".." in rel.parts or not rel.parts:
        return False
    try:
        assert_no_symlink_chain(out_dir, rel_path)
        parent_fd = _open_dir_chain_nofollow(out_dir.resolve(), rel.parts[:-1], create=False)
    except (WorkspaceError, FileNotFoundError):
        return False
    try:
        fd = open_nofollow_regular(Path(rel.name), os.O_RDONLY, dir_fd=parent_fd)
        with os.fdopen(fd, "rb") as fh:
            st = os.fstat(fh.fileno())
            if (st.st_dev, st.st_ino) != (meta["dev"], meta["ino"]):
                return False
            if meta.get("mtime_ns") is not None and st.st_mtime_ns != meta["mtime_ns"]:
                return False
            if meta.get("size") is not None and st.st_size != meta["size"]:
                return False
            data = fh.read()
        return sha256_bytes(data) == meta.get("sha256")
    except (OSError, WorkspaceError):
        return False
    finally:
        _close_dir_handle(parent_fd)


def safe_unlink_managed(out_dir: Path, rel_path: str, reg: Dict[str, Any]) -> bool:
    """
    Safely unlink a file inside out_dir/.cache via pinned dir_fd ONLY if:
    - Registered in managed_files.json with explicit (dev, ino)
    - Strictly inside .cache/ with no symlinks
    - Opened regular non-symlink fd STILL open during stat-check & os.unlink matches (dev, ino, mtime_ns, size) & sha256
    """
    files_map = reg.get("files", {})
    meta = files_map.get(rel_path)
    if not isinstance(meta, dict):
        return False
    if meta.get("dev") is None or meta.get("ino") is None:
        return False

    rel = Path(rel_path)
    if rel.is_absolute() or ".." in rel.parts or not rel.parts or rel.parts[0] != ".cache":
        return False

    try:
        assert_no_symlink_chain(out_dir, rel_path)
        parent_fd = _open_dir_chain_nofollow(out_dir.resolve(), rel.parts[:-1], create=False)
    except (WorkspaceError, FileNotFoundError):
        return False

    fd: Optional[int] = None
    try:
        try:
            fd = open_nofollow_regular(Path(rel.name), os.O_RDONLY, dir_fd=parent_fd)
        except FileNotFoundError:
            _preserve_meta_temp_before_drop(reg, meta, rel_path, parent_fd, rel.parent)
            files_map.pop(rel_path, None)
            return False
        except (WorkspaceError, OSError):
            return False

        st = os.fstat(fd)
        if (st.st_dev, st.st_ino) != (meta["dev"], meta["ino"]):
            return False
        if meta.get("mtime_ns") is not None and st.st_mtime_ns != meta["mtime_ns"]:
            return False
        if meta.get("size") is not None and st.st_size != meta["size"]:
            return False
        chunks: List[bytes] = []
        while True:
            chunk = os.read(fd, 65536)
            if not chunk:
                break
            chunks.append(chunk)
        if sha256_bytes(b"".join(chunks)) != meta.get("sha256"):
            return False

        # Re-verify target via pinned parent_fd before unlinking
        st_pre = _fs_stat(parent_fd, rel.name)
        if (
            not stat.S_ISREG(st_pre.st_mode)
            or (st_pre.st_dev, st_pre.st_ino, st_pre.st_mtime_ns, st_pre.st_size) != (st.st_dev, st.st_ino, st.st_mtime_ns, st.st_size)
        ):
            return False
        if fd is not None and IS_WINDOWS:
            try:
                os.close(fd)
            except OSError:
                pass
            fd = None
        _fs_unlink(parent_fd, rel.name)
        _preserve_meta_temp_before_drop(reg, meta, rel_path, parent_fd, rel.parent)
        files_map.pop(rel_path, None)
        return True
    finally:
        if fd is not None:
            try:
                os.close(fd)
            except OSError:
                pass
        _close_dir_handle(parent_fd)


def _enqueue_orphan_temp(reg: Dict[str, Any], meta: Dict[str, Any], target_rel: str, status: str) -> bool:
    """Persist an unresolved io_error/mismatch temp file into reg['orphaned_temps'] before clearing files[target_rel]."""
    tmp_rel = str(meta.get("pending_tmp_rel", ""))
    if not tmp_rel or status not in ("io_error", "mismatch"):
        return False
    orphans = reg.setdefault("orphaned_temps", [])
    for existing in orphans:
        if isinstance(existing, dict) and existing.get("tmp_rel") == tmp_rel and existing.get("target_rel") == target_rel:
            existing["status"] = status
            return True
    orphans.append({
        "tmp_rel": tmp_rel,
        "dev": meta.get("pending_tmp_dev"),
        "ino": meta.get("pending_tmp_ino"),
        "sha256": str(meta.get("pending_sha256", "")),
        "target_rel": target_rel,
        "status": status,
        "recorded_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    })
    return True


def _preserve_meta_temp_before_drop(
    reg: Dict[str, Any],
    meta: Dict[str, Any],
    target_rel: str,
    parent_fd: Optional[int] = None,
    parent_rel: Optional[Path] = None,
) -> None:
    tmp_rel = str(meta.get("pending_tmp_rel", ""))
    if not tmp_rel:
        return
    if parent_fd is not None and parent_rel is not None:
        st = _unlink_verified_pending_tmp(
            parent_fd,
            parent_rel,
            tmp_rel,
            meta.get("pending_tmp_dev"),
            meta.get("pending_tmp_ino"),
            str(meta.get("pending_sha256", "")),
        )
    else:
        note = str(meta.get("pending_cleanup_note", ""))
        st = "mismatch" if note.startswith("mismatch:") else "io_error"
    if st in ("io_error", "mismatch"):
        _enqueue_orphan_temp(reg, meta, target_rel, st)


def _clear_managed_pending_fields(meta: Dict[str, Any]) -> None:
    for k in ("pending_sha256", "pending_tmp_rel", "pending_tmp_dev", "pending_tmp_ino", "pending_cleanup_note"):
        meta.pop(k, None)


def _unlink_verified_pending_tmp(
    parent_fd: int,
    parent_rel: Path,
    pend_tmp_rel: str,
    pend_dev: Optional[int],
    pend_ino: Optional[int],
    pend_sha: str,
) -> str:
    """
    Attempt verified cleanup of leftover .tmp_* file.
    Returns:
    - "absent": no file present at pend_tmp_rel
    - "cleaned": unlinked regular file matching exact parent dir, .tmp_*, (pend_dev, pend_ino), and empty/pend_sha
    - "io_error": transient OSError prevented inspection/unlink (caller MUST retain pending entry for retry)
    - "mismatch": path is invalid, inode changed, or partial/unrecognized content (caller MUST retain pending entry & report)
    """
    if not pend_tmp_rel or pend_dev is None or pend_ino is None:
        return "mismatch"
    sp = Path(pend_tmp_rel)
    if sp.is_absolute() or ".." in sp.parts or sp.parent != parent_rel or not sp.name.startswith(".tmp_"):
        return "mismatch"
    tfd: Optional[int] = None
    try:
        try:
            tfd = open_nofollow_regular(Path(sp.name), os.O_RDONLY, dir_fd=parent_fd)
        except FileNotFoundError:
            return "absent"
        except WorkspaceError:
            return "mismatch"
        except OSError:
            return "io_error"

        tst = os.fstat(tfd)
        if (tst.st_dev, tst.st_ino) != (pend_dev, pend_ino):
            return "mismatch"
        chunks: List[bytes] = []
        while True:
            ch = os.read(tfd, 65536)
            if not ch:
                break
            chunks.append(ch)
        t_sha = sha256_bytes(b"".join(chunks))
        if t_sha not in (sha256_bytes(b""), pend_sha):
            return "mismatch"
        st_pre = _fs_stat(parent_fd, sp.name)
        if (st_pre.st_dev, st_pre.st_ino, st_pre.st_mtime_ns, st_pre.st_size) != (tst.st_dev, tst.st_ino, tst.st_mtime_ns, tst.st_size):
            return "mismatch"
        if tfd is not None and IS_WINDOWS:
            try:
                os.close(tfd)
            except OSError:
                pass
            tfd = None
        _fs_unlink(parent_fd, sp.name)
        return "cleaned"
    except OSError:
        return "io_error"
    finally:
        if tfd is not None:
            try:
                os.close(tfd)
            except OSError:
                pass


def reconcile_pending_managed_files(out_dir: Path, reg: Optional[Dict[str, Any]] = None) -> Tuple[Dict[str, Any], bool]:
    """
    Reconcile any 'pending_sha256' entries in managed_files.json left by a crash between
    exclusive temp file creation, content write, and finalizing managed_files.json.
    - Adopts target ONLY when live target's (st_dev, st_ino) == (pending_tmp_dev, pending_tmp_ino)
      AND live sha256 == pending_sha256 (never adopts external user files even with matching content!).
    - Retains pending entry whenever temp cleanup fails ('io_error') or has partial/unconfirmed
      content ('mismatch'), recording pending_cleanup_note with exact path so nothing is lost.
    """
    out_res = validate_existing_workspace(out_dir, check_meta_sources=False, require_verified=False)
    if reg is None:
        reg = load_managed_registry(out_res)
    files_map = reg.setdefault("files", {})
    orphans = reg.setdefault("orphaned_temps", [])
    changed = False

    # Step 0: Retry cleanup of any previously retained orphaned temp files
    kept_orphans: List[Dict[str, Any]] = []
    for o_item in list(orphans):
        if not isinstance(o_item, dict) or not o_item.get("tmp_rel"):
            changed = True
            continue
        t_rel_s = str(o_item["tmp_rel"])
        t_p = Path(t_rel_s)
        tgt_rel_s = str(o_item.get("target_rel", ""))
        if not tgt_rel_s:
            if o_item.get("status") != "mismatch":
                o_item["status"] = "mismatch"
                changed = True
            kept_orphans.append(o_item)
            continue
        tgt_p = Path(tgt_rel_s)
        if (
            t_p.is_absolute()
            or tgt_p.is_absolute()
            or ".." in t_p.parts
            or ".." in tgt_p.parts
            or not t_p.parts
            or not tgt_p.parts
            or t_p.parent != tgt_p.parent
            or not t_p.name.startswith(".tmp_")
        ):
            if o_item.get("status") != "mismatch":
                o_item["status"] = "mismatch"
                changed = True
            kept_orphans.append(o_item)
            continue
        try:
            assert_no_symlink_chain(out_res, tgt_rel_s)
            assert_no_symlink_chain(out_res, t_rel_s)
            o_pfd = _open_dir_chain_nofollow(out_res, tgt_p.parts[:-1], create=False)
        except FileNotFoundError:
            changed = True
            continue
        except WorkspaceError:
            if o_item.get("status") != "mismatch":
                o_item["status"] = "mismatch"
                changed = True
            kept_orphans.append(o_item)
            continue
        except OSError:
            if o_item.get("status") != "io_error":
                o_item["status"] = "io_error"
                changed = True
            kept_orphans.append(o_item)
            continue
        try:
            ost = _unlink_verified_pending_tmp(
                o_pfd,
                tgt_p.parent,
                t_rel_s,
                o_item.get("dev"),
                o_item.get("ino"),
                str(o_item.get("sha256", "")),
            )
            if ost in ("cleaned", "absent"):
                changed = True
            else:
                if o_item.get("status") != ost:
                    o_item["status"] = ost
                    changed = True
                kept_orphans.append(o_item)
        finally:
            _close_dir_handle(o_pfd)
    if len(kept_orphans) != len(orphans):
        reg["orphaned_temps"] = kept_orphans
        changed = True

    for rel_path in list(files_map.keys()):
        meta = files_map.get(rel_path)
        if not isinstance(meta, dict) or not meta.get("pending_sha256"):
            continue
        pend_sha = str(meta["pending_sha256"])
        pend_tmp_rel = str(meta.get("pending_tmp_rel", ""))
        pend_dev = meta.get("pending_tmp_dev")
        pend_ino = meta.get("pending_tmp_ino")
        rel = Path(rel_path)
        if rel.is_absolute() or ".." in rel.parts or not rel.parts:
            continue
        try:
            assert_no_symlink_chain(out_res, rel_path)
            parent_fd = _open_dir_chain_nofollow(out_res, rel.parts[:-1], create=False)
        except FileNotFoundError:
            if not pend_tmp_rel:
                if meta.get("dev") is None:
                    files_map.pop(rel_path, None)
                else:
                    _clear_managed_pending_fields(meta)
                changed = True
            continue
        except WorkspaceError:
            continue
        except OSError:
            continue
        try:
            tmp_status = _unlink_verified_pending_tmp(parent_fd, rel.parent, pend_tmp_rel, pend_dev, pend_ino, pend_sha)
            try:
                fd = open_nofollow_regular(Path(rel.name), os.O_RDONLY, dir_fd=parent_fd)
            except FileNotFoundError:
                if tmp_status in ("cleaned", "absent"):
                    if meta.get("dev") is None:
                        files_map.pop(rel_path, None)
                    else:
                        _clear_managed_pending_fields(meta)
                    changed = True
                else:
                    note = f"{tmp_status}:{pend_tmp_rel}"
                    if meta.get("pending_cleanup_note") != note:
                        meta["pending_cleanup_note"] = note
                        changed = True
                continue
            except (WorkspaceError, OSError):
                continue
            with os.fdopen(fd, "rb") as fh:
                st = os.fstat(fh.fileno())
                live_sha = sha256_bytes(fh.read())

            if pend_dev is not None and pend_ino is not None and (st.st_dev, st.st_ino) == (pend_dev, pend_ino) and live_sha == pend_sha:
                if tmp_status in ("io_error", "mismatch"):
                    _enqueue_orphan_temp(reg, meta, rel_path, tmp_status)
                meta["sha256"] = live_sha
                meta["dev"] = st.st_dev
                meta["ino"] = st.st_ino
                meta["mtime_ns"] = st.st_mtime_ns
                meta["size"] = st.st_size
                _clear_managed_pending_fields(meta)
                changed = True
            elif tmp_status in ("cleaned", "absent"):
                if meta.get("dev") is not None and (st.st_dev, st.st_ino) == (meta["dev"], meta["ino"]) and live_sha == meta.get("sha256"):
                    _clear_managed_pending_fields(meta)
                else:
                    # External/user file (same hash or not, different inode!) -> NEVER adopt!
                    if meta.get("dev") is None:
                        files_map.pop(rel_path, None)
                    else:
                        _clear_managed_pending_fields(meta)
                changed = True
            else:
                _enqueue_orphan_temp(reg, meta, rel_path, tmp_status)
                if meta.get("dev") is not None and (st.st_dev, st.st_ino) == (meta["dev"], meta["ino"]) and live_sha == meta.get("sha256"):
                    _clear_managed_pending_fields(meta)
                else:
                    if meta.get("dev") is None:
                        files_map.pop(rel_path, None)
                    else:
                        _clear_managed_pending_fields(meta)
                changed = True
        except (WorkspaceError, OSError):
            pass
        finally:
            _close_dir_handle(parent_fd)

    if changed:
        save_managed_registry(out_res, reg)
    return reg, changed


def write_managed_file(
    out_dir: Path,
    rel_path: str,
    content: str,
    kind: str,
    encoding: str = "utf-8",
    mode: int = 0o600,
    allow_existing_managed: bool = True,
    reg: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """
    Crash-safe write of a managed cache file inside out_dir:
    1) Reconciles any prior pending entries (verifying temp inodes and cleaning orphaned .tmp_* files).
    2) Verifies target doesn't collide with user/unowned files (OVERWRITE_FORBIDDEN).
    3) Inside safe_atomic_write, exclusively creates empty .tmp_* and runs before_write callback BEFORE
       writing content bytes so pending_tmp_rel + (pending_tmp_dev, pending_tmp_ino) + pending_sha256
       are persisted to managed_files.json prior to any content hitting disk.
    4) If installation raises midway, reconciles rather than blindly rolling back so an already-installed
       file matching temp inode retains ownership instead of flipping to unowned.
    5) Finalizes managed_files.json with live dev/ino/mtime_ns/size/sha256.
    """
    out_res = validate_existing_workspace(out_dir, check_meta_sources=False, require_verified=False)
    reg, _ = reconcile_pending_managed_files(out_res, reg)
    target_p = assert_no_symlink_chain(out_res, rel_path)
    content_sha = sha256_bytes(content.encode(encoding))
    files_map = reg.setdefault("files", {})

    existing_entry = None
    if target_p.exists():
        if not allow_existing_managed:
            raise WorkspaceError("TARGET_ALREADY_EXISTS", f"Managed slot already occupied: {rel_path}")
        meta = files_map.get(rel_path)
        if not isinstance(meta, dict) or meta.get("kind") != kind or not is_managed_file_intact(out_res, rel_path, reg):
            raise WorkspaceError(
                "OVERWRITE_FORBIDDEN",
                f"Existing '{rel_path}' is not an intact {kind} managed file; refusing to overwrite.",
            )
        if meta.get("sha256") == content_sha:
            return {
                "rel_path": rel_path,
                "sha256": content_sha,
                "dev": meta["dev"],
                "ino": meta["ino"],
                "mtime_ns": meta.get("mtime_ns"),
                "size": meta.get("size"),
            }
        existing_entry = dict(meta)

    def _persist_temp_intent(tmp_rel: str, tmp_dev: int, tmp_ino: int) -> None:
        prev_meta = files_map.get(rel_path)
        if isinstance(prev_meta, dict) and prev_meta.get("pending_tmp_rel"):
            _preserve_meta_temp_before_drop(reg, prev_meta, rel_path)
        files_map[rel_path] = {
            "kind": kind,
            "sha256": existing_entry.get("sha256", "") if existing_entry else "",
            "dev": existing_entry.get("dev") if existing_entry else None,
            "ino": existing_entry.get("ino") if existing_entry else None,
            "mtime_ns": existing_entry.get("mtime_ns") if existing_entry else None,
            "size": existing_entry.get("size") if existing_entry else None,
            "pending_sha256": content_sha,
            "pending_tmp_rel": tmp_rel,
            "pending_tmp_dev": tmp_dev,
            "pending_tmp_ino": tmp_ino,
            "recorded_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        save_managed_registry(out_res, reg)

    try:
        if existing_entry is not None:
            winfo = safe_atomic_write(
                out_res,
                rel_path,
                content,
                encoding=encoding,
                mode=mode,
                expected_dev_ino=(int(existing_entry["dev"]), int(existing_entry["ino"])),
                expected_sha256=existing_entry.get("sha256"),
                expected_mtime_ns=existing_entry.get("mtime_ns"),
                before_write=_persist_temp_intent,
            )
        else:
            winfo = safe_atomic_write(
                out_res,
                rel_path,
                content,
                encoding=encoding,
                mode=mode,
                excl_new=True,
                before_write=_persist_temp_intent,
            )
    except Exception:
        try:
            reconcile_pending_managed_files(out_res, reg)
        except Exception:
            pass
        raise

    record_managed_entry(reg, winfo, kind=kind)
    save_managed_registry(out_res, reg)
    return winfo


def load_releases_registry(out_dir: Path) -> Dict[str, Any]:
    data = _load_json_safe(out_dir, RELEASES_REGISTRY_REL, {"releases": []})
    if not isinstance(data, dict) or not isinstance(data.get("releases"), list):
        return {"releases": []}
    return data


def save_releases_registry(out_dir: Path, data: Dict[str, Any]) -> None:
    safe_atomic_write(out_dir, RELEASES_REGISTRY_REL, json.dumps(data, ensure_ascii=False, indent=2))


def _cleanup_staging_rel(out_res: Path, staging_rel: str, expected_hashes: Dict[str, str]) -> bool:
    """
    Safely clean ONLY hash-verified expected deliverable files inside a specific stg_* staging dir.
    Returns True if staging dir was cleanly removed or absent; False if extra/modified files were kept untouched.
    """
    if not staging_rel:
        return True
    sp = Path(staging_rel)
    if (
        sp.is_absolute()
        or ".." in sp.parts
        or len(sp.parts) != 3
        or sp.parts[:2] != (".cache", "tmp_releases")
        or not sp.name.startswith("stg_")
    ):
        return False
    try:
        target = assert_no_symlink_chain(out_res, staging_rel)
    except Exception:
        return False
    if not target.exists():
        return True
    if target.is_symlink() or not target.is_dir():
        return False

    try:
        stg_root_fd = _open_dir_chain_nofollow(out_res, (".cache", "tmp_releases"), create=False)
    except (WorkspaceError, FileNotFoundError):
        return False

    kept_extra = False
    stg_fd: Any = None
    try:
        stg_fd = _fs_open_dir_child(stg_root_fd, sp.name)
        for child in list(target.iterdir()):
            fname = child.name
            if _is_reparse_or_symlink(child) or not child.is_file() or fname not in expected_hashes:
                kept_extra = True
                continue
            cfd: Optional[int] = None
            try:
                cfd = open_nofollow_regular(Path(fname), os.O_RDONLY, dir_fd=stg_fd)
                chunks: List[bytes] = []
                while True:
                    ch = os.read(cfd, 65536)
                    if not ch:
                        break
                    chunks.append(ch)
                if sha256_bytes(b"".join(chunks)) != expected_hashes[fname]:
                    kept_extra = True
                    continue
                st_c = os.fstat(cfd)
                st_pre = _fs_stat(stg_fd, fname)
                if (st_pre.st_dev, st_pre.st_ino, st_pre.st_mtime_ns) == (st_c.st_dev, st_c.st_ino, st_c.st_mtime_ns):
                    if IS_WINDOWS and cfd is not None:
                        os.close(cfd)
                        cfd = None
                    _fs_unlink(stg_fd, fname)
                else:
                    kept_extra = True
            except Exception:
                kept_extra = True
            finally:
                if cfd is not None:
                    try:
                        os.close(cfd)
                    except OSError:
                        pass
        _close_dir_handle(stg_fd)
        stg_fd = None
        if not kept_extra and not any(target.iterdir()):
            _fs_rmdir(stg_root_fd, sp.name)
            return True
        return False
    except Exception:
        return False
    finally:
        if stg_fd is not None:
            _close_dir_handle(stg_fd)
        _close_dir_handle(stg_root_fd)


def recover_unfinalized_releases(out_dir: Path) -> None:
    """
    Reconcile any 'staging' or 'publishing' entries in releases.json left by an interrupted release publish:
    - If all expected files exist intact inside rel_dir, finalize to 'published'.
    - If rel_dir verification hits a transient io_error during 'publishing', keep status='publishing'
      (NOT revoked!) so a future retry can finalize once storage recovers.
    - Otherwise clean ONLY verified expected files inside staging_rel (preserving unknown/extra files)
      and mark as 'failed'/'revoked' so it can never be reused or trusted.
    """
    out_res = validate_existing_workspace(out_dir, check_meta_sources=False, require_verified=False)
    reg = load_releases_registry(out_res)
    changed = False
    for r in reg.get("releases", []):
        st_name = r.get("status")
        if st_name in ("staging", "publishing"):
            rel_state, _ = _verify_release_files_state(out_res, str(r.get("rel_dir", "")), r.get("file_hashes", {}))
            if rel_state == "intact":
                r["status"] = "published"
                r.pop("staging_rel", None)
                changed = True
            elif st_name == "publishing" and rel_state == "io_error":
                # Keep 'publishing' without marking revoked on transient I/O errors
                continue
            else:
                cleaned_all = _cleanup_staging_rel(out_res, str(r.get("staging_rel", "")), r.get("file_hashes", {}))
                r["status"] = "failed"
                r["revoked"] = True
                r["revoked_reason"] = "interrupted_publish" if cleaned_all else "interrupted_publish_kept_extra_files"
                changed = True
    if changed:
        save_releases_registry(out_res, reg)


def _atomic_rename_dir_excl(src_dir_fd: Any, src_name: str, dst_dir_fd: Any, dst_name: str) -> None:
    """
    Atomically move a completed directory into place ONLY if dst_name does not exist.
    Uses macOS renameatx_np(..., RENAME_EXCL) or Linux renameat2(..., RENAME_NOREPLACE);
    on Windows (Path dir handles), uses os.rename which atomically rejects existing destination.
    """
    if not isinstance(src_dir_fd, int) or not isinstance(dst_dir_fd, int):
        src_p = (src_dir_fd / src_name) if isinstance(src_dir_fd, Path) else Path(src_name)
        dst_p = (dst_dir_fd / dst_name) if isinstance(dst_dir_fd, Path) else Path(dst_name)
        if dst_p.exists() or _is_reparse_or_symlink(dst_p):
            raise FileExistsError(errno.EEXIST, os.strerror(errno.EEXIST), str(dst_p))
        os.rename(str(src_p), str(dst_p))
        return
    if sys.platform == "darwin":
        libc = ctypes.CDLL(None, use_errno=True)
        fn = getattr(libc, "renameatx_np", None)
        if fn is None:
            raise WorkspaceError("ATOMIC_EXCL_UNSUPPORTED", "macOS renameatx_np is unavailable.")
        fn.argtypes = [ctypes.c_int, ctypes.c_char_p, ctypes.c_int, ctypes.c_char_p, ctypes.c_uint]
        fn.restype = ctypes.c_int
        RENAME_EXCL = 4
        ctypes.set_errno(0)
        rc = fn(src_dir_fd, os.fsencode(src_name), dst_dir_fd, os.fsencode(dst_name), RENAME_EXCL)
        if rc == 0:
            return
        err = ctypes.get_errno()
        if err == errno.EEXIST:
            raise FileExistsError(errno.EEXIST, os.strerror(err), dst_name)
        raise WorkspaceError("ATOMIC_EXCL_UNSUPPORTED", f"renameatx_np(RENAME_EXCL) failed ({errno.errorcode.get(err, err)}): {os.strerror(err)}")

    if sys.platform.startswith("linux"):
        import platform
        libc = ctypes.CDLL(None, use_errno=True)
        syscall_fn = getattr(libc, "syscall", None)
        mach = platform.machine().lower()
        nr = {"x86_64": 316, "aarch64": 276, "arm64": 276}.get(mach)
        if syscall_fn is None or nr is None:
            raise WorkspaceError("ATOMIC_EXCL_UNSUPPORTED", f"renameat2 syscall unsupported on architecture '{mach}'.")
        RENAME_NOREPLACE = 1
        ctypes.set_errno(0)
        rc = syscall_fn(
            ctypes.c_long(nr),
            ctypes.c_int(src_dir_fd),
            ctypes.c_char_p(os.fsencode(src_name)),
            ctypes.c_int(dst_dir_fd),
            ctypes.c_char_p(os.fsencode(dst_name)),
            ctypes.c_uint(RENAME_NOREPLACE),
        )
        if rc == 0:
            return
        err = ctypes.get_errno()
        if err == errno.EEXIST:
            raise FileExistsError(errno.EEXIST, os.strerror(err), dst_name)
        raise WorkspaceError("ATOMIC_EXCL_UNSUPPORTED", f"renameat2(RENAME_NOREPLACE) failed ({errno.errorcode.get(err, err)}): {os.strerror(err)}")

    raise WorkspaceError("ATOMIC_EXCL_UNSUPPORTED", f"Atomic exclusive directory publish unsupported on platform '{sys.platform}'.")


def _verify_release_files_state(
    out_dir: Path,
    rel_dir: str,
    expected_hashes: Dict[str, str],
) -> Tuple[str, str]:
    """
    Distinguish intact releases from confirmed corruption/tampering vs transient read I/O errors:
    - Returns ("intact", "") when all files match expected_hashes.
    - Returns ("corrupt", reason) for missing dir/files, symlinks, extra/missing filenames, or sha256 mismatch.
    - Returns ("io_error", reason) for transient OSError (excluding FileNotFoundError) so callers do not permanently revoke.
    """
    if not rel_dir or not expected_hashes:
        return "corrupt", "empty_release_metadata"
    try:
        rpath = assert_no_symlink_chain(out_dir, rel_dir)
    except WorkspaceError as exc:
        return "corrupt", str(exc)
    except OSError as exc:
        if isinstance(exc, FileNotFoundError):
            return "corrupt", str(exc)
        return "io_error", str(exc)

    try:
        if rpath.is_symlink():
            return "corrupt", "release_dir_is_symlink"
        if not rpath.exists():
            return "corrupt", "release_dir_missing"
        if not rpath.is_dir():
            return "corrupt", "release_dir_not_a_directory"
        present_names = {p.name for p in rpath.iterdir()}
    except FileNotFoundError as exc:
        return "corrupt", str(exc)
    except OSError as exc:
        return "io_error", str(exc)

    if present_names != set(expected_hashes.keys()):
        return "corrupt", "release_file_set_mismatch"

    for fname, exp_sha in expected_hashes.items():
        rel_f = f"{rel_dir}/{fname}"
        try:
            raw = read_bytes_nofollow(out_dir, rel_f)
        except FileNotFoundError as exc:
            return "corrupt", f"missing_file:{fname}:{exc}"
        except WorkspaceError as exc:
            return "corrupt", f"unsafe_file:{fname}:{exc}"
        except OSError as exc:
            return "io_error", f"io_error:{fname}:{exc}"
        if sha256_bytes(raw) != exp_sha:
            return "corrupt", f"hash_mismatch:{fname}"
    return "intact", ""


def _release_files_match_and_intact(
    out_dir: Path,
    rel_dir: str,
    expected_hashes: Dict[str, str],
) -> bool:
    st, _ = _verify_release_files_state(out_dir, rel_dir, expected_hashes)
    return st == "intact"


def is_failed_unpublished_attempt(entry: Dict[str, Any]) -> bool:
    """True only for staging/publishing attempts that never became 'published' and carry an infra failure reason."""
    return (
        entry.get("status") == "failed"
        and str(entry.get("revoked_reason", "")).startswith(("interrupted_publish", "publish_aborted", "version_"))
    )


def select_latest_effective_release(
    reg: Dict[str, Any],
    release_root: str,
) -> Optional[Dict[str, Any]]:
    """
    Select the latest release for release_root, skipping trailing failed un-published staging attempts
    while preserving any revoked once-published releases or active staging/publishing entries.
    """
    same_kind = [r for r in reg.get("releases", []) if r.get("release_root") == release_root]
    non_failed_infra = [r for r in same_kind if not is_failed_unpublished_attempt(r)]
    return non_failed_infra[-1] if non_failed_infra else (same_kind[-1] if same_kind else None)


def _release_payload_to_bytes(val: Union[Tuple[str, str], bytes, bytearray]) -> bytes:
    if isinstance(val, (bytes, bytearray)):
        return bytes(val)
    content, enc = val
    return content.encode(enc)


def publish_versioned_release(
    out_dir: Path,
    release_root: str,
    files: Dict[str, Union[Tuple[str, str], bytes]],
    metadata: Optional[Dict[str, Any]] = None,
    pre_publish_check: Optional[Callable[[], None]] = None,
) -> Dict[str, Any]:
    """
    Atomically & exclusively publish a complete set of deliverables (text or raw bytes)
    into out_dir/<release_root>/版本_vN/.
    - Builds the full fsynced release bundle hidden inside .cache/tmp_releases/<staging>/ BEFORE touching <release_root>/.
    - Pre-registers 'staging' and 'publishing' states in .cache/releases.json BEFORE touching staging/final paths.
    - Atomically swaps completed <staging> -> <release_root>/版本_vN via _atomic_rename_dir_excl (RENAME_EXCL/NOREPLACE).
    """
    out_res = validate_existing_workspace(out_dir, check_meta_sources=False, require_verified=False)
    recover_unfinalized_releases(out_res)

    payload_bytes = {fname: _release_payload_to_bytes(spec) for fname, spec in files.items()}
    expected_hashes = {fname: sha256_bytes(raw) for fname, raw in payload_bytes.items()}

    reg = load_releases_registry(out_res)
    same_kind = [r for r in reg.get("releases", []) if r.get("release_root") == release_root]
    latest_eff = select_latest_effective_release(reg, release_root)
    if (
        latest_eff is not None
        and not latest_eff.get("revoked")
        and latest_eff.get("status", "published") == "published"
        and latest_eff.get("file_hashes") == expected_hashes
        and latest_eff.get("metadata", {}) == (metadata or {})
        and _release_files_match_and_intact(out_res, latest_eff["rel_dir"], expected_hashes)
    ):
        if pre_publish_check is not None:
            pre_publish_check()
        return {
            "reused": True,
            "release_id": latest_eff.get("release_id", ""),
            "version": latest_eff["version"],
            "rel_dir": latest_eff["rel_dir"],
            "release_dir": str(out_res / latest_eff["rel_dir"]),
            "files": {fname: str(out_res / latest_eff["rel_dir"] / fname) for fname in files},
        }

    stg_parent = ensure_dir_no_symlink(out_res, ".cache/tmp_releases", mode=0o700)
    stg_root_fd = _open_dir_nofollow(stg_parent)
    root_dir = ensure_dir_no_symlink(out_res, release_root, mode=0o755)
    root_fd = _open_dir_nofollow(root_dir)
    staging_name = f"stg_{os.getpid()}_{uuid.uuid4().hex[:8]}"
    staging_rel = f".cache/tmp_releases/{staging_name}"
    staging_created = False
    staging_moved = False
    staging_fd: Optional[int] = None
    final_version = ""
    final_rel_dir = ""
    try:
        existing_nums = []
        for item in root_dir.iterdir():
            m = VERSION_DIR_RE.match(item.name)
            if m:
                existing_nums.append(int(m.group(1)))
        for r in same_kind:
            m = VERSION_DIR_RE.match(str(r.get("version", "")))
            if m:
                existing_nums.append(int(m.group(1)))
        next_num = (max(existing_nums) + 1) if existing_nums else 1

        # Pre-register 'staging' intent BEFORE creating staging folder or writing any files on disk
        release_id = f"{release_root}:staging:{uuid.uuid4().hex[:8]}"
        entry: Dict[str, Any] = {
            "release_id": release_id,
            "release_root": release_root,
            "version": "",
            "rel_dir": "",
            "staging_rel": staging_rel,
            "file_hashes": expected_hashes,
            "metadata": metadata or {},
            "status": "staging",
            "revoked": False,
            "revoked_reason": "",
            "created_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        reg.setdefault("releases", []).append(entry)
        save_releases_registry(out_res, reg)

        _fs_mkdir(stg_root_fd, staging_name, 0o755)
        staging_created = True
        staging_fd = _fs_open_dir_child(stg_root_fd, staging_name)
        if isinstance(staging_fd, int):
            _fs_chmod(staging_fd, 0o755)

        for fname, raw_bytes in payload_bytes.items():
            if "/" in fname or "\\" in fname or fname in ("", ".", ".."):
                raise WorkspaceError("PATH_ESCAPE_FORBIDDEN", f"Invalid deliverable filename: {fname}")
            fd = _fs_open_file(staging_fd, fname, os.O_CREAT | os.O_EXCL | os.O_WRONLY, 0o644)
            wrapped = False
            try:
                _fs_chmod(fd, 0o644)
                with os.fdopen(fd, "wb") as fh:
                    wrapped = True
                    fh.write(raw_bytes)
                    fh.flush()
                    os.fsync(fh.fileno())
            except Exception:
                if not wrapped:
                    try:
                        os.close(fd)
                    except OSError:
                        pass
                raise
        _fs_sync_dir(staging_fd)
        _close_dir_handle(staging_fd)
        staging_fd = None

        final_version = ""
        final_rel_dir = ""
        for offset in range(100):
            cand_num = next_num + offset
            cand_ver = f"版本_v{cand_num}"
            cand_rel = f"{release_root}/{cand_ver}"
            try:
                _fs_stat(root_fd, cand_ver)
                continue
            except FileNotFoundError:
                pass

            entry["release_id"] = f"{release_root}:{cand_ver}:{uuid.uuid4().hex[:8]}"
            entry["version"] = cand_ver
            entry["rel_dir"] = cand_rel
            entry["status"] = "publishing"
            save_releases_registry(out_res, reg)

            if pre_publish_check is not None:
                pre_publish_check()

            try:
                _atomic_rename_dir_excl(stg_root_fd, staging_name, root_fd, cand_ver)
            except FileExistsError:
                continue

            staging_moved = True
            _fs_sync_dir(root_fd)
            entry["status"] = "published"
            entry.pop("staging_rel", None)
            save_releases_registry(out_res, reg)
            final_version = cand_ver
            final_rel_dir = cand_rel
            break

        if not final_rel_dir:
            entry["status"] = "failed"
            entry["revoked"] = True
            entry["revoked_reason"] = "version_allocation_exhausted"
            save_releases_registry(out_res, reg)
            raise WorkspaceError("RELEASE_PUBLISH_FAILED", f"Failed to allocate exclusive version directory under {root_dir}")

        return {
            "reused": False,
            "release_id": entry["release_id"],
            "version": final_version,
            "rel_dir": final_rel_dir,
            "release_dir": str(out_res / final_rel_dir),
            "files": {fname: str(out_res / final_rel_dir / fname) for fname in files},
        }
    except Exception:
        if staging_fd is not None:
            _close_dir_handle(staging_fd)
        if staging_created and not staging_moved:
            _cleanup_staging_rel(out_res, staging_rel, expected_hashes)
        try:
            if not staging_moved and not final_rel_dir and "entry" in locals():
                entry["status"] = "failed"
                entry["revoked"] = True
                entry["revoked_reason"] = "publish_aborted"
                save_releases_registry(out_res, reg)
        except Exception:
            pass
        raise
    finally:
        _close_dir_handle(stg_root_fd)
        _close_dir_handle(root_fd)


def revoke_releases(
    out_dir: Path,
    release_root: Optional[str],
    reason: str,
) -> List[Dict[str, Any]]:
    """
    Mark prior active releases as revoked in .cache/releases.json WITHOUT modifying or
    deleting any user-visible file inside 版本_v* folders.
    """
    out_res = validate_existing_workspace(out_dir, check_meta_sources=False, require_verified=False)
    recover_unfinalized_releases(out_res)
    reg = load_releases_registry(out_res)
    revoked_now: List[Dict[str, Any]] = []
    changed = False
    for r in reg.get("releases", []):
        if release_root is not None and r.get("release_root") != release_root:
            continue
        if not r.get("revoked"):
            r["revoked"] = True
            r["revoked_reason"] = reason
            r["revoked_at"] = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            changed = True
            revoked_now.append({
                "release_id": r.get("release_id", ""),
                "release_root": r.get("release_root"),
                "version": r.get("version"),
                "release_dir": str(out_res / str(r.get("rel_dir", ""))),
                "reason": reason,
            })
    if changed:
        save_releases_registry(out_res, reg)
    return revoked_now


def inspect_releases_readonly(
    out_dir: Path,
    release_root: str,
) -> Dict[str, Any]:
    """
    Strictly read-only inspection of published/revoked releases under release_root.
    Never creates locks, temp dirs, or modifies .cache/releases.json.
    """
    out_res = validate_existing_workspace(out_dir, check_meta_sources=False, require_verified=False)
    reg = load_releases_registry(out_res)
    releases = [r for r in reg.get("releases", []) if isinstance(r, dict) and r.get("release_root") == release_root]
    active: List[Dict[str, Any]] = []
    revoked: List[Dict[str, Any]] = []
    unavailable: List[Dict[str, Any]] = []
    has_unfinalized = False

    for r in releases:
        st = r.get("status", "published")
        rel_dir = str(r.get("rel_dir", ""))
        item = {
            "release_id": str(r.get("release_id", "")),
            "version": str(r.get("version", "")),
            "rel_dir": rel_dir,
            "release_dir": str(out_res / rel_dir) if rel_dir else "",
            "file_hashes": dict(r.get("file_hashes") or {}),
            "metadata": dict(r.get("metadata") or {}),
            "revoked_reason": str(r.get("revoked_reason", "")),
            "status": st,
        }
        if st in ("staging", "publishing"):
            has_unfinalized = True
            continue
        if r.get("revoked"):
            revoked.append(item)
            continue
        if st != "published":
            continue
        f_state, reason = _verify_release_files_state(out_res, rel_dir, item["file_hashes"])
        if f_state == "intact":
            active.append(item)
        else:
            item["unavailable_state"] = f_state
            item["unavailable_reason"] = reason
            unavailable.append(item)

    return {
        "actual_output_dir": str(out_res),
        "release_root": release_root,
        "active_releases": active,
        "revoked_releases": revoked,
        "unavailable_releases": unavailable,
        "has_unfinalized": has_unfinalized,
    }


def load_workflow_state(out_dir: Path) -> Dict[str, Any]:
    data = _load_json_safe(out_dir, WORKFLOW_STATE_REL, {})
    return data if isinstance(data, dict) else {}


def save_workflow_state(out_dir: Path, state: Dict[str, Any]) -> None:
    safe_atomic_write(out_dir, WORKFLOW_STATE_REL, json.dumps(state, ensure_ascii=False, indent=2))
