#!/usr/bin/env python3
"""
Single-source-of-truth manager for facts.jsonl, user_decisions.json, meta.json,
and deterministic rendering of 年度工作事实库.md, 年度工作台账.csv (UTF-8 BOM + CSV formula guard),
and 文件归类与忽略清单.md.

Pure Python 3.9+ standard library only. Features:
- fcntl file locking + Write-Ahead Commit Journal (.store_txn.json) for crash-safe multi-file commits
- Physical-newline JSONL parsing (safe against U+2028/U+2029)
- Snapshot-bound user decisions (both confirm and override revoke on unapproved drift)
- Unit-level & quote-level verification against manifest.json + extracted texts (including partial/xlsx)
- Automatic scrubbing/purging of withheld_for_secret or excluded sources from all deliverables
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import errno
import hashlib
import io
import json
import os
import re
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Any, Dict, Iterator, List, Optional, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import scan_and_extract as scanner  # noqa: E402
import workspace_guard as wg  # noqa: E402

ALLOWED_FACT_KEYS = {
    "fact_id",
    "topic",
    "subject",
    "fact_type",
    "status",
    "period",
    "claim",
    "metric_detail",
    "sources",
    "verify_state",
}

ALLOWED_FACT_TYPES = {"team_result", "personal_action", "metric", "blocker_or_lesson", "next_plan"}
ALLOWED_STATUSES = {"planned", "in_progress", "completed", "unknown"}
ALLOWED_VERIFY_STATES = {"confirmed", "needs_confirm", "conflict"}
ALLOWED_SOURCE_TYPES = {"document", "user_statement", "paraphrase"}
ALLOWED_DECISIONS = {"confirm", "override", "exclude"}
ALLOWED_OVERRIDABLE_FIELDS = {"topic", "subject", "fact_type", "status", "period", "claim", "metric_detail", "verify_state"}
FACT_ID_RE = re.compile(r"^F-\d{3,}$")
SHA256_RE = re.compile(r"^[0-9a-f]{64}$")
CSV_NEGATIVE_NUM_RE = re.compile(r"^-\d+(?:\.\d+)?$")


store_lock = wg.store_lock


def sha256_str(s: str) -> str:
    return hashlib.sha256(s.encode("utf-8")).hexdigest()


ALLOWED_TXN_TARGETS = {
    "meta.json",
    "facts.jsonl",
    "user_decisions.json",
    ".cache/submission_map.json",
}


def recover_pending_txn(out_dir: Path) -> None:
    """
    Replay or refuse an interrupted multi-file commit journal (.store_txn.json).
    - Refuses symlinked .store_txn.json or any symlink/hardlink alias in staged/target paths.
    - REQUIRES valid pre_state whenever target does not already match expected sha256;
      refuses if target was modified/created after crash or pre_state is missing.
    - Uses dir_fd-pinned os.replace and never unlinks a staged file whose hash mismatches.
    """
    out_resolved = wg.validate_existing_workspace(out_dir, check_meta_sources=False, require_verified=False)
    txn_path = wg.assert_no_symlink_chain(out_resolved, ".store_txn.json")
    if not txn_path.exists():
        return

    txn = json.loads(wg.read_text_nofollow(out_resolved, ".store_txn.json"))
    if txn.get("state") != "prepared" or not isinstance(txn.get("ops"), list):
        raise RuntimeError("Corrupt or invalid .store_txn.json; refusing to open store.")

    ops = txn["ops"]
    validated_ops: List[Tuple[str, str, str, bool]] = []
    seen_targets: set[str] = set()
    seen_staged_real: set[Path] = set()
    staged_name_re = re.compile(r"^\.txn_\d+_[A-Za-z0-9_.-]+$")
    reserved_names = ALLOWED_TXN_TARGETS | {".store_txn.json", ".store.lock"}
    reserved_real = {(out_resolved / rn).resolve() for rn in reserved_names}

    validated_ops_full: List[Tuple[str, str, str, bool, bool, str, Optional[Tuple[int, int]], int, int]] = []
    try:
        for op in ops:
            rel_target = op.get("target", "")
            rel_staged = op.get("staged", "")
            exp_sha = op.get("sha256", "")
            pre_state = op.get("pre_state")
            if rel_target not in ALLOWED_TXN_TARGETS or not SHA256_RE.match(exp_sha):
                raise RuntimeError(f"Unsafe or malformed txn entry: target={rel_target}")
            if rel_target in seen_targets:
                raise RuntimeError(f"Duplicate target in txn: {rel_target}")
            seen_targets.add(rel_target)

            sp_rel = Path(rel_staged)
            if (
                not rel_staged
                or sp_rel.is_absolute()
                or ".." in sp_rel.parts
                or str(sp_rel) != rel_staged
                or rel_staged in reserved_names
                or not staged_name_re.match(sp_rel.name)
            ):
                raise RuntimeError(f"Unsafe or non-txn staged path in txn: {rel_staged}")

            t_raw = wg.assert_no_symlink_chain(out_resolved, rel_target)
            s_raw = wg.assert_no_symlink_chain(out_resolved, rel_staged)
            tpath = t_raw.resolve()
            spath = s_raw.resolve()
            if tpath.parent not in (out_resolved, out_resolved / ".cache") or spath.parent not in (out_resolved, out_resolved / ".cache"):
                raise RuntimeError("Txn path escaped store directory.")
            same_op_link_in_progress = (
                isinstance(pre_state, dict)
                and pre_state.get("existed") is False
                and tpath.exists()
                and spath.exists()
                and sha256_str(wg.read_text_nofollow(out_resolved, rel_target)) == exp_sha
                and sha256_str(wg.read_text_nofollow(out_resolved, rel_staged)) == exp_sha
            )
            if spath in reserved_real or spath in seen_staged_real or spath == tpath:
                raise RuntimeError(f"Staged file overlaps reserved or duplicate path: {rel_staged}")
            if spath.exists():
                s_st = spath.lstat()
                for rp in reserved_real:
                    if rp.exists():
                        r_st = rp.lstat()
                        if (s_st.st_dev, s_st.st_ino) == (r_st.st_dev, r_st.st_ino):
                            if rp == tpath and same_op_link_in_progress:
                                continue
                            raise RuntimeError(f"Staged file hardlinks reserved path: {rel_staged}")
            seen_staged_real.add(spath)

            t_rel_p = Path(rel_target)
            s_pfd = wg._open_dir_chain_nofollow(out_resolved, sp_rel.parts[:-1], create=False)
            try:
                t_pfd = wg._open_dir_chain_nofollow(out_resolved, t_rel_p.parts[:-1], create=True, mode=0o700)
            except Exception:
                wg._close_dir_handle(s_pfd)
                raise

            try:
                target_ok = tpath.exists() and sha256_str(wg.read_text_nofollow(out_resolved, rel_target)) == exp_sha
                staged_ok = spath.exists() and sha256_str(wg.read_text_nofollow(out_resolved, rel_staged)) == exp_sha
                if not target_ok and not staged_ok:
                    raise RuntimeError(
                        f"Interrupted transaction cannot be recovered safely for '{rel_target}'; preserving .store_txn.json."
                    )
                if target_ok and spath.exists() and not staged_ok:
                    raise RuntimeError(
                        f"Staged file '{rel_staged}' does not match journal hash while target '{rel_target}' is valid; preserving .store_txn.json."
                    )

                existed_before = False
                pre_sha = ""
                pre_dev_ino: Optional[Tuple[int, int]] = None
                if not target_ok:
                    if not isinstance(pre_state, dict) or "existed" not in pre_state or "sha256" not in pre_state:
                        raise RuntimeError(
                            f"Interrupted transaction lacks valid pre_state for unfinalized target '{rel_target}'; refusing to overwrite."
                        )
                    existed_before = bool(pre_state["existed"])
                    pre_sha = str(pre_state["sha256"])
                    if existed_before:
                        if not tpath.exists():
                            raise RuntimeError(
                                f"Target '{rel_target}' was modified after crash; refusing to overwrite manual edits."
                            )
                        t_fd = wg.open_nofollow_regular(Path(t_rel_p.name), os.O_RDONLY, dir_fd=t_pfd)
                        try:
                            st_pre = os.fstat(t_fd)
                            with os.fdopen(t_fd, "rb") as tfh:
                                t_fd = -1
                                t_txt = tfh.read().decode("utf-8")
                        finally:
                            if t_fd >= 0:
                                os.close(t_fd)
                        if sha256_str(t_txt) != pre_sha:
                            raise RuntimeError(
                                f"Target '{rel_target}' was modified after crash; refusing to overwrite manual edits."
                            )
                        rec_di = pre_state.get("dev_ino")
                        if rec_di and (st_pre.st_dev, st_pre.st_ino) != tuple(rec_di):
                            raise RuntimeError(
                                f"Target '{rel_target}' file identity changed after crash; refusing to overwrite."
                            )
                        rec_mt = pre_state.get("mtime_ns")
                        if rec_mt is not None and st_pre.st_mtime_ns != rec_mt:
                            raise RuntimeError(
                                f"Target '{rel_target}' mtime changed after crash; refusing to overwrite manual edits."
                            )
                        pre_dev_ino = (st_pre.st_dev, st_pre.st_ino)
                    else:
                        try:
                            wg._fs_stat(t_pfd, t_rel_p.name)
                            raise RuntimeError(
                                f"Target '{rel_target}' was manually created after crash; refusing to overwrite."
                            )
                        except FileNotFoundError:
                            pass
            except Exception:
                wg._close_dir_handle(s_pfd)
                wg._close_dir_handle(t_pfd)
                raise

            validated_ops_full.append((rel_target, rel_staged, exp_sha, target_ok, existed_before, pre_sha, pre_dev_ino, s_pfd, t_pfd))

        for rel_target, rel_staged, exp_sha, target_ok, existed_before, pre_sha, pre_dev_ino, s_pfd, t_pfd in validated_ops_full:
            s_rel = Path(rel_staged)
            t_rel = Path(rel_target)
            if target_ok:
                try:
                    wg._fs_unlink(s_pfd, s_rel.name)
                except FileNotFoundError:
                    pass
            elif not existed_before:
                try:
                    wg._fs_link_excl(s_pfd, s_rel.name, t_pfd, t_rel.name)
                    if (isinstance(s_pfd, int) and isinstance(t_pfd, int)) or spath.exists():
                        try:
                            wg._fs_unlink(s_pfd, s_rel.name)
                        except FileNotFoundError:
                            pass
                except FileExistsError as exc:
                    raise RuntimeError(
                        f"Target '{rel_target}' appeared before recovery install; refusing to overwrite."
                    ) from exc
                except OSError as exc:
                    raise RuntimeError(
                        f"ATOMIC_EXCL_UNSUPPORTED: filesystem does not support atomic exclusive install for '{rel_target}': {exc}"
                    ) from exc
            else:
                chk_fd = wg.open_nofollow_regular(Path(t_rel.name), os.O_RDONLY, dir_fd=t_pfd)
                try:
                    chk_st = os.fstat(chk_fd)
                    if pre_dev_ino is not None and (chk_st.st_dev, chk_st.st_ino) != pre_dev_ino:
                        raise RuntimeError(f"Target '{rel_target}' identity changed before recovery replace; refusing to overwrite.")
                    chunks: List[bytes] = []
                    while True:
                        ch = os.read(chk_fd, 65536)
                        if not ch:
                            break
                        chunks.append(ch)
                    if sha256_str(b"".join(chunks).decode("utf-8")) != pre_sha:
                        raise RuntimeError(f"Target '{rel_target}' contents changed before recovery replace; refusing to overwrite.")
                finally:
                    os.close(chk_fd)
                wg._fs_replace(s_pfd, s_rel.name, t_pfd, t_rel.name)
    finally:
        for item in validated_ops_full:
            for fd_to_close in (item[7], item[8]):
                wg._close_dir_handle(fd_to_close)

    out_fd = wg._open_dir_nofollow(out_resolved)
    try:
        wg._fs_unlink(out_fd, ".store_txn.json")
    except FileNotFoundError:
        pass
    finally:
        wg._close_dir_handle(out_fd)


def commit_txn_files(out_dir: Path, file_contents: List[Tuple[Path, str]]) -> None:
    """
    Crash-safe multi-file commit using pinned dir handles, relative paths, and pre_state in .store_txn.json.
    """
    out_resolved = wg.validate_existing_workspace(out_dir, check_meta_sources=False, require_verified=False)
    ops = []
    staged_rels: List[str] = []
    try:
        for idx, (target, content) in enumerate(file_contents):
            if wg._is_reparse_or_symlink(target):
                raise wg.WorkspaceError("SYMLINK_FORBIDDEN", f"Target cannot be a symlink: {target}")
            t_res = target.resolve()
            rel_target = t_res.relative_to(out_resolved).as_posix()
            if rel_target not in ALLOWED_TXN_TARGETS:
                raise ValueError(f"Disallowed txn target '{rel_target}'")
            wg.assert_no_symlink_chain(out_resolved, rel_target)
            t_rel_p = Path(rel_target)
            pfd = wg._open_dir_chain_nofollow(out_resolved, t_rel_p.parts[:-1], create=True, mode=0o700)
            try:
                existed_before = target.exists()
                pre_sha = ""
                pre_dev_ino: Optional[Tuple[int, int]] = None
                pre_mtime_ns: Optional[int] = None
                if existed_before:
                    pre_fd = wg.open_nofollow_regular(Path(t_rel_p.name), os.O_RDONLY, dir_fd=pfd)
                    try:
                        pre_st = os.fstat(pre_fd)
                        with os.fdopen(pre_fd, "rb") as pfh:
                            pre_fd = -1
                            pre_sha = sha256_str(pfh.read().decode("utf-8"))
                        pre_dev_ino = (pre_st.st_dev, pre_st.st_ino)
                        pre_mtime_ns = pre_st.st_mtime_ns
                    finally:
                        if pre_fd >= 0:
                            os.close(pre_fd)

                staged_name = f".txn_{idx}_{os.getpid()}_{os.urandom(4).hex()}"
                staged_rel = (t_rel_p.parent / staged_name).as_posix() if t_rel_p.parent != Path(".") else staged_name
                fd = wg._fs_open_file(pfd, staged_name, os.O_CREAT | os.O_EXCL | os.O_RDWR, 0o600)
                staged_rels.append(staged_rel)
                wrapped = False
                try:
                    wg._fs_chmod(fd, 0o600)
                    with os.fdopen(fd, "w", encoding="utf-8", newline="") as fh:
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

                ops.append({
                    "staged": staged_rel,
                    "target": rel_target,
                    "sha256": sha256_str(content),
                    "pre_state": {
                        "existed": existed_before,
                        "sha256": pre_sha,
                        "dev_ino": list(pre_dev_ino) if pre_dev_ino else None,
                        "mtime_ns": pre_mtime_ns,
                    },
                })
            finally:
                wg._close_dir_handle(pfd)

        txn_payload = json.dumps({"state": "prepared", "ops": ops}, ensure_ascii=False, indent=2)
        wg.safe_atomic_write(out_resolved, ".store_txn.json", txn_payload)

        for op in ops:
            t_rel_p = Path(op["target"])
            s_rel_p = Path(op["staged"])
            pst = op["pre_state"]
            pfd = wg._open_dir_chain_nofollow(out_resolved, t_rel_p.parts[:-1], create=False)
            try:
                if not pst["existed"]:
                    try:
                        wg._fs_link_excl(pfd, s_rel_p.name, pfd, t_rel_p.name)
                        try:
                            wg._fs_unlink(pfd, s_rel_p.name)
                        except FileNotFoundError:
                            pass
                    except FileExistsError as exc:
                        raise RuntimeError(
                            f"Target '{op['target']}' appeared concurrently before commit; refusing to overwrite."
                        ) from exc
                    except OSError as exc:
                        raise RuntimeError(
                            f"ATOMIC_EXCL_UNSUPPORTED: filesystem does not support exclusive install for '{op['target']}': {exc}"
                        ) from exc
                else:
                    chk_fd = wg.open_nofollow_regular(Path(t_rel_p.name), os.O_RDONLY, dir_fd=pfd)
                    try:
                        chk_st = os.fstat(chk_fd)
                        exp_di = tuple(pst["dev_ino"]) if pst.get("dev_ino") else None
                        if exp_di is not None and (chk_st.st_dev, chk_st.st_ino) != exp_di:
                            raise RuntimeError(f"Target '{op['target']}' inode changed concurrently; refusing to overwrite.")
                        if pst.get("mtime_ns") is not None and chk_st.st_mtime_ns != pst["mtime_ns"]:
                            raise RuntimeError(f"Target '{op['target']}' mtime changed concurrently; refusing to overwrite.")
                        chunks: List[bytes] = []
                        while True:
                            ch = os.read(chk_fd, 65536)
                            if not ch:
                                break
                            chunks.append(ch)
                        if sha256_str(b"".join(chunks).decode("utf-8")) != pst["sha256"]:
                            raise RuntimeError(f"Target '{op['target']}' contents edited concurrently; refusing to overwrite.")
                    finally:
                        os.close(chk_fd)
                    wg._fs_replace(pfd, s_rel_p.name, pfd, t_rel_p.name)
            finally:
                wg._close_dir_handle(pfd)

        out_fd = wg._open_dir_nofollow(out_resolved)
        try:
            wg._fs_unlink(out_fd, ".store_txn.json")
        except FileNotFoundError:
            pass
        finally:
            wg._close_dir_handle(out_fd)
    except Exception:
        if not (out_resolved / ".store_txn.json").exists():
            for srel in staged_rels:
                try:
                    sp = Path(srel)
                    pfd = wg._open_dir_chain_nofollow(out_resolved, sp.parts[:-1], create=False)
                    try:
                        wg._fs_unlink(pfd, sp.name)
                    finally:
                        wg._close_dir_handle(pfd)
                except OSError:
                    pass
        raise


def load_json(path: Path, default: Any) -> Any:
    if not path.exists():
        return default
    return json.loads(path.read_text(encoding="utf-8"))


def parse_jsonl_text(raw_text: str, source_name: str = "facts.jsonl") -> List[Dict[str, Any]]:
    items: List[Dict[str, Any]] = []
    for line_no, raw_line in enumerate(raw_text.split("\n"), 1):
        line = raw_line.rstrip("\r").strip()
        if not line:
            continue
        try:
            obj = json.loads(line)
        except json.JSONDecodeError as exc:
            raise ValueError(f"{source_name} line {line_no}: invalid JSON ({exc})") from exc
        if not isinstance(obj, dict):
            raise ValueError(f"{source_name} line {line_no}: expected JSON object")
        items.append(obj)
    return items


def load_jsonl(path: Path) -> List[Dict[str, Any]]:
    if not path.exists():
        return []
    return parse_jsonl_text(path.read_text(encoding="utf-8"), path.name)


def serialize_jsonl(records: List[Dict[str, Any]]) -> str:
    text = "\n".join(json.dumps(r, ensure_ascii=False) for r in records) + ("\n" if records else "")
    parsed = parse_jsonl_text(text, "serialized_facts.jsonl")
    if len(parsed) != len(records):
        raise ValueError("Round-trip JSONL serialization count mismatch")
    return text


def normalize_ws(s: str) -> str:
    return re.sub(r"\s+", "", s).strip()


def fact_snapshot(rec: Dict[str, Any]) -> Dict[str, Any]:
    return {
        "topic": rec.get("topic", ""),
        "subject": rec.get("subject", ""),
        "fact_type": rec.get("fact_type", ""),
        "status": rec.get("status", ""),
        "period": rec.get("period", ""),
        "claim": rec.get("claim", ""),
        "metric_detail": rec.get("metric_detail", None),
        "sources": [
            {
                "source_type": s.get("source_type", ""),
                "file": s.get("file", ""),
                "loc": s.get("loc", ""),
                "quote": s.get("quote", ""),
                "content_hash": s.get("content_hash", ""),
            }
            for s in rec.get("sources", [])
        ],
    }


def canonical_fingerprint(rec: Dict[str, Any]) -> str:
    snap = fact_snapshot(rec)
    blob = json.dumps(snap, ensure_ascii=False, sort_keys=True)
    return hashlib.sha256(blob.encode("utf-8")).hexdigest()


def source_hashes_for(rec: Dict[str, Any]) -> List[str]:
    hashes = []
    for src in rec.get("sources", []):
        if src.get("source_type") in ("document", "paraphrase") and src.get("content_hash"):
            hashes.append(src["content_hash"])
    return sorted(set(hashes))


def validate_fact_record(rec: Dict[str, Any], line_no: int, require_fact_id: bool = True) -> List[str]:
    errs: List[str] = []
    keys = set(rec.keys())
    unknown = keys - ALLOWED_FACT_KEYS
    if unknown:
        errs.append(f"line {line_no}: unexpected keys {sorted(unknown)}")

    required = {"topic", "subject", "fact_type", "status", "period", "claim", "sources", "verify_state"}
    if require_fact_id:
        required.add("fact_id")
    missing = required - keys
    if missing:
        errs.append(f"line {line_no}: missing required keys {sorted(missing)}")

    if "fact_id" in rec:
        fid = rec["fact_id"]
        if not isinstance(fid, str) or not FACT_ID_RE.match(fid):
            errs.append(f"line {line_no}: invalid fact_id '{fid}' (expected F-001+)")

    for str_key in ("topic", "subject", "period", "claim"):
        if str_key in rec and (not isinstance(rec[str_key], str) or not rec[str_key].strip()):
            errs.append(f"line {line_no}: '{str_key}' must be a non-empty string")

    if "fact_type" in rec and rec["fact_type"] not in ALLOWED_FACT_TYPES:
        errs.append(f"line {line_no}: invalid fact_type '{rec['fact_type']}'")
    if "status" in rec and rec["status"] not in ALLOWED_STATUSES:
        errs.append(f"line {line_no}: invalid status '{rec['status']}'")
    if "verify_state" in rec and rec["verify_state"] not in ALLOWED_VERIFY_STATES:
        errs.append(f"line {line_no}: invalid verify_state '{rec['verify_state']}'")

    if "metric_detail" in rec and rec["metric_detail"] is not None:
        md = rec["metric_detail"]
        if not isinstance(md, dict):
            errs.append(f"line {line_no}: metric_detail must be null or object")
        else:
            allowed_md = {"value", "unit", "basis", "scope", "formula"}
            bad_md = set(md.keys()) - allowed_md
            if bad_md:
                errs.append(f"line {line_no}: unexpected metric_detail keys {sorted(bad_md)}")
            val = md.get("value")
            if val is None or (isinstance(val, str) and not val.strip()):
                errs.append(f"line {line_no}: metric_detail.value must be non-empty when metric_detail is provided")
            if not isinstance(md.get("basis"), str) or not md.get("basis", "").strip():
                errs.append(f"line {line_no}: metric_detail.basis must be a non-empty string")

    sources = rec.get("sources")
    if not isinstance(sources, list) or len(sources) == 0:
        errs.append(f"line {line_no}: 'sources' must be a non-empty list")
    else:
        for sidx, src in enumerate(sources, 1):
            if not isinstance(src, dict):
                errs.append(f"line {line_no}: source #{sidx} must be an object")
                continue
            for sk in ("source_type", "file", "loc", "quote"):
                if not isinstance(src.get(sk), str) or not src.get(sk, "").strip():
                    errs.append(f"line {line_no}: source #{sidx} missing non-empty '{sk}'")
            stype = src.get("source_type")
            if stype not in ALLOWED_SOURCE_TYPES:
                errs.append(f"line {line_no}: source #{sidx} invalid source_type '{stype}'")
            chash = src.get("content_hash", "")
            if not isinstance(chash, str):
                errs.append(f"line {line_no}: source #{sidx} content_hash must be string")
            elif stype in ("document", "paraphrase") and not SHA256_RE.match(chash):
                errs.append(f"line {line_no}: source #{sidx} ({stype}) requires valid 64-char sha256 content_hash")
    return errs


def build_manifest_index(out_dir: Path) -> Optional[Dict[str, Any]]:
    manifest_rel = ".cache/manifest.json"
    manifest_path = wg.assert_no_symlink_chain(out_dir, manifest_rel)
    if not manifest_path.exists():
        return None
    manifest = json.loads(wg.read_text_nofollow(out_dir, manifest_rel))
    files = manifest.get("files", [])
    by_path: Dict[str, Dict[str, Any]] = {}
    by_basename: Dict[str, List[Dict[str, Any]]] = {}
    for entry in files:
        p = entry.get("path", "")
        if p:
            by_path[p] = entry
            b = Path(p.split("::")[-1]).name
            by_basename.setdefault(b, []).append(entry)
    return {"raw": manifest, "by_path": by_path, "by_basename": by_basename}


def match_manifest_entry(
    src_file: str,
    src_hash: str,
    mindex: Dict[str, Any],
    allow_basename_fallback: bool = True,
) -> Tuple[Optional[Dict[str, Any]], str]:
    by_path = mindex["by_path"]
    if src_file in by_path:
        return by_path[src_file], ""

    norm_raw = src_file.replace("\\", "/")
    norm_by_path = {p.replace("\\", "/"): ent for p, ent in by_path.items()}
    if norm_raw in norm_by_path:
        return norm_by_path[norm_raw], ""

    # Bound paths or explicit absolute paths MUST ONLY match their full canonical path — never mirror/suffix!
    outer_layer = norm_raw.split("::")[0]
    is_abs_path = outer_layer.startswith("/") or bool(re.match(r"^[A-Za-z]:/", outer_layer))
    if not allow_basename_fallback or is_abs_path:
        if is_abs_path:
            try:
                q_res = str(Path(outer_layer).resolve()) + (
                    "::" + "::".join(norm_raw.split("::")[1:]) if "::" in norm_raw else ""
                )
                for p, ent in by_path.items():
                    p_outer = p.split("::")[0]
                    p_res = str(Path(p_outer).resolve()) + (
                        "::" + "::".join(p.split("::")[1:]) if "::" in p else ""
                    )
                    if p_res == q_res:
                        return ent, ""
            except OSError:
                pass
        return None, f"bound source path '{src_file}' not found in manifest.json"

    norm_target = norm_raw.lstrip("/")
    is_qualified_rel = ("/" in norm_target) or ("::" in norm_target)

    # Unbound relative/archive path (e.g. 甲/周报.md or 甲.zip::周报.md): match ALL dirs & ALL :: layers!
    if is_qualified_rel:
        q_layers = norm_target.split("::")

        def _layers_match(cand_path: str) -> bool:
            p_layers = cand_path.replace("\\", "/").split("::")
            if len(p_layers) < len(q_layers):
                return False
            tail = p_layers[-len(q_layers):]
            return all(pl == ql or pl.endswith("/" + ql) for pl, ql in zip(tail, q_layers))

        suffix_matches = [ent for p, ent in by_path.items() if _layers_match(p)]
        if len(suffix_matches) == 1:
            return suffix_matches[0], ""
        if len(suffix_matches) > 1:
            hash_matched = [c for c in suffix_matches if c.get("sha256") == src_hash]
            if len(hash_matched) == 1:
                return hash_matched[0], ""
            return None, f"source path '{src_file}' is ambiguous across multiple paths in manifest.json"
        return None, f"source path '{src_file}' not found in manifest.json"

    candidates = mindex["by_basename"].get(Path(src_file.split("::")[-1]).name, [])
    if not candidates:
        return None, f"source file '{src_file}' not found in manifest.json"
    if len(candidates) == 1:
        return candidates[0], ""
    hash_matched = [c for c in candidates if c.get("sha256") == src_hash]
    if len(hash_matched) == 1:
        return hash_matched[0], ""
    return None, f"source file '{src_file}' is ambiguous across multiple paths in manifest.json"


def _extract_loc_unit_slice(ext_text: str, loc: str) -> Tuple[Optional[str], str]:
    """
    Slice ext_text to the unit declared in loc:
    - Page N / Slide N
    - P<n> / P<n>-P<m> (when document has P<n>: markers)
    - L<n> / L<n>-<m> / Line <n> / Line <n>-<m> (physical lines)
    - Sheet:<name> (and optional R<n> / cell)
    """
    loc_s = loc.strip()
    m_unit = re.match(r"^(Page|Slide)\s*(\d+)\b", loc_s, re.I)
    if m_unit:
        tag_prefix = m_unit.group(1).capitalize()
        num = m_unit.group(2)
        header = f"[{tag_prefix} {num}]"
        if re.search(rf"^\[{tag_prefix}\s+\d+\]", ext_text, re.M):
            pat = re.compile(rf"^\[{tag_prefix}\s+{num}\]\n(.*?)(?=^\[(?:Page|Slide)\s+\d+\]|\Z)", re.M | re.S)
            mm = pat.search(ext_text)
            if not mm:
                return None, f"loc unit '{header}' not present in extracted text"
            return mm.group(1), ""

    m_para = re.match(r"^P(\d+)(?:\s*[-~]\s*P?(\d+))?\b", loc_s)
    if m_para and re.search(r"^P\d+:\s", ext_text, re.M):
        pnum = int(m_para.group(1))
        hi = int(m_para.group(2)) if m_para.group(2) else pnum
        collected = []
        for idx in range(pnum, hi + 1):
            pm = re.search(rf"^P{idx}:\s*(.+)$", ext_text, re.M)
            if pm:
                collected.append(pm.group(1))
        if not collected:
            return None, f"loc paragraph 'P{pnum}' not found in extracted document"
        return "\n".join(collected), ""

    m_line = re.match(r"^(?:Line\s*|L)(\d+)(?:\s*[-~]\s*(?:Line\s*|L)?(\d+))?\b", loc_s, re.I)
    if m_line:
        l_start = int(m_line.group(1))
        l_end = int(m_line.group(2)) if m_line.group(2) else l_start
        lines = ext_text.split("\n")
        if l_start < 1 or l_end < l_start or l_end > len(lines):
            return None, f"loc line range 'L{l_start}-L{l_end}' invalid or out of range (1..{len(lines)})"
        return "\n".join(lines[l_start - 1 : l_end]), ""

    m_sheet = re.match(r"^Sheet\s*:\s*([^,\s!]+)(.*)$", loc_s, re.I)
    if m_sheet and "[Sheet:" in ext_text:
        sname = m_sheet.group(1)
        rest = m_sheet.group(2).strip()
        pat = re.compile(rf"^\[Sheet:\s*{re.escape(sname)}\].*?\n(.*?)(?=^\[Sheet:|\Z)", re.M | re.S)
        mm = pat.search(ext_text)
        if not mm:
            return None, f"loc sheet '{sname}' not found in extracted workbook"
        sheet_body = mm.group(1)
        if rest:
            m_row = re.search(r"\bR(\d+)(?:\s*[-~]\s*R?(\d+))?\b", rest)
            if m_row:
                r1 = int(m_row.group(1))
                r2 = int(m_row.group(2)) if m_row.group(2) else r1
                if r2 < r1:
                    return None, f"invalid row range R{r1}-R{r2}"
                matched_rows = []
                for ridx in range(r1, r2 + 1):
                    rm = re.search(rf"^R{ridx}:\s*(.+)$", sheet_body, re.M)
                    if rm:
                        matched_rows.append(rm.group(1))
                if not matched_rows:
                    return None, f"loc row 'R{r1}' not found in sheet '{sname}'"
                return "\n".join(matched_rows), ""
            return None, f"unparsed or cell-specific Excel loc '{loc_s}'"
        return sheet_body, ""

    return ext_text, ""


def _parse_xlsx_loc_filter(loc: str) -> Tuple[Optional[str], Optional[Tuple[int, int]], Optional[int], bool]:
    """
    Parse optional Sheet name, row range, and column index from an Excel loc string.
    Preserves delimiter semantics:
    - 'Sheet:成本!C2', 'Sheet:成本!$C$2', '成本!R2', '成本:C2' ('!' or ':' before ref) -> cell (R2 = col R row 2)
    - 'Sheet:成本 R2', 'Sheet:成本 R2-R5' (whitespace/comma before R<n>) -> row range (R2 = row 2)
    - 'Sheet:成本' -> whole sheet
    Returns (sheet_name, row_range, col_idx, parse_ok).
    """
    loc_s = loc.strip()
    if not loc_s:
        return None, None, None, False

    sname: Optional[str] = None
    rest = loc_s
    prefer_cell = True
    has_coord_sep = False

    m_sheet = re.match(r"^Sheet\s*:\s*([^,\s!:]+)(.*)$", loc_s, re.I)
    if m_sheet:
        sname = m_sheet.group(1)
        tail = m_sheet.group(2).lstrip(" \t")
        if not tail:
            return sname, None, None, True
        if tail[0] in ("!", ":"):
            prefer_cell = True
            has_coord_sep = True
            rest = tail[1:].strip()
        elif tail[0] == ",":
            prefer_cell = False
            has_coord_sep = True
            rest = tail[1:].strip()
        else:
            prefer_cell = False
            rest = tail.strip()
    elif "!" in loc_s:
        part_s, part_r = loc_s.split("!", 1)
        sname = part_s.strip()
        rest = part_r.strip()
        prefer_cell = True
        has_coord_sep = True
    elif ":" in loc_s:
        part_s, part_r = loc_s.split(":", 1)
        sname = part_s.strip()
        rest = part_r.strip()
        prefer_cell = True
        has_coord_sep = True
    else:
        prefer_cell = False
        rest = loc_s

    if has_coord_sep and (not sname or not rest):
        return sname, None, None, False
    if not rest:
        return sname, None, None, bool(sname)

    m_row_range = re.match(r"^R(\d+)\s*[-~]\s*R?(\d+)$", rest, re.I)
    if m_row_range:
        r1 = int(m_row_range.group(1))
        r2 = int(m_row_range.group(2))
        if r2 < r1 or r1 < 1:
            return sname, None, None, False
        return sname, (r1, r2), None, True

    m_single_row = re.match(r"^R(\d+)$", rest, re.I)
    if m_single_row and not prefer_cell:
        rnum = int(m_single_row.group(1))
        if rnum < 1:
            return sname, None, None, False
        return sname, (rnum, rnum), None, True

    m_cell = re.match(r"^\$?([A-Za-z]{1,3})\$?(\d+)$", rest)
    if m_cell:
        col_idx = scanner._col_letters_to_index(m_cell.group(1))
        rnum = int(m_cell.group(2))
        if rnum < 1:
            return sname, None, None, False
        return sname, (rnum, rnum), col_idx, True

    return sname, None, None, False


def _verify_quote_in_xlsx_full(entry: Dict[str, Any], expected_hash: str, loc: str, quote: str) -> Tuple[bool, str]:
    """
    Verify quote against the exact bound version of an .xlsx workbook:
    - Recomputes sha256 on the actual bytes read (rejects if file changed since scan!)
    - Shares ONE ZipBudget across workbook & sheets
    - Streams with keep_rows=False and matches declared Sheet / row / cell ($C$2) loc strictly
    """
    sname, row_range, col_idx, parse_ok = _parse_xlsx_loc_filter(loc)
    if not parse_ok:
        return False, f"invalid or unsupported Excel loc '{loc}'"
    try:
        raw = scanner.read_target_bytes_multi_zip(entry["path"])
        actual_hash = scanner.sha256_bytes(raw)
        if actual_hash != expected_hash or actual_hash != entry.get("sha256"):
            return False, "workbook bytes changed since scan (hash mismatch)"
        budget = scanner.ZipBudget(max_depth=1, max_bytes=scanner.DEFAULT_MAX_OOXML_TOTAL_BYTES, max_entries=500)
        with zipfile.ZipFile(io.BytesIO(raw)) as zf:
            sheets, shared, xf_formats, date1904 = scanner._load_xlsx_sheets(zf, budget)
            if sname:
                targets = [(n, p) for n, p in sheets if n == sname]
                if not targets:
                    return False, f"sheet '{sname}' not found in workbook"
            else:
                targets = sheets
            qmatcher = {"raw_quote": quote, "norm_quote": normalize_ws(quote), "rows": row_range, "col": col_idx}
            for _, spath in targets:
                sres = scanner._stream_xlsx_sheet(
                    zf, spath, shared, xf_formats, date1904, budget,
                    keep_rows=False, quote_matcher=qmatcher,
                )
                if sres["quote_matched"]:
                    return True, ""
    except Exception as exc:
        return False, f"workbook verification error: {exc}"
    return False, f"quote not found at loc '{loc}' in workbook"


def _verify_quote_in_xls_full(entry: Dict[str, Any], expected_hash: str, loc: str, quote: str) -> Tuple[bool, str]:
    sname, row_range, col_idx, parse_ok = _parse_xlsx_loc_filter(loc)
    if not parse_ok:
        return False, f"invalid or unsupported Excel loc '{loc}'"
    try:
        raw = scanner.read_target_bytes_multi_zip(entry["path"])
        actual_hash = scanner.sha256_bytes(raw)
        if actual_hash != expected_hash or actual_hash != entry.get("sha256"):
            return False, "workbook bytes changed since scan (hash mismatch)"
        pkgs = scanner.optional_packages_status()
        parsed = scanner._read_xls_sheets_data(raw, pkgs)
        targets = [s for s in parsed["sheets"] if not sname or s["name"] == sname]
        if sname and not targets:
            return False, f"sheet '{sname}' not found in .xls workbook"
        norm_q = normalize_ws(quote)
        for sh in targets:
            for rnum, cmap in sh["rows"]:
                if row_range is not None and not (row_range[0] <= rnum <= row_range[1]):
                    continue
                if col_idx is not None:
                    cv = cmap.get(col_idx, "")
                    if cv and scanner._cell_matches_quote(cv, quote, norm_q):
                        return True, ""
                else:
                    if any(scanner._cell_matches_quote(cv, quote, norm_q) for cv in cmap.values()):
                        return True, ""
    except Exception as exc:
        return False, f".xls verification error: {exc}"
    return False, f"quote not found at loc '{loc}' in .xls workbook"


def _path_matches_excluded_dir(path_str: str, exclude_names: List[str]) -> bool:
    if not exclude_names or not path_str:
        return False
    ex_set = set(exclude_names)
    layers = path_str.split("::")
    # Check outer disk path AND every nested zip archive layer!
    for idx, layer in enumerate(layers):
        if idx == 0:
            parent_parts = Path(layer).parts[:-1]
        else:
            parent_parts = tuple(layer.split("/")[:-1])
        if any(part in ex_set for part in parent_parts):
            return True
    return False


def _resolve_legacy_known_path(
    src: Dict[str, Any],
    kp: Dict[str, str],
    mindex: Optional[Dict[str, Any]] = None,
) -> Tuple[str, str]:
    """
    Resolve legacy bare file/hash bindings -> (resolved_path, status).
    Status values:
    - "ok": unambiguously resolved (or neither key present -> resolved_path="")
    - "conflict": keys disagree & cannot prove both prohibited (downgrade to needs_confirm + stale, never exclude!)
    - "prohibited": ALL present conflicting candidates are excluded or secret-withheld (safe to purge & exclude!)
    """
    src_file = str(src.get("file", ""))
    src_hash = str(src.get("content_hash", ""))

    def _matches_src(cand: str) -> str:
        if not cand:
            return ""
        raw_src = src_file.replace("\\", "/")
        norm_cand = cand.replace("\\", "/")
        outer_src = raw_src.split("::")[0]
        is_abs_src = outer_src.startswith("/") or bool(re.match(r"^[A-Za-z]:/", outer_src))
        if is_abs_src:
            if norm_cand == raw_src:
                return cand
            try:
                src_res = str(Path(outer_src).resolve()) + (
                    "::" + "::".join(raw_src.split("::")[1:]) if "::" in raw_src else ""
                )
                cand_outer = norm_cand.split("::")[0]
                cand_res = str(Path(cand_outer).resolve()) + (
                    "::" + "::".join(norm_cand.split("::")[1:]) if "::" in norm_cand else ""
                )
                if cand_res == src_res:
                    return cand
            except OSError:
                pass
            return ""
        norm_src = raw_src.lstrip("/")
        if "/" in norm_src or "::" in norm_src:
            if norm_cand == norm_src or norm_cand.endswith("/" + norm_src) or norm_cand.endswith("::" + norm_src):
                return cand
        elif Path(norm_cand.split("::")[-1]).name == Path(norm_src.split("::")[-1]).name:
            return cand
        return ""

    c_file = _matches_src(kp.get(src_file, ""))
    c_hash = _matches_src(kp.get(src_hash, ""))
    if not c_file and not c_hash:
        return "", "ok"
    if c_file and not c_hash:
        return c_file, "ok"
    if c_hash and not c_file:
        return c_hash, "ok"
    if c_file == c_hash:
        return c_file, "ok"

    # Conflict: c_file != c_hash! Disambiguate strictly via manifest state + excluded dir list
    if mindex is not None:
        exclude_names = mindex["raw"].get("exclude_names", [])

        def _is_clean_active(cand_p: str) -> bool:
            if _path_matches_excluded_dir(cand_p, exclude_names):
                return False
            ent = mindex["by_path"].get(cand_p)
            return bool(
                ent
                and ent.get("sha256") == src_hash
                and not ent.get("withheld_for_secret")
                and ent.get("status") in ("extracted", "partial")
            )

        def _is_prohibited(cand_p: str) -> bool:
            if _path_matches_excluded_dir(cand_p, exclude_names):
                return True
            ent = mindex["by_path"].get(cand_p)
            return bool(ent and (ent.get("withheld_for_secret") or ent.get("status") == "excluded"))

        ok_f = _is_clean_active(c_file)
        ok_h = _is_clean_active(c_hash)
        if ok_h and not ok_f:
            return c_hash, "ok"
        if ok_f and not ok_h:
            return c_file, "ok"
        if _is_prohibited(c_file) and _is_prohibited(c_hash):
            return c_hash, "prohibited"
    return "", "conflict"


def verify_source_against_manifest(
    out_dir: Path,
    src: Dict[str, Any],
    mindex: Dict[str, Any],
    known_paths: Optional[Dict[str, str]] = None,
    allow_legacy_kp: bool = False,
    tmp_dir: Optional[Path] = None,
) -> Tuple[Optional[str], bool]:
    """
    Verify document/paraphrase source against manifest.json, exclude_names, loc unit, and quote text.
    Returns (error_message_or_None, is_prohibited_secret_or_excluded).
    """
    if src.get("source_type") not in ("document", "paraphrase"):
        return None, False

    src_hash = str(src.get("content_hash") or "").strip()
    if src_hash:
        for mf in mindex["raw"].get("files", []):
            if isinstance(mf, dict) and mf.get("sha256") == src_hash and mf.get("withheld_for_secret"):
                return f"source '{src['file']}' content_hash is withheld due to secret signals", True
        vis_pre_p = wg.assert_no_symlink_chain(out_dir, ".cache/vision_status.json")
        if vis_pre_p.exists():
            try:
                vis_pre_data = json.loads(wg.read_text_nofollow(out_dir, ".cache/vision_status.json"))
                if any(
                    isinstance(it, dict) and it.get("sha256") == src_hash and it.get("withheld_for_secret")
                    for it in (vis_pre_data.get("items") or {}).values()
                ):
                    return f"source '{src['file']}' vision content_hash is withheld due to secret signals", True
            except Exception as exc:
                return f"vision_status verification error for '{src['file']}': {exc}", False

    exclude_names = mindex["raw"].get("exclude_names", [])
    kp = known_paths or {}
    # Historical path binding MUST match exact (file, content_hash) on new submissions;
    # existing store reconcile/validate may migrate verified legacy bare keys without letting conflicts exclude intact files!
    hist_path = kp.get(f"{src['file']}|{src.get('content_hash', '')}", "")
    if not hist_path and allow_legacy_kp:
        hist_path, legacy_status = _resolve_legacy_known_path(src, kp, mindex=mindex)
        if legacy_status == "prohibited":
            return f"all conflicting legacy bindings for '{src['file']}' are excluded or withheld", True
        if legacy_status == "conflict":
            return f"conflicting legacy bindings for '{src['file']}' (needs manual confirmation)", False
    if _path_matches_excluded_dir(src["file"], exclude_names) or _path_matches_excluded_dir(hist_path, exclude_names):
        return f"source '{src['file']}' resides in an excluded directory", True

    # Only historically bound paths (or explicit abs paths checked inside match_manifest_entry) disable relative suffix/basename matching
    has_bound_path = bool(hist_path)
    lookup_key = hist_path if hist_path else src["file"]
    entry, err = match_manifest_entry(
        lookup_key,
        src.get("content_hash", ""),
        mindex,
        allow_basename_fallback=not has_bound_path,
    )
    if entry is None:
        return err, False
    if entry.get("withheld_for_secret"):
        return f"source '{src['file']}' is withheld due to secret signals", True
    if entry.get("status") == "excluded":
        return f"source '{src['file']}' is excluded from allowed inputs", True
    if entry.get("status") not in ("extracted", "partial", "failed"):
        return f"source '{src['file']}' has non-readable status '{entry.get('status')}'", False
    if entry.get("sha256") != src.get("content_hash"):
        return f"source '{src['file']}' content_hash mismatch (expected {entry.get('sha256')}, got {src.get('content_hash')})", False

    # Check if quote comes from an approved vision transcript in .cache/vision_status.json
    vis_p = wg.assert_no_symlink_chain(out_dir, ".cache/vision_status.json")
    if vis_p.exists():
        try:
            vis_data = json.loads(wg.read_text_nofollow(out_dir, ".cache/vision_status.json"))
            items_list = list(vis_data.get("items", {}).values())
            target_sha = str(entry.get("sha256") or "")
            # Reject immediately if ANY record matching this sha256 (or same path+sha256) is withheld for secret
            if any(
                isinstance(it, dict)
                and it.get("withheld_for_secret")
                and (
                    (target_sha and it.get("sha256") == target_sha)
                    or (it.get("path") == entry.get("path") and it.get("sha256") == entry.get("sha256"))
                )
                for it in items_list
            ):
                return f"source '{src['file']}' vision extract is withheld due to secret signals", True
            for item in items_list:
                if (
                    isinstance(item, dict)
                    and item.get("path") == entry.get("path")
                    and item.get("sha256") == entry.get("sha256")
                    and item.get("unit") == src.get("loc")
                    and item.get("status") == "extracted"
                    and not item.get("withheld_for_secret")
                    and item.get("extracted_text_file")
                ):
                    raw_src_bytes = scanner.read_target_bytes_multi_zip(entry["path"])
                    if scanner.sha256_bytes(raw_src_bytes) != entry.get("sha256"):
                        return f"source '{src['file']}' image bytes changed since scan", False
                    vraw = wg.read_bytes_nofollow(out_dir, item["extracted_text_file"])
                    if item.get("extracted_text_sha256") and wg.sha256_bytes(vraw) != item.get("extracted_text_sha256"):
                        return f"vision excerpt hash mismatch for '{src['file']}' ({item['unit']})", False
                    vtext = vraw.decode("utf-8", errors="replace")
                    if scanner.quote_matches_text(vtext, src["quote"]):
                        return None, False
        except Exception:
            pass

    if entry.get("status") not in ("extracted", "partial"):
        return f"source '{src['file']}' has non-readable status '{entry.get('status')}'", False

    trel = str(entry.get("extracted_text_file", ""))
    if (
        not trel
        or not trel.startswith(".cache/extracted/")
        or ".." in trel
        or "/" in trel[len(".cache/extracted/"):]
    ):
        return f"extracted text cache missing or invalid path for '{src['file']}' (cannot verify quote)", False
    tpath = wg.assert_no_symlink_chain(out_dir, trel)
    if not tpath.exists():
        return f"extracted text cache missing for '{src['file']}' (cannot verify quote)", False

    # For ALL .xlsx / .xls sources, verify strictly against exact workbook bytes + cell/row/sheet filters!
    if entry.get("ext") == ".xlsx":
        ok, xerr = _verify_quote_in_xlsx_full(entry, src.get("content_hash", ""), src["loc"], src["quote"])
        if ok:
            return None, False
        return xerr, False
    if entry.get("ext") == ".xls":
        ok, xerr = _verify_quote_in_xls_full(entry, src.get("content_hash", ""), src["loc"], src["quote"])
        if ok:
            return None, False
        return xerr, False

    # For ALL plain-text / CSV sources, verify directly against full untruncated, unstripped original bytes!
    if entry.get("ext") in scanner.SUPPORTED_TEXT_EXTS:
        try:
            raw_txt_bytes = scanner.read_target_bytes_multi_zip(entry["path"])
            actual_txt_hash = scanner.sha256_bytes(raw_txt_bytes)
            if actual_txt_hash != src.get("content_hash", "") or actual_txt_hash != entry.get("sha256"):
                return f"source '{src['file']}' text bytes changed since scan (hash mismatch)", False
            raw_txt_full, txt_warn = scanner.decode_bytes(raw_txt_bytes)
            if txt_warn == "likely_binary_or_unrecognized_encoding":
                return f"source '{src['file']}' text decoding failed", False
        except Exception as exc:
            return f"text verification error for '{src['file']}': {exc}", False

        # Preserve physical lines uniformly across CRLF / CR / LF while stripping optional BOM
        raw_norm = raw_txt_full.lstrip("\ufeff").replace("\r\n", "\n").replace("\r", "\n")

        if entry.get("ext") == ".csv":
            lines = raw_norm.split("\n")
            total_lines = len(lines)
            m_line = re.match(r"^(?:Line\s*|L)(\d+)(?:\s*[-~]\s*(?:Line\s*|L)?(\d+))?\b", src["loc"].strip(), re.I)
            if m_line:
                req_start = int(m_line.group(1))
                req_end = int(m_line.group(2)) if m_line.group(2) else req_start
                if req_start < 1 or req_end < req_start or req_end > total_lines:
                    return f"loc line range 'L{req_start}-L{req_end}' invalid or out of range (1..{total_lines}) in '{src['file']}'", False
            else:
                req_start, req_end = 1, total_lines

            cur_line = [0]
            def _csv_line_iter() -> Iterator[str]:
                for i, ln in enumerate(lines, 1):
                    cur_line[0] = i
                    yield ln + ("\n" if i < total_lines else "")

            prev_limit = csv.field_size_limit()
            try:
                csv.field_size_limit(max(prev_limit, scanner.DEFAULT_MAX_OOXML_TOTAL_BYTES))
                prev_end = 0
                for row in csv.reader(_csv_line_iter()):
                    start_line = prev_end + 1
                    end_line = cur_line[0]
                    prev_end = end_line
                    if end_line < req_start or start_line > req_end:
                        continue
                    cell_line = start_line
                    for cell in row:
                        c_start = cell_line
                        c_end = cell_line + cell.count("\n")
                        cell_line = c_end
                        if not cell or c_end < req_start or c_start > req_end:
                            continue
                        if "\n" in cell:
                            cell_lines = cell.split("\n")
                            lo = max(0, req_start - c_start)
                            hi = min(len(cell_lines) - 1, req_end - c_start)
                            cand = "\n".join(cell_lines[lo : hi + 1])
                        else:
                            cand = cell
                        if cand and scanner.quote_matches_text(cand, src["quote"]):
                            return None, False
            except csv.Error as exc:
                return f"CSV parse error in '{src['file']}': {exc}", False
            finally:
                csv.field_size_limit(prev_limit)
            return f"quote not found at loc '{src['loc']}' in '{src['file']}'", False

        unit_slice, loc_err = _extract_loc_unit_slice(raw_norm, src["loc"])
        if unit_slice is not None and scanner.quote_matches_text(unit_slice, src["quote"]):
            return None, False
        if unit_slice is None:
            return f"{loc_err} in '{src['file']}'", False
        return f"quote not found at loc '{src['loc']}' in '{src['file']}'", False

    # For converted/structured documents (HTML, DOCX, PPTX, PDF) — especially when truncated ('partial') —
    # re-extract from hash-verified original bytes so truncation NEVER bisects formatted values like '1,800,000' -> '1,'!
    if entry.get("ext") in scanner.SUPPORTED_HTML_EXTS or entry.get("ext") in (".docx", ".pptx", ".pdf"):
        try:
            raw_doc_bytes = scanner.read_target_bytes_multi_zip(entry["path"])
            actual_doc_hash = scanner.sha256_bytes(raw_doc_bytes)
            if actual_doc_hash != src.get("content_hash", "") or actual_doc_hash != entry.get("sha256"):
                return f"source '{src['file']}' document bytes changed since scan (hash mismatch)", False
            pkgs = scanner.optional_packages_status()
            real_p = Path(entry["path"]) if "::" not in entry["path"] and Path(entry["path"]).exists() else None
            re_ext = scanner.extract_single_bytes(
                entry["path"], entry.get("ext", ""), raw_doc_bytes, pkgs, real_path=real_p, tmp_dir=tmp_dir
            )
            if re_ext.get("metadata", {}).get("markitdown_skipped_no_disk_tmp"):
                return f"requires_separate_verification_without_disk_tmp for '{src['file']}'", False
            full_doc_text = re_ext.get("text", "")
            if not full_doc_text:
                return f"re-extraction produced empty text for '{src['file']}'", False
            unit_slice, loc_err = _extract_loc_unit_slice(full_doc_text, src["loc"])
            if unit_slice is not None and scanner.quote_matches_text(unit_slice, src["quote"]):
                return None, False
            if unit_slice is None:
                return f"{loc_err} in '{src['file']}'", False
            return f"quote not found at loc '{src['loc']}' in '{src['file']}'", False
        except Exception as exc:
            return f"document verification error for '{src['file']}': {exc}", False

    ext_text = wg.read_text_nofollow(out_dir, trel)
    unit_slice, loc_err = _extract_loc_unit_slice(ext_text, src["loc"])
    if unit_slice is not None and scanner.quote_matches_text(unit_slice, src["quote"]):
        return None, False

    if unit_slice is None:
        return f"{loc_err} in '{src['file']}'", False
    return f"quote not found at loc '{src['loc']}' in '{src['file']}'", False


def next_fact_id(existing_ids: set[str]) -> str:
    max_num = 0
    for fid in existing_ids:
        m = re.match(r"^F-(\d+)$", fid)
        if m:
            max_num = max(max_num, int(m.group(1)))
    return f"F-{max_num + 1:03d}"


def validate_decisions_payload(decisions_data: Any) -> List[str]:
    errs: List[str] = []
    if not isinstance(decisions_data, dict) or not isinstance(decisions_data.get("decisions"), dict):
        return ["user_decisions.json must contain a 'decisions' object"]

    for fid, dec in decisions_data["decisions"].items():
        if not isinstance(fid, str) or not FACT_ID_RE.match(fid):
            errs.append(f"user_decisions: invalid fact_id key '{fid}'")
            continue
        if not isinstance(dec, dict):
            errs.append(f"user_decisions[{fid}]: entry must be an object")
            continue
        d_type = dec.get("decision")
        if d_type not in ALLOWED_DECISIONS:
            errs.append(f"user_decisions[{fid}]: invalid decision '{d_type}'")
        if not isinstance(dec.get("bound_evidence_hashes"), list):
            errs.append(f"user_decisions[{fid}]: missing list 'bound_evidence_hashes'")
        if not isinstance(dec.get("bound_fact_snapshot"), dict):
            errs.append(f"user_decisions[{fid}]: missing dict 'bound_fact_snapshot'")
        ov = dec.get("override_fields", {})
        if not isinstance(ov, dict):
            errs.append(f"user_decisions[{fid}]: override_fields must be object")
        else:
            bad_ov = set(ov.keys()) - ALLOWED_OVERRIDABLE_FIELDS
            if bad_ov:
                errs.append(f"user_decisions[{fid}]: invalid override_fields {sorted(bad_ov)}")
    return errs


def ensure_complete_store_files(out_dir: Path) -> Optional[str]:
    missing = [name for name in ("meta.json", "facts.jsonl", "user_decisions.json") if not (out_dir / name).exists()]
    if missing:
        return f"Incomplete fact store in '{out_dir}': missing {', '.join(missing)}. Run bootstrap/init first (or restore missing files)."
    return None


def _invalidate_review_snapshot(out_dir: Path) -> None:
    snap_p = wg.assert_no_symlink_chain(out_dir, ".cache/review_snapshot.json")
    if snap_p.exists():
        snap_p.unlink(missing_ok=True)


def _check_workflow_ready_for_store(out_dir: Path) -> Optional[str]:
    wf_path = wg.assert_no_symlink_chain(out_dir, wg.WORKFLOW_STATE_REL)
    manifest_path = wg.assert_no_symlink_chain(out_dir, ".cache/manifest.json")
    if not wf_path.exists() or not manifest_path.exists():
        return "No completed scan evidence found (.cache/workflow_state.json and .cache/manifest.json are required); run bootstrap or scan first."
    wf = wg.load_workflow_state(out_dir)
    if wf.get("scan_status") != "completed":
        return "Scan did not complete cleanly (scan_status != completed); run bootstrap or scan first."
    live_msha = wg.sha256_bytes(wg.read_bytes_nofollow(out_dir, ".cache/manifest.json"))
    if not wf.get("manifest_sha256") or wf.get("manifest_sha256") != live_msha:
        return "manifest.json changed outside completed scan workflow; re-run scan first."
    if wf.get("should_pause") and not wf.get("checkpoint_a_cleared"):
        reasons = "; ".join(wf.get("pause_reasons", []))
        return f"STOP_AND_WAIT_FOR_USER_CHECKPOINT_A: unresolved pause triggers ({reasons}). Wait for user decision and run ack-pause or narrow scope."
    if wf.get("pending_release_revocation"):
        return f"Pending release revocation ({wf.get('pending_release_revocation')}); run reconcile before modifying or publishing store deliverables."
    return None


def _init_unlocked(
    out_dir: Path,
    role: str,
    period: str,
    source_dirs: List[str],
    framework: str,
    force: bool,
) -> Dict[str, Any]:
    recover_pending_txn(out_dir)
    meta_path = wg.assert_no_symlink_chain(out_dir, "meta.json")
    facts_path = wg.assert_no_symlink_chain(out_dir, "facts.jsonl")
    decisions_path = wg.assert_no_symlink_chain(out_dir, "user_decisions.json")
    sub_map_path = wg.assert_no_symlink_chain(out_dir, ".cache/submission_map.json")

    core_files = (meta_path, facts_path, decisions_path)
    any_trace = any(p.exists() for p in (*core_files, sub_map_path))
    if any_trace and not all(p.exists() for p in core_files):
        missing = [p.name for p in core_files if not p.exists()]
        raise RuntimeError(
            f"Incomplete existing fact store in '{out_dir}': missing {', '.join(missing)}. "
            "Refusing to overwrite with empty files; restore missing files or choose a new output directory."
        )

    existing_meta = json.loads(wg.read_text_nofollow(out_dir, "meta.json")) if meta_path.exists() else {}
    existing_facts = parse_jsonl_text(wg.read_text_nofollow(out_dir, "facts.jsonl"), "facts.jsonl") if facts_path.exists() else []
    existing_decisions = (
        json.loads(wg.read_text_nofollow(out_dir, "user_decisions.json")).get("decisions", {})
        if decisions_path.exists()
        else {}
    )

    norm_sources = [str(Path(s).expanduser().resolve()) for s in source_dirs if s != ""]
    existing_src_list = [str(Path(s).expanduser().resolve()) for s in existing_meta.get("source_dirs", []) if s != ""]
    sources_changed = bool(norm_sources and existing_src_list and set(norm_sources) != set(existing_src_list))
    if existing_meta and not force and sources_changed:
        raise wg.WorkspaceError(
            "SOURCE_MISMATCH",
            f"Workspace '{out_dir}' is already bound to source_dirs={existing_src_list}; refusing to mix sources={norm_sources} without --force.",
            {"existing_sources": existing_src_list, "requested_sources": norm_sources},
        )
    if (existing_facts or existing_decisions) and existing_meta and not force:
        role_changed = bool(role and role != existing_meta.get("subject_person"))
        period_changed = bool(period and period != existing_meta.get("report_period"))
        if role_changed or period_changed:
            raise RuntimeError(
                "Output directory already contains non-empty facts/decisions for "
                f"role='{existing_meta.get('subject_person')}', period='{existing_meta.get('report_period')}', "
                f"sources={existing_src_list}. Use a new directory or pass --force."
            )

    meta = dict(existing_meta)
    meta.update({
        "schema_version": "1.3",
        "suite": wg.SUITE_NAME,
        "subject_person": role or existing_meta.get("subject_person", "职场人"),
        "report_period": period or existing_meta.get("report_period", f"{dt.date.today().year}-01-01 ~ {dt.date.today().isoformat()}"),
        "source_dirs": norm_sources or existing_meta.get("source_dirs", []),
        "custom_framework": [x.strip() for x in framework.split(",") if x.strip()] if framework else existing_meta.get("custom_framework", []),
        "store_version": existing_meta.get("store_version", 0) + 1,
        "updated_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    })
    writes: List[Tuple[Path, str]] = [(meta_path, json.dumps(meta, ensure_ascii=False, indent=2))]
    if not facts_path.exists():
        writes.append((facts_path, ""))
    if not decisions_path.exists():
        writes.append((decisions_path, json.dumps({"decisions": {}}, ensure_ascii=False, indent=2)))
    commit_txn_files(out_dir, writes)
    return meta


def cmd_resolve_output(args: argparse.Namespace) -> int:
    source_dirs = [Path(p).expanduser().resolve() for p in args.sources]
    for root_dir in source_dirs:
        if not root_dir.exists() or not root_dir.is_dir():
            print(f"[ERROR] Source directory not found: {root_dir}", file=sys.stderr)
            return 2
    try:
        info = wg.resolve_workspace_dir(
            sources=[str(p) for p in source_dirs],
            output=args.output if args.output != "" else None,
            initial_cwd=args.cwd if args.cwd != "" else None,
            create=False,
        )
    except wg.WorkspaceError as exc:
        print(json.dumps(exc.to_dict(), ensure_ascii=False), file=sys.stderr)
        return 2
    print(json.dumps(info, ensure_ascii=False, indent=2))
    return 0


def cmd_bootstrap(args: argparse.Namespace) -> int:
    source_dirs = [Path(p).expanduser().resolve() for p in args.sources]
    for root_dir in source_dirs:
        if not root_dir.exists() or not root_dir.is_dir():
            print(f"[ERROR] Source directory not found: {root_dir}", file=sys.stderr)
            return 2

    try:
        out_arg = args.output if args.output != "" else None
        cwd_arg = args.cwd if args.cwd != "" else None
        wg.resolve_workspace_dir(sources=[str(p) for p in source_dirs], output=out_arg, initial_cwd=cwd_arg, create=False)
        res_info = wg.resolve_workspace_dir(sources=[str(p) for p in source_dirs], output=out_arg, initial_cwd=cwd_arg, create=True)
        out_dir = Path(res_info["actual_output_dir"])
        with store_lock(out_dir, require_verified=False):
            meta = _init_unlocked(
                out_dir=out_dir,
                role=args.role,
                period=args.period,
                source_dirs=[str(p) for p in source_dirs],
                framework=args.framework,
                force=args.force,
            )
            receipt = scanner._run_scan_locked(
                out_dir=out_dir,
                source_dirs=source_dirs,
                exclude_dirs=args.exclude_dirs,
                max_zip_depth=args.max_zip_depth,
                max_zip_bytes=args.max_zip_bytes,
                max_file_bytes=args.max_file_bytes,
                max_chars_per_file=args.max_chars_per_file,
                resolved_info=res_info,
                force=bool(args.force),
            )
            _invalidate_review_snapshot(out_dir)
    except wg.WorkspaceError as exc:
        print(json.dumps(exc.to_dict(), ensure_ascii=False), file=sys.stderr)
        return 2

    payload = {
        "actual_output_dir": str(out_dir),
        "source_dirs_readonly": [str(p) for p in source_dirs],
        "auto_nested_in_parent": bool(res_info.get("auto_nested_in_parent")),
        "workspace_mode": res_info.get("mode"),
        "subject_person": meta.get("subject_person"),
        "report_period": meta.get("report_period"),
        "scan_id": receipt["scan_id"],
        "receipt": receipt,
        "next_action": receipt["next_action"],
    }
    print(json.dumps(payload, ensure_ascii=False, indent=2))
    return 0


def cmd_init(args: argparse.Namespace) -> int:
    source_dirs = [Path(p).expanduser().resolve() for p in (args.sources or []) if p != ""]
    for root_dir in source_dirs:
        if not root_dir.exists() or not root_dir.is_dir():
            print(f"[ERROR] Source directory not found: {root_dir}", file=sys.stderr)
            return 2

    try:
        res_info = wg.resolve_workspace_dir(
            sources=[str(p) for p in source_dirs],
            output=args.output if args.output != "" else None,
            initial_cwd=args.cwd if args.cwd != "" else None,
            create=True,
        )
        out_dir = Path(res_info["actual_output_dir"])
        with store_lock(out_dir, require_verified=False):
            _init_unlocked(
                out_dir=out_dir,
                role=args.role,
                period=args.period,
                source_dirs=[str(p) for p in source_dirs],
                framework=args.framework,
                force=args.force,
            )
    except wg.WorkspaceError as exc:
        print(json.dumps(exc.to_dict(), ensure_ascii=False), file=sys.stderr)
        return 2

    print(f"Initialized fact store in {out_dir}")
    return 0


def cmd_ack_pause(args: argparse.Namespace) -> int:
    out_dir = wg.validate_existing_workspace(Path(args.output).expanduser())
    with store_lock(out_dir):
        recover_pending_txn(out_dir)
        wf = wg.load_workflow_state(out_dir)
        if wf.get("scan_status") != "completed":
            print("[ERROR] Cannot ack Checkpoint A: no completed scan found.", file=sys.stderr)
            return 2
        if not args.scan_id or wf.get("scan_id") != args.scan_id:
            print(
                f"[ERROR] scan_id mismatch (expected '{wf.get('scan_id')}', got '{args.scan_id}').",
                file=sys.stderr,
            )
            return 2
        wf["checkpoint_a_cleared"] = True
        wf["checkpoint_a_note"] = args.note or "user_confirmed"
        wf["checkpoint_a_cleared_at"] = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        wg.save_workflow_state(out_dir, wf)
    print(json.dumps({
        "actual_output_dir": str(out_dir),
        "scan_id": wf.get("scan_id", ""),
        "checkpoint_a_cleared": True,
        "next_action": "RUN_RECONCILE_FIRST" if wf.get("pending_release_revocation") else "PROCEED_TO_BATCH_UPSERT",
    }, ensure_ascii=False))
    return 0


def cmd_upsert(args: argparse.Namespace) -> int:
    out_dir = wg.validate_existing_workspace(Path(args.output).expanduser())
    if not args.stdin and not args.input:
        print("[ERROR] Provide --input <jsonl> or --stdin.", file=sys.stderr)
        return 2

    with store_lock(out_dir):
        recover_pending_txn(out_dir)
        inc_err = ensure_complete_store_files(out_dir)
        if inc_err:
            print(f"[ERROR] {inc_err}", file=sys.stderr)
            return 2

        wf_err = _check_workflow_ready_for_store(out_dir)
        if wf_err:
            print(f"[ERROR] {wf_err}", file=sys.stderr)
            return 2

        tmp_dir = wg.ensure_dir_no_symlink(out_dir, ".cache/tmp", mode=0o700)
        meta_path = wg.assert_no_symlink_chain(out_dir, "meta.json")
        facts_path = wg.assert_no_symlink_chain(out_dir, "facts.jsonl")
        decisions_path = wg.assert_no_symlink_chain(out_dir, "user_decisions.json")
        sub_map_path = wg.assert_no_symlink_chain(out_dir, ".cache/submission_map.json")

        meta = json.loads(wg.read_text_nofollow(out_dir, "meta.json"))
        try:
            if args.stdin:
                raw_batch = parse_jsonl_text(sys.stdin.read(), "stdin.jsonl")
            else:
                raw_batch = load_jsonl(Path(args.input).expanduser().resolve())
        except ValueError as exc:
            print(f"[VALIDATION ERROR] {exc}", file=sys.stderr)
            return 2

        decisions_data = json.loads(wg.read_text_nofollow(out_dir, "user_decisions.json"))
        dec_errs = validate_decisions_payload(decisions_data)
        if dec_errs:
            for e in dec_errs:
                print(f"[VALIDATION ERROR] {e}", file=sys.stderr)
            return 2
        decisions: Dict[str, Any] = decisions_data["decisions"]

        mindex = build_manifest_index(out_dir)
        if mindex is None:
            print("[ERROR] .cache/manifest.json missing; run bootstrap or scan first.", file=sys.stderr)
            return 2
        existing_records = parse_jsonl_text(wg.read_text_nofollow(out_dir, "facts.jsonl"), "facts.jsonl")
        stored_src_pairs: set[Tuple[str, str]] = set()
        for r in existing_records:
            for s in r.get("sources", []):
                if isinstance(s, dict):
                    stored_src_pairs.add((s.get("file", ""), s.get("content_hash", "")))
        for dec in decisions.values():
            for sk in ("bound_fact_snapshot", "bound_post_snapshot"):
                snap = dec.get(sk)
                if isinstance(snap, dict):
                    for s in snap.get("sources", []):
                        if isinstance(s, dict):
                            stored_src_pairs.add((s.get("file", ""), s.get("content_hash", "")))

        sub_data = (
            json.loads(wg.read_text_nofollow(out_dir, ".cache/submission_map.json"))
            if sub_map_path.exists()
            else {"client_keys": {}, "fingerprints": {}, "known_paths": {}}
        )
        if "client_keys" not in sub_data:
            sub_data = {"client_keys": dict(sub_data), "fingerprints": {}, "known_paths": {}}
        ck_map: Dict[str, str] = sub_data.get("client_keys", {})
        fp_map: Dict[str, str] = sub_data.get("fingerprints", {})
        known_paths: Dict[str, str] = sub_data.get("known_paths", {})

        clean_batch: List[Tuple[str, Dict[str, Any]]] = []
        all_errors: List[str] = []
        seen_explicit_ids: set[str] = set()
        seen_client_keys: set[str] = set()

        for idx, raw_rec in enumerate(raw_batch, 1):
            rec = dict(raw_rec)
            client_key = str(rec.pop("client_key", "")).strip()
            if client_key:
                if client_key in seen_client_keys:
                    all_errors.append(f"line {idx}: duplicate client_key '{client_key}' in batch")
                seen_client_keys.add(client_key)

            explicit_id = str(rec.get("fact_id", "")).strip()
            if explicit_id:
                if explicit_id in seen_explicit_ids:
                    all_errors.append(f"line {idx}: duplicate fact_id '{explicit_id}' in batch")
                seen_explicit_ids.add(explicit_id)

            all_errors.extend(validate_fact_record(rec, idx, require_fact_id=False))
            if mindex is not None and isinstance(rec.get("sources"), list):
                for sidx, src in enumerate(rec["sources"], 1):
                    if isinstance(src, dict) and src.get("source_type") in ("document", "paraphrase"):
                        is_existing_src = (src.get("file", ""), src.get("content_hash", "")) in stored_src_pairs
                        merr, _ = verify_source_against_manifest(
                            out_dir, src, mindex, known_paths=known_paths, allow_legacy_kp=is_existing_src, tmp_dir=tmp_dir
                        )
                        if merr:
                            all_errors.append(f"line {idx} source #{sidx}: {merr}")
            clean_batch.append((client_key, rec))

        if all_errors:
            for err in all_errors:
                print(f"[VALIDATION ERROR] {err}", file=sys.stderr)
            return 2

        by_id: Dict[str, Dict[str, Any]] = {r["fact_id"]: r for r in existing_records}
        order: List[str] = [r["fact_id"] for r in existing_records]

        # Bind ONLY previously unbound sources (migrate verified legacy keys for stored retries, never overwrite!)
        if mindex is not None:
            for _, rec in clean_batch:
                for src in rec.get("sources", []):
                    if isinstance(src, dict) and src.get("source_type") in ("document", "paraphrase"):
                        bind_key = f"{src['file']}|{src.get('content_hash', '')}"
                        if bind_key in known_paths:
                            continue
                        if (src.get("file", ""), src.get("content_hash", "")) in stored_src_pairs:
                            leg, leg_status = _resolve_legacy_known_path(src, known_paths, mindex=mindex)
                            if leg and leg_status == "ok":
                                known_paths.setdefault(bind_key, leg)
                                continue
                        ent, _ = match_manifest_entry(src["file"], src.get("content_hash", ""), mindex)
                        if ent and ent.get("path"):
                            known_paths.setdefault(bind_key, ent["path"])
        for r in existing_records:
            fp_map.setdefault(canonical_fingerprint(r), r["fact_id"])
        for fid_d, dec in decisions.items():
            if isinstance(dec.get("bound_fact_snapshot"), dict):
                fp_map.setdefault(canonical_fingerprint(dec["bound_fact_snapshot"]), fid_d)

        # Pre-reserve ALL explicit/mapped IDs before allocating new auto IDs (Bug 6)
        used_ids: set[str] = set(by_id.keys()) | set(decisions.keys()) | seen_explicit_ids | set(ck_map.values())

        stale_ids: List[str] = []
        id_mapping: List[Dict[str, str]] = []
        excluded_ids: set[str] = set()
        seen_resolved_batch_ids: set[str] = set()

        for idx, (client_key, rec) in enumerate(clean_batch, 1):
            rec = dict(rec)
            rec.setdefault("metric_detail", None)
            norm_sources = []
            for src in rec["sources"]:
                s = dict(src)
                s.setdefault("content_hash", "")
                norm_sources.append(s)
            rec["sources"] = norm_sources

            fp = canonical_fingerprint(rec)
            fid = rec.get("fact_id", "").strip()
            if not fid and client_key and client_key in ck_map:
                fid = ck_map[client_key]
            if not fid and fp in fp_map:
                fid = fp_map[fp]
            if not fid:
                fid = next_fact_id(used_ids)

            if fid in seen_resolved_batch_ids:
                print(f"[VALIDATION ERROR] line {idx}: resolved fact_id '{fid}' collides with another entry in same batch", file=sys.stderr)
                return 2
            seen_resolved_batch_ids.add(fid)

            rec["fact_id"] = fid
            used_ids.add(fid)
            if client_key:
                ck_map[client_key] = fid
            fp_map[fp] = fid
            id_mapping.append({"line": str(idx), "client_key": client_key, "fact_id": fid})

            if fid in decisions:
                dec = decisions[fid]
                bound_hashes = sorted(set(dec.get("bound_evidence_hashes", [])))
                curr_hashes = source_hashes_for(rec)
                bound_pre = dec.get("bound_fact_snapshot", {})
                bound_post = dec.get("bound_post_snapshot")
                curr_snap = fact_snapshot(rec)

                if dec.get("decision") == "confirm":
                    if bound_hashes == curr_hashes and bound_pre == curr_snap:
                        dec["stale"] = False
                        dec.pop("stale_reason", None)
                        rec["verify_state"] = "confirmed"
                    else:
                        dec["stale"] = True
                        dec["stale_reason"] = "evidence_or_claim_changed_since_confirm"
                        rec["verify_state"] = "needs_confirm"
                        stale_ids.append(fid)
                elif dec.get("decision") == "override":
                    # Check that ALL non-overridden fields and sources match bound_pre (Bug 1)!
                    ov_fields = set(dec.get("override_fields", {}).keys())
                    non_ov_match = all(
                        curr_snap.get(k) == bound_pre.get(k)
                        for k in ("topic", "subject", "fact_type", "status", "period", "claim", "metric_detail", "sources")
                        if k not in ov_fields
                    )
                    sources_match = (bound_hashes == curr_hashes) and (curr_snap.get("sources") == bound_pre.get("sources"))
                    exact_post_retry = (bound_post is not None and curr_snap == bound_post and bound_hashes == curr_hashes)

                    if (sources_match and non_ov_match) or exact_post_retry:
                        dec["stale"] = False
                        dec.pop("stale_reason", None)
                        for k, v in dec.get("override_fields", {}).items():
                            if k in ALLOWED_OVERRIDABLE_FIELDS:
                                rec[k] = v
                        rec["verify_state"] = dec.get("override_fields", {}).get("verify_state", "confirmed")
                    else:
                        dec["stale"] = True
                        dec["stale_reason"] = "unoverridden_fields_or_evidence_changed_since_override"
                        rec["verify_state"] = "needs_confirm"
                        stale_ids.append(fid)
                elif dec.get("decision") == "exclude":
                    if bound_hashes == curr_hashes and bound_pre.get("sources") == curr_snap.get("sources"):
                        dec["stale"] = False
                        dec.pop("stale_reason", None)
                        excluded_ids.add(fid)
                        by_id.pop(fid, None)
                        continue
                    else:
                        dec["stale"] = True
                        dec["stale_reason"] = "underlying_evidence_changed_since_exclude"
                        rec["verify_state"] = "needs_confirm"
                        stale_ids.append(fid)

            if fid not in by_id:
                order.append(fid)
            by_id[fid] = rec

        final_records = [by_id[fid] for fid in order if fid in by_id and fid not in excluded_ids]
        for idx, rec in enumerate(final_records, 1):
            errs = validate_fact_record(rec, idx, require_fact_id=True)
            if errs:
                for err in errs:
                    print(f"[POST-MERGE ERROR] {err}", file=sys.stderr)
                return 2

        meta["store_version"] = meta.get("store_version", 0) + 1
        meta["updated_at"] = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        commit_txn_files(out_dir, [
            (facts_path, serialize_jsonl(final_records)),
            (decisions_path, json.dumps({"decisions": decisions}, ensure_ascii=False, indent=2)),
            (sub_map_path, json.dumps({"client_keys": ck_map, "fingerprints": fp_map, "known_paths": known_paths}, ensure_ascii=False, indent=2)),
            (meta_path, json.dumps(meta, ensure_ascii=False, indent=2)),
        ])
        _invalidate_review_snapshot(out_dir)
        wg.revoke_releases(out_dir, release_root=None, reason="facts_upserted_after_release")

    print(json.dumps({
        "upserted": len(clean_batch),
        "total_facts": len(final_records),
        "excluded_count": len(excluded_ids),
        "stale_decisions_flagged": stale_ids,
        "id_mapping": id_mapping,
        "next_action": "PREPARE_REVIEW_OR_UPSERT_MORE",
    }, ensure_ascii=False))
    return 0


def cmd_apply_decision(args: argparse.Namespace) -> int:
    out_dir = wg.validate_existing_workspace(Path(args.output).expanduser())
    with store_lock(out_dir):
        recover_pending_txn(out_dir)
        inc_err = ensure_complete_store_files(out_dir)
        if inc_err:
            print(f"[ERROR] {inc_err}", file=sys.stderr)
            return 2

        meta_path = wg.assert_no_symlink_chain(out_dir, "meta.json")
        facts_path = wg.assert_no_symlink_chain(out_dir, "facts.jsonl")
        decisions_path = wg.assert_no_symlink_chain(out_dir, "user_decisions.json")

        records = parse_jsonl_text(wg.read_text_nofollow(out_dir, "facts.jsonl"), "facts.jsonl")
        target = next((r for r in records if r["fact_id"] == args.fact_id), None)
        if target is None:
            print(f"[ERROR] fact_id '{args.fact_id}' not found in active facts", file=sys.stderr)
            return 2

        override_fields: Dict[str, Any] = {}
        if args.override_json:
            override_fields = json.loads(args.override_json)
            bad_fields = set(override_fields.keys()) - ALLOWED_OVERRIDABLE_FIELDS
            if bad_fields:
                print(f"[ERROR] non-overridable fields: {sorted(bad_fields)}", file=sys.stderr)
                return 2

        pre_decision_snapshot = fact_snapshot(target)
        bound_hashes = source_hashes_for(target)

        if args.decision == "confirm":
            target["verify_state"] = "confirmed"
            post_snapshot = fact_snapshot(target)
            new_records = records
        elif args.decision == "exclude":
            post_snapshot = pre_decision_snapshot
            new_records = [r for r in records if r["fact_id"] != args.fact_id]
        elif args.decision == "override":
            for k, v in override_fields.items():
                target[k] = v
            if "verify_state" not in override_fields:
                target["verify_state"] = "confirmed"
            errs = validate_fact_record(target, 1, require_fact_id=True)
            if errs:
                for err in errs:
                    print(f"[VALIDATION ERROR] {err}", file=sys.stderr)
                return 2
            post_snapshot = fact_snapshot(target)
            new_records = records
        else:
            return 2

        decisions_data = json.loads(wg.read_text_nofollow(out_dir, "user_decisions.json"))
        decisions_data.setdefault("decisions", {})[args.fact_id] = {
            "decision": args.decision,
            "override_fields": override_fields,
            "reason": args.reason or "",
            "bound_evidence_hashes": bound_hashes,
            "bound_fact_snapshot": pre_decision_snapshot,
            "bound_post_snapshot": post_snapshot,
            "stale": False,
            "updated_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }

        meta = json.loads(wg.read_text_nofollow(out_dir, "meta.json"))
        meta["store_version"] = meta.get("store_version", 0) + 1
        meta["updated_at"] = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        commit_txn_files(out_dir, [
            (facts_path, serialize_jsonl(new_records)),
            (decisions_path, json.dumps(decisions_data, ensure_ascii=False, indent=2)),
            (meta_path, json.dumps(meta, ensure_ascii=False, indent=2)),
        ])
        _invalidate_review_snapshot(out_dir)
        wg.revoke_releases(out_dir, release_root=None, reason=f"decision_{args.decision}_applied_after_release")

    print(f"Applied decision '{args.decision}' to {args.fact_id}")
    return 0


def _redact_snapshot(snap: Dict[str, Any]) -> Dict[str, Any]:
    """Strip all free-text fields (topic, subject, period, claim, metric_detail, loc, quotes) for prohibited records."""
    return {
        "topic": "[REDACTED]",
        "subject": "[REDACTED]",
        "fact_type": snap.get("fact_type", "metric"),
        "status": "unknown",
        "period": "[REDACTED]",
        "claim": "[REDACTED_DUE_TO_WITHHELD_OR_EXCLUDED_SOURCE]",
        "metric_detail": None,
        "sources": [
            {
                "source_type": s.get("source_type", "document"),
                "file": s.get("file", ""),
                "loc": "[REDACTED]",
                "quote": "[REDACTED]",
                "content_hash": s.get("content_hash", ""),
            }
            for s in snap.get("sources", [])
            if isinstance(s, dict)
        ],
    }


def _reconcile_unlocked(out_dir: Path, tmp_dir: Optional[Path] = None) -> Tuple[List[str], List[str], bool]:
    """
    Reconcile active facts and archived decisions against latest manifest.json:
    - Prohibited sources (withheld_for_secret or excluded) are PURGED from facts.jsonl,
      fully redacted (topic/subject/period/claim/metric/quote) in user_decisions.json.
    - Changed/missing/unverified sources downgrade ONLY affected facts to needs_confirm.
    - Never touches previously delivered 版本_v* files.
    Returns (downgraded_ids, purged_restricted_ids, changed).
    """
    mindex = build_manifest_index(out_dir)
    if mindex is None:
        return [], [], False
    meta_path = wg.assert_no_symlink_chain(out_dir, "meta.json")
    facts_path = wg.assert_no_symlink_chain(out_dir, "facts.jsonl")
    decisions_path = wg.assert_no_symlink_chain(out_dir, "user_decisions.json")
    records = parse_jsonl_text(wg.read_text_nofollow(out_dir, "facts.jsonl"), "facts.jsonl")
    decisions_data = json.loads(wg.read_text_nofollow(out_dir, "user_decisions.json"))
    decisions = decisions_data.get("decisions", {})

    sub_map_path = wg.assert_no_symlink_chain(out_dir, ".cache/submission_map.json")
    sub_data = (
        json.loads(wg.read_text_nofollow(out_dir, ".cache/submission_map.json"))
        if sub_map_path.exists()
        else {"client_keys": {}, "fingerprints": {}, "known_paths": {}}
    )
    if not isinstance(sub_data, dict):
        sub_data = {"client_keys": {}, "fingerprints": {}, "known_paths": {}}
    if "client_keys" not in sub_data:
        sub_data = {"client_keys": dict(sub_data), "fingerprints": {}, "known_paths": {}}
    known_paths: Dict[str, str] = sub_data.setdefault("known_paths", {})
    sub_changed = False

    def _migrate_src_list(src_list: Any) -> None:
        nonlocal sub_changed
        if not isinstance(src_list, list):
            return
        for s in src_list:
            if not isinstance(s, dict) or s.get("source_type") not in ("document", "paraphrase"):
                continue
            bk = f"{s.get('file', '')}|{s.get('content_hash', '')}"
            if bk not in known_paths:
                leg, leg_status = _resolve_legacy_known_path(s, known_paths, mindex=mindex)
                if leg and leg_status == "ok":
                    known_paths[bk] = leg
                    sub_changed = True

    for rec in records:
        _migrate_src_list(rec.get("sources"))
    for dec in decisions.values():
        if isinstance(dec, dict):
            _migrate_src_list((dec.get("bound_fact_snapshot") or {}).get("sources") if isinstance(dec.get("bound_fact_snapshot"), dict) else None)
            _migrate_src_list((dec.get("bound_post_snapshot") or {}).get("sources") if isinstance(dec.get("bound_post_snapshot"), dict) else None)

    downgraded: List[str] = []
    purged: List[str] = []
    kept_records: List[Dict[str, Any]] = []
    changed = False

    for rec in records:
        fid = rec["fact_id"]
        prohibited_reasons: List[str] = []
        drift_reasons: List[str] = []

        for src in rec.get("sources", []):
            if src.get("source_type") not in ("document", "paraphrase"):
                continue
            err, is_prohibited = verify_source_against_manifest(
                out_dir, src, mindex, known_paths=known_paths, allow_legacy_kp=True, tmp_dir=tmp_dir
            )
            if is_prohibited:
                prohibited_reasons.append(err or "prohibited_source")
            elif err:
                drift_reasons.append(err)

        if prohibited_reasons:
            purged.append(fid)
            decisions[fid] = {
                "decision": "exclude",
                "override_fields": {},
                "reason": "auto_purged_withheld_or_excluded_source: " + "; ".join(sorted(set(prohibited_reasons))),
                "bound_evidence_hashes": source_hashes_for(rec),
                "bound_fact_snapshot": _redact_snapshot(fact_snapshot(rec)),
                "stale": False,
                "updated_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }
            changed = True
            continue

        if drift_reasons:
            if rec["verify_state"] != "needs_confirm":
                rec["verify_state"] = "needs_confirm"
                changed = True
            if fid in decisions and not decisions[fid].get("stale"):
                decisions[fid]["stale"] = True
                decisions[fid]["stale_reason"] = "; ".join(drift_reasons)
                changed = True
            if fid not in downgraded:
                downgraded.append(fid)

        kept_records.append(rec)

    for fid_d, dec in list(decisions.items()):
        before_dec = json.dumps(dec, sort_keys=True, ensure_ascii=False)
        prohibited_hits: List[str] = []
        for snap_key in ("bound_fact_snapshot", "bound_post_snapshot"):
            snap = dec.get(snap_key)
            if not isinstance(snap, dict):
                continue
            for src in snap.get("sources", []):
                if isinstance(src, dict) and src.get("source_type") in ("document", "paraphrase"):
                    err, is_prohibited = verify_source_against_manifest(
                        out_dir, src, mindex, known_paths=known_paths, allow_legacy_kp=True, tmp_dir=tmp_dir
                    )
                    if is_prohibited:
                        prohibited_hits.append(err or "prohibited_source")
        if prohibited_hits:
            for snap_key in ("bound_fact_snapshot", "bound_post_snapshot"):
                if isinstance(dec.get(snap_key), dict):
                    dec[snap_key] = _redact_snapshot(dec[snap_key])
            dec["override_fields"] = {}
            dec["reason"] = "auto_redacted_prohibited_source: " + "; ".join(sorted(set(prohibited_hits)))
            dec["stale"] = False
            after_dec = json.dumps(dec, sort_keys=True, ensure_ascii=False)
            if after_dec != before_dec:
                changed = True

    txn_writes: List[Tuple[Path, str]] = []
    if changed:
        meta = json.loads(wg.read_text_nofollow(out_dir, "meta.json"))
        meta["store_version"] = meta.get("store_version", 0) + 1
        meta["updated_at"] = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        txn_writes.extend([
            (facts_path, serialize_jsonl(kept_records)),
            (decisions_path, json.dumps(decisions_data, ensure_ascii=False, indent=2)),
            (meta_path, json.dumps(meta, ensure_ascii=False, indent=2)),
        ])
    if sub_changed and (changed or sub_map_path.exists()):
        txn_writes.append((sub_map_path, json.dumps(sub_data, ensure_ascii=False, indent=2)))
    if txn_writes:
        # Persist durable revocation obligation alongside store cleanup before revoking releases
        wf = wg.load_workflow_state(out_dir)
        wf["pending_release_revocation"] = (
            "prohibited_or_excluded_source_purged" if purged else "source_drift_reconciled"
        )
        wg.save_workflow_state(out_dir, wf)
        commit_txn_files(out_dir, txn_writes)
        _invalidate_review_snapshot(out_dir)

    # Invalidate cached style_profile.json only if intact & script-managed, preserving registry integrity for rebuilds
    sp_p = wg.assert_no_symlink_chain(out_dir, ".cache/style_profile.json")
    if sp_p.exists():
        try:
            sp_data = json.loads(wg.read_text_nofollow(out_dir, ".cache/style_profile.json"))
            bound_sources = sp_data.get("bound_sources", {})
            sp_stale = False
            for spath, shash in bound_sources.items():
                ent = mindex["by_path"].get(spath)
                if not ent or ent.get("withheld_for_secret") or ent.get("status") == "excluded" or ent.get("sha256") != shash:
                    sp_stale = True
                    break
            if sp_stale and not sp_data.get("stale"):
                sp_reg = wg.load_managed_registry(out_dir)
                if wg.is_managed_file_intact(out_dir, ".cache/style_profile.json", sp_reg):
                    sp_data["stale"] = True
                    sp_data["snippets"] = []
                    sp_data["stale_reason"] = "bound_style_source_changed_or_restricted"
                    wg.write_managed_file(
                        out_dir,
                        ".cache/style_profile.json",
                        json.dumps(sp_data, ensure_ascii=False, indent=2),
                        kind="style_profile",
                        encoding="utf-8",
                        mode=0o600,
                        allow_existing_managed=True,
                        reg=sp_reg,
                    )
                    wg.save_managed_registry(out_dir, sp_reg)
        except Exception:
            pass

    return downgraded, purged, changed


def cmd_reconcile(args: argparse.Namespace) -> int:
    out_dir = wg.validate_existing_workspace(Path(args.output).expanduser())
    with store_lock(out_dir):
        recover_pending_txn(out_dir)
        inc_err = ensure_complete_store_files(out_dir)
        if inc_err:
            print(f"[ERROR] {inc_err}", file=sys.stderr)
            return 2
        tmp_dir = wg.ensure_dir_no_symlink(out_dir, ".cache/tmp", mode=0o700)
        downgraded, purged, changed = _reconcile_unlocked(out_dir, tmp_dir=tmp_dir)
        live_snap = _compute_review_snapshot(out_dir)
        rel_reg = wg.load_releases_registry(out_dir)
        active_org_stale = any(
            not r.get("revoked")
            and r.get("release_root") == wg.ORGANIZER_RELEASE_ROOT
            and r.get("metadata", {}).get("snapshot_digest") != live_snap["snapshot_digest"]
            for r in rel_reg.get("releases", [])
        )
        wf = wg.load_workflow_state(out_dir)
        pending_rev = str(wf.get("pending_release_revocation", ""))
        revoked: List[Dict[str, Any]] = []
        if purged or changed or active_org_stale or pending_rev:
            reason = pending_rev or (
                "prohibited_or_excluded_source_purged"
                if purged
                else "source_drift_reconciled"
            )
            revoked = wg.revoke_releases(out_dir, release_root=None, reason=reason)
            if pending_rev:
                wf.pop("pending_release_revocation", None)
                wg.save_workflow_state(out_dir, wf)
    warning = ""
    if revoked:
        paths_str = ", ".join(r["release_dir"] for r in revoked)
        warning = (
            "已撤销以下旧版交付的后续写作/引用资格，但为保护您可能编辑过的旧稿未做修改或删除；"
            f"请人工核查这些旧文件是否仍含涉密/过期内容：{paths_str}"
        )
    print(json.dumps({
        "downgraded_facts": downgraded,
        "purged_restricted_facts": purged,
        "revoked_releases": revoked,
        "warning": warning,
        "next_action": "RUN_PREPARE_REVIEW_BEFORE_RENDER",
    }, ensure_ascii=False))
    return 0


def _validate_unlocked(
    out_dir: Path,
    strict_manifest: bool = True,
    allow_disk_tmp: bool = False,
) -> Tuple[List[str], int]:
    errors: List[str] = []
    inc_err = ensure_complete_store_files(out_dir)
    if inc_err:
        errors.append(inc_err)
        return errors, 0

    meta = json.loads(wg.read_text_nofollow(out_dir, "meta.json"))
    for k in ("schema_version", "subject_person", "report_period"):
        if not meta.get(k):
            errors.append(f"meta.json missing '{k}'")

    try:
        records = parse_jsonl_text(wg.read_text_nofollow(out_dir, "facts.jsonl"), "facts.jsonl")
    except ValueError as exc:
        errors.append(str(exc))
        records = []

    mindex = build_manifest_index(out_dir) if strict_manifest else None
    sub_p = wg.assert_no_symlink_chain(out_dir, ".cache/submission_map.json")
    sub_data = json.loads(wg.read_text_nofollow(out_dir, ".cache/submission_map.json")) if sub_p.exists() else {}
    known_paths: Dict[str, str] = sub_data.get("known_paths", {}) if isinstance(sub_data, dict) else {}
    tmp_dir = wg.ensure_dir_no_symlink(out_dir, ".cache/tmp", mode=0o700) if allow_disk_tmp else None

    seen_ids: set[str] = set()
    for idx, rec in enumerate(records, 1):
        errors.extend(validate_fact_record(rec, idx, require_fact_id=True))
        fid = rec.get("fact_id", "")
        if fid in seen_ids:
            errors.append(f"line {idx}: duplicate fact_id '{fid}'")
        seen_ids.add(fid)
        if mindex is not None:
            for sidx, src in enumerate(rec.get("sources", []), 1):
                if src.get("source_type") in ("document", "paraphrase"):
                    merr, is_prohibited = verify_source_against_manifest(
                        out_dir, src, mindex, known_paths=known_paths, allow_legacy_kp=True, tmp_dir=tmp_dir
                    )
                    if is_prohibited:
                        errors.append(f"{fid} source #{sidx} (prohibited): {merr}; run reconcile")
                    elif merr and rec.get("verify_state") == "confirmed":
                        errors.append(f"{fid} source #{sidx} (confirmed): {merr}")

    d = json.loads(wg.read_text_nofollow(out_dir, "user_decisions.json"))
    errors.extend(validate_decisions_payload(d))
    return errors, len(records)


def cmd_validate(args: argparse.Namespace) -> int:
    """Strictly zero-write validation: never creates dirs, locks, txn journals, or temp files."""
    out_dir = wg.validate_existing_workspace(Path(args.output).expanduser())
    txn_path = wg.assert_no_symlink_chain(out_dir, ".store_txn.json")
    if txn_path.exists():
        print(
            "[VALIDATION ERROR] Pending .store_txn.json found; run 'recover' first (validate is strictly read-only).",
            file=sys.stderr,
        )
        return 2
    errors, count = _validate_unlocked(out_dir, strict_manifest=True, allow_disk_tmp=False)
    if errors:
        for err in errors:
            print(f"[VALIDATION ERROR] {err}", file=sys.stderr)
        return 2
    print(f"Validation OK: {count} facts verified in {out_dir}")
    return 0


def cmd_recover(args: argparse.Namespace) -> int:
    raw_out = Path(args.output).expanduser()
    recoverable_partial = not wg.is_verified_workspace(raw_out) and wg.is_recoverable_incomplete_store(raw_out)
    out_dir = wg.validate_existing_workspace(raw_out, require_verified=not recoverable_partial)
    with store_lock(out_dir, require_verified=not recoverable_partial):
        recover_pending_txn(out_dir)
    print(json.dumps({"actual_output_dir": str(out_dir), "recovered": True}, ensure_ascii=False))
    return 0


def format_metric(md: Optional[Dict[str, Any]]) -> str:
    if not md:
        return "无"
    parts = []
    if md.get("value") is not None:
        parts.append(f"{md.get('value')}{md.get('unit', '')}")
    if md.get("basis"):
        parts.append(f"口径:{md['basis']}")
    if md.get("scope"):
        parts.append(f"范围:{md['scope']}")
    if md.get("formula"):
        parts.append(f"算式:{md['formula']}")
    return "；".join(parts) if parts else "无"


def escape_csv_cell(val: Any) -> str:
    s = str(val if val is not None else "")
    if not s:
        return s
    first = s[0]
    if first in ("=", "+", "@", "\t", "\r"):
        return "'" + s
    if first == "-" and not CSV_NEGATIVE_NUM_RE.match(s):
        return "'" + s
    return s


def _compute_review_snapshot(out_dir: Path) -> Dict[str, str]:
    meta = json.loads(wg.read_text_nofollow(out_dir, "meta.json"))
    meta_identity = json.dumps({
        "subject_person": meta.get("subject_person", ""),
        "report_period": meta.get("report_period", ""),
        "source_dirs": meta.get("source_dirs", []),
        "custom_framework": meta.get("custom_framework", []),
    }, ensure_ascii=False, sort_keys=True)
    meta_sha = sha256_str(meta_identity)
    facts_sha = sha256_str(wg.read_text_nofollow(out_dir, "facts.jsonl"))
    decisions_sha = sha256_str(wg.read_text_nofollow(out_dir, "user_decisions.json"))
    manifest_p = wg.assert_no_symlink_chain(out_dir, ".cache/manifest.json")
    manifest_sha = sha256_str(wg.read_text_nofollow(out_dir, ".cache/manifest.json")) if manifest_p.exists() else ""
    wf = wg.load_workflow_state(out_dir)
    wf_identity = json.dumps({
        "scan_id": wf.get("scan_id", ""),
        "scan_status": wf.get("scan_status", ""),
        "manifest_sha256": wf.get("manifest_sha256", ""),
        "should_pause": bool(wf.get("should_pause", False)),
        "checkpoint_a_cleared": bool(wf.get("checkpoint_a_cleared", False)),
        "pending_release_revocation": wf.get("pending_release_revocation", ""),
    }, ensure_ascii=False, sort_keys=True)
    wf_sha = sha256_str(wf_identity)
    sub_p = wg.assert_no_symlink_chain(out_dir, ".cache/submission_map.json")
    sub_raw = wg.read_text_nofollow(out_dir, ".cache/submission_map.json") if sub_p.exists() else ""
    sub_sha = sha256_str(sub_raw) if sub_raw else ""
    digest = sha256_str(f"{meta_sha}:{facts_sha}:{decisions_sha}:{manifest_sha}:{wf_sha}:{sub_sha}")
    return {
        "snapshot_digest": digest,
        "meta_identity_sha256": meta_sha,
        "facts_sha256": facts_sha,
        "decisions_sha256": decisions_sha,
        "manifest_sha256": manifest_sha,
        "workflow_sha256": wf_sha,
        "submission_map_sha256": sub_sha,
    }


def _check_no_unreconciled_drift(out_dir: Path, tmp_dir: Optional[Path] = None) -> List[str]:
    mindex = build_manifest_index(out_dir)
    if mindex is None:
        return []
    sub_p = wg.assert_no_symlink_chain(out_dir, ".cache/submission_map.json")
    sub_data = json.loads(wg.read_text_nofollow(out_dir, ".cache/submission_map.json")) if sub_p.exists() else {}
    known_paths: Dict[str, str] = sub_data.get("known_paths", {}) if isinstance(sub_data, dict) else {}
    records = parse_jsonl_text(wg.read_text_nofollow(out_dir, "facts.jsonl"), "facts.jsonl")
    decisions = json.loads(wg.read_text_nofollow(out_dir, "user_decisions.json")).get("decisions", {})

    issues: List[str] = []
    for rec in records:
        fid = rec.get("fact_id", "")
        for sidx, src in enumerate(rec.get("sources", []), 1):
            if src.get("source_type") in ("document", "paraphrase"):
                merr, is_prohibited = verify_source_against_manifest(
                    out_dir, src, mindex, known_paths=known_paths, allow_legacy_kp=True, tmp_dir=tmp_dir
                )
                if is_prohibited:
                    issues.append(f"{fid} source #{sidx}: prohibited ({merr})")
                elif merr and rec.get("verify_state") == "confirmed":
                    issues.append(f"{fid} source #{sidx}: source drift ({merr})")
    for fid_d, dec in decisions.items():
        if not isinstance(dec, dict):
            continue
        for sk in ("bound_fact_snapshot", "bound_post_snapshot"):
            snap = dec.get(sk)
            if not isinstance(snap, dict):
                continue
            for src in snap.get("sources", []):
                if isinstance(src, dict) and src.get("source_type") in ("document", "paraphrase"):
                    merr, is_prohibited = verify_source_against_manifest(
                        out_dir, src, mindex, known_paths=known_paths, allow_legacy_kp=True, tmp_dir=tmp_dir
                    )
                    if is_prohibited and not str(dec.get("reason", "")).startswith(("auto_purged", "auto_redacted")):
                        issues.append(f"decision {fid_d}: unredacted prohibited source ({merr})")
    return issues


def _normalize_period_token(tok: str) -> str:
    t = tok.strip()
    if not t or t.lower() in ("unknown", "n/a", "na", "none", "tbd") or t in ("未知", "待确认", "未明", "无"):
        return ""
    zh_q = {"一": "1", "二": "2", "三": "3", "四": "4", "1": "1", "2": "2", "3": "3", "4": "4"}
    m_zq = re.fullmatch(r"(\d{4})\s*年?\s*第?\s*([一二三四1-4])\s*季度?", t)
    if m_zq:
        return f"{m_zq.group(1)}-Q{zh_q[m_zq.group(2)]}"
    m_q = re.fullmatch(r"(\d{4})\s*[-年./]?\s*Q([1-4])(?:\s*季度?)?", t, flags=re.IGNORECASE)
    if m_q:
        return f"{m_q.group(1)}-Q{m_q.group(2)}"
    m_w = re.fullmatch(r"(\d{4})\s*[-年./]?\s*W(\d{1,2})\s*周?", t, flags=re.IGNORECASE)
    if m_w:
        wk = int(m_w.group(2))
        if 1 <= wk <= 53:
            return f"{int(m_w.group(1)):04d}-W{wk:02d}"
    m_h = re.fullmatch(r"(\d{4})\s*年?\s*(上半年|下半年|H1|H2)", t, flags=re.IGNORECASE)
    if m_h:
        htag = "H1" if m_h.group(2).upper() in ("上半年", "H1") else "H2"
        return f"{m_h.group(1)}-{htag}"
    m_ymd = re.fullmatch(r"(\d{4})\s*[-年./]\s*(\d{1,2})\s*[-月./]\s*(\d{1,2})\s*日?", t)
    if m_ymd:
        yr, mo, dy = int(m_ymd.group(1)), int(m_ymd.group(2)), int(m_ymd.group(3))
        if 1 <= mo <= 12 and 1 <= dy <= 31:
            return f"{yr:04d}-{mo:02d}-{dy:02d}"
    m_ym = re.fullmatch(r"(\d{4})\s*[-年./]\s*(\d{1,2})\s*月?", t)
    if m_ym:
        yr, mo = int(m_ym.group(1)), int(m_ym.group(2))
        if 1 <= mo <= 12:
            return f"{yr:04d}-{mo:02d}"
    m_y = re.fullmatch(r"(\d{4})\s*年?", t)
    if m_y:
        return m_y.group(1)
    return t


def _normalize_stage_period(raw_period: Any) -> str:
    txt = str(raw_period or "").strip()
    single = _normalize_period_token(txt)
    if not single:
        return "期间未明（按项目归档）"
    parts = re.split(r"\s*(?:~|～|至|到|—|–|\s+-\s+)\s*", txt)
    if len(parts) == 2:
        p1 = _normalize_period_token(parts[0])
        p2 = _normalize_period_token(parts[1])
        if p1 and p2:
            return f"{p1} ~ {p2}"
    return single


def _stage_period_sort_key(label: str) -> Tuple[int, int, int, int, str]:
    if label == "期间未明（按项目归档）":
        return (1, 9999, 99, 99, label)
    head = label.split("~")[0].strip()
    m_ymd = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", head)
    if m_ymd:
        return (0, int(m_ymd.group(1)), int(m_ymd.group(2)), int(m_ymd.group(3)), label)
    m_ym = re.fullmatch(r"(\d{4})-(\d{2})", head)
    if m_ym:
        return (0, int(m_ym.group(1)), int(m_ym.group(2)), 0, label)
    m_q = re.fullmatch(r"(\d{4})-Q([1-4])", head)
    if m_q:
        return (0, int(m_q.group(1)), int(m_q.group(2)) * 3 - 2, 0, label)
    m_w = re.fullmatch(r"(\d{4})-W(\d{2})", head)
    if m_w:
        yr, wk = int(m_w.group(1)), int(m_w.group(2))
        try:
            iso_start = dt.date.fromisocalendar(yr, wk, 1)
            return (0, iso_start.year, iso_start.month, iso_start.day, label)
        except ValueError:
            return (0, yr, 12, 31, label)
    m_h = re.fullmatch(r"(\d{4})-H([1-2])", head)
    if m_h:
        return (0, int(m_h.group(1)), 1 if m_h.group(2) == "1" else 7, 0, label)
    m_y = re.search(r"(\d{4})", head)
    if m_y:
        return (0, int(m_y.group(1)), 99, 99, label)
    return (0, 9998, 99, 99, label)


def _build_deliverables_contents(out_dir: Path) -> Tuple[Dict[str, Tuple[str, str]], Dict[str, Any]]:
    meta = json.loads(wg.read_text_nofollow(out_dir, "meta.json"))
    records = parse_jsonl_text(wg.read_text_nofollow(out_dir, "facts.jsonl"), "facts.jsonl")
    decisions = json.loads(wg.read_text_nofollow(out_dir, "user_decisions.json")).get("decisions", {})
    manifest_p = wg.assert_no_symlink_chain(out_dir, ".cache/manifest.json")
    manifest = json.loads(wg.read_text_nofollow(out_dir, ".cache/manifest.json")) if manifest_p.exists() else {}

    render_stamp = meta.get("updated_at") or manifest.get("scanned_at") or "unknown"
    confirmed_cnt = sum(1 for r in records if r["verify_state"] == "confirmed")
    pending_cnt = sum(1 for r in records if r["verify_state"] != "confirmed")
    excluded_decs = {fid: dec for fid, dec in decisions.items() if dec.get("decision") == "exclude" and not dec.get("stale")}

    role_summary = manifest.get("material_role_summary") if isinstance(manifest.get("material_role_summary"), dict) else {}
    role_counts = role_summary.get("counts") if isinstance(role_summary.get("counts"), dict) else {}
    mode_label = role_summary.get("recommended_mode") or (
        "hybrid_project_plus_logs" if role_counts.get("periodic_log", 0) > 0 else "project_docs_primary"
    )
    has_logs_txt = "有（结合项目主干与日/周/月报补漏）" if role_summary.get("has_periodic_logs") else "无（以项目文档为主自动整理阶段工作脉络）"

    md_lines: List[str] = [
        "# 年度工作事实库",
        "",
        f"- **述职人/角色**：{meta.get('subject_person', '未指定')}",
        f"- **报告期**：{meta.get('report_period', '未指定')}",
        f"- **库版本 / 更新时间**：v{meta.get('store_version', 1)} ({render_stamp})",
        f"- **有效事实总数**：{len(records)} 条（已确认 {confirmed_cnt} 条 / 待核实或冲突 {pending_cnt} 条 / 已排除 {len(excluded_decs)} 条）",
    ]
    if role_counts:
        md_lines.append(
            f"- **资料构成与整理策略**：`{mode_label}`｜日/周/月报流水：{has_logs_txt}（成果文档 {role_counts.get('project_deliverable', 0)} / 流水日志 {role_counts.get('periodic_log', 0)} / 过程纪要 {role_counts.get('process_note', 0)} / 其他 {role_counts.get('unclassified', 0)}）"
        )
    md_lines.append("")

    if pending_cnt > 0:
        md_lines.extend(["## ⚠️ 待核实与冲突项速览", ""])
        for r in records:
            if r["verify_state"] != "confirmed":
                md_lines.append(f"- **[{r['fact_id']}]**（{r['verify_state']} | {r['topic']}）{r['claim']}")
        md_lines.append("")

    stage_buckets: Dict[str, List[Dict[str, Any]]] = {}
    for r in records:
        p_label = _normalize_stage_period(r.get("period"))
        stage_buckets.setdefault(p_label, []).append(r)
    if stage_buckets:
        md_lines.extend([
            "## 📅 阶段工作脉络（按业务期间自动汇总）",
            "",
            "> 基于各条事实的业务发生期间自动归集（不依赖文件修改时间）；未写明具体日期的事项保留原貌归入“期间未明（按项目归档）”。",
            "",
        ])
        for p_label in sorted(stage_buckets.keys(), key=_stage_period_sort_key):
            md_lines.append(f"### {p_label}")
            for r in stage_buckets[p_label]:
                flag = "⚠️[冲突待核] " if r["verify_state"] == "conflict" else ""
                md_lines.append(
                    f"- {flag}**[{r['fact_id']}]**（{r['topic']}｜{r['subject']}｜`{r['status']}`｜`{r['verify_state']}`）{r['claim']}"
                )
            md_lines.append("")

    topics: Dict[str, List[Dict[str, Any]]] = {}
    for r in records:
        topics.setdefault(r["topic"], []).append(r)

    for topic, items in topics.items():
        md_lines.extend([f"## {topic}", ""])
        for r in items:
            md_lines.append(f"### [{r['fact_id']}] {r['claim']}")
            md_lines.append(
                f"- **主体**：{r['subject']} ｜ **类别**：`{r['fact_type']}` ｜ **进度**：`{r['status']}` ｜ **期间**：{r['period']} ｜ **核验状态**：`{r['verify_state']}`"
            )
            if r.get("metric_detail"):
                md_lines.append(f"- **量化指标与口径**：{format_metric(r['metric_detail'])}")
            md_lines.append("- **来源依据**：")
            for src in r["sources"]:
                md_lines.append(
                    f"  - `{src['source_type']}` | {src['file']} ({src['loc']}) — “{src['quote']}”"
                )
            if r["fact_id"] in decisions:
                dec = decisions[r["fact_id"]]
                stale_note = f"（已失效需重核：{dec.get('stale_reason', '来源已变动')}）" if dec.get("stale") else ""
                md_lines.append(f"- **人工纠偏记录**：`{dec['decision']}` {stale_note} {dec.get('reason', '')}".strip())
            md_lines.append("")

    csv_buf = io.StringIO()
    writer = csv.writer(csv_buf)
    writer.writerow([
        "事实编号", "所属板块", "主体", "事实类别", "工作进度",
        "业务期间", "事实陈述", "量化数值与口径", "核验状态",
        "来源文件与位置", "最短原文摘录",
    ])
    for r in records:
        src_locs = "；".join(f"{s['file']}({s['loc']})" for s in r["sources"])
        quotes = "；".join(s["quote"] for s in r["sources"])
        row_vals = [
            r["fact_id"], r["topic"], r["subject"], r["fact_type"], r["status"],
            r["period"], r["claim"], format_metric(r.get("metric_detail")),
            r["verify_state"], src_locs, quotes,
        ]
        writer.writerow([escape_csv_cell(v) for v in row_vals])

    inv_lines: List[str] = [
        "# 文件归类与忽略清单",
        "",
        f"- **扫描时间**：{manifest.get('scanned_at', '未运行扫描脚本（手工或轻量建库）')}",
        f"- **源目录**：{', '.join(manifest.get('source_dirs', meta.get('source_dirs', [])))}",
        "- **数据依赖说明**：本清单综合 `.cache/manifest.json`（源文件扫描状态）与 `user_decisions.json`（人工排除记录）生成。",
        "",
    ]
    files = manifest.get("files", [])
    if files:
        for st_label, st_key in (
            ("已完整提取 (extracted)", "extracted"),
            ("局部提取 / 存在未读单元 (partial)", "partial"),
            ("未能提取 / 需补充或跳过 (failed)", "failed"),
            ("按规则排除或涉密扣留 (excluded)", "excluded"),
        ):
            matched = [f for f in files if f.get("status") == st_key]
            inv_lines.extend([f"## {st_label}（{len(matched)}）", ""])
            for f in matched:
                dup = f"（与哈希 {f['duplicate_of_hash'][:8]} 重复，已合并读取）" if "duplicate_of_hash" in f else ""
                unread = "; ".join(f"{u['unit']}:{u['reason']}" for u in f.get("unread_units", []))
                sec = f" ⚠️涉密扣留:{','.join(f['secret_signals'])}" if f.get("secret_signals") else ""
                extra = f" — {unread}" if unread else ""
                inv_lines.append(f"- `{f['path']}` {dup}{extra}{sec}".strip())
            inv_lines.append("")
    else:
        inv_lines.append("（暂无 `.cache/manifest.json` 扫描记录）\n")

    if excluded_decs:
        inv_lines.extend([f"## 用户主动排除或涉密移除的事实条目（{len(excluded_decs)}）", ""])
        for fid, dec in excluded_decs.items():
            snap = dec.get("bound_fact_snapshot", {})
            inv_lines.append(f"- `[{fid}]` {snap.get('claim', '')} — 原因：{dec.get('reason', '用户确认排除')}")
        inv_lines.append("")

    deliverables = {
        "年度工作事实库.md": ("\n".join(md_lines), "utf-8"),
        "年度工作台账.csv": (csv_buf.getvalue(), "utf-8-sig"),
        "文件归类与忽略清单.md": ("\n".join(inv_lines), "utf-8"),
    }
    return deliverables, meta


def cmd_prepare_review(args: argparse.Namespace) -> int:
    out_dir = wg.validate_existing_workspace(Path(args.output).expanduser())
    with store_lock(out_dir):
        recover_pending_txn(out_dir)
        inc_err = ensure_complete_store_files(out_dir)
        if inc_err:
            print(f"[ERROR] {inc_err}", file=sys.stderr)
            return 2
        wf_err = _check_workflow_ready_for_store(out_dir)
        if wf_err:
            print(f"[ERROR] {wf_err}", file=sys.stderr)
            return 2

        tmp_dir = wg.ensure_dir_no_symlink(out_dir, ".cache/tmp", mode=0o700)
        drift_issues = _check_no_unreconciled_drift(out_dir, tmp_dir=tmp_dir)
        if drift_issues:
            print(
                "[ERROR] Unreconciled source drift or prohibited sources detected; run 'reconcile' first: "
                + "; ".join(drift_issues),
                file=sys.stderr,
            )
            return 2

        meta = json.loads(wg.read_text_nofollow(out_dir, "meta.json"))
        records = parse_jsonl_text(wg.read_text_nofollow(out_dir, "facts.jsonl"), "facts.jsonl")
        snap = _compute_review_snapshot(out_dir)
        topics = sorted({r["topic"] for r in records})
        pending = [
            {"fact_id": r["fact_id"], "verify_state": r["verify_state"], "topic": r["topic"], "claim": r["claim"]}
            for r in records
            if r["verify_state"] != "confirmed"
        ]
        review_payload = {
            **snap,
            "subject_person": meta.get("subject_person", ""),
            "report_period": meta.get("report_period", ""),
            "total_facts": len(records),
            "pending_count": len(pending),
            "topics": topics,
            "prepared_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        wg.safe_atomic_write(out_dir, ".cache/review_snapshot.json", json.dumps(review_payload, ensure_ascii=False, indent=2))

    print(json.dumps({
        "actual_output_dir": str(out_dir),
        "subject_person": meta.get("subject_person", ""),
        "report_period": meta.get("report_period", ""),
        "snapshot_digest": snap["snapshot_digest"],
        "total_facts": len(records),
        "topics": topics,
        "pending_items": pending,
        "next_action": "PROCEED_TO_RENDER",
    }, ensure_ascii=False, indent=2))
    return 0


def cmd_render(args: argparse.Namespace) -> int:
    out_dir = wg.validate_existing_workspace(Path(args.output).expanduser())
    with store_lock(out_dir):
        recover_pending_txn(out_dir)
        inc_err = ensure_complete_store_files(out_dir)
        if inc_err:
            print(f"[VALIDATION ERROR] {inc_err}", file=sys.stderr)
            return 2

        wf_err = _check_workflow_ready_for_store(out_dir)
        if wf_err:
            print(f"[VALIDATION ERROR] {wf_err}", file=sys.stderr)
            return 2

        tmp_dir = wg.ensure_dir_no_symlink(out_dir, ".cache/tmp", mode=0o700)
        drift_issues = _check_no_unreconciled_drift(out_dir, tmp_dir=tmp_dir)
        if drift_issues:
            print(
                "[VALIDATION ERROR] Store has unreconciled source drift or prohibited sources; "
                "run 'reconcile' and 'prepare-review' before render: " + "; ".join(drift_issues),
                file=sys.stderr,
            )
            return 2

        live_snap = _compute_review_snapshot(out_dir)
        rev_p = wg.assert_no_symlink_chain(out_dir, ".cache/review_snapshot.json")
        if not rev_p.exists():
            print(
                "[VALIDATION ERROR] Review snapshot missing; run 'prepare-review' and pass --snapshot.",
                file=sys.stderr,
            )
            return 2
        rev_data = json.loads(wg.read_text_nofollow(out_dir, ".cache/review_snapshot.json"))
        if rev_data.get("snapshot_digest") != live_snap["snapshot_digest"]:
            print(
                "[VALIDATION ERROR] Fact store changed after 'prepare-review'; re-run 'prepare-review' to get current snapshot_digest.",
                file=sys.stderr,
            )
            return 2
        if not args.snapshot or args.snapshot != live_snap["snapshot_digest"]:
            print(
                f"[VALIDATION ERROR] Provided --snapshot '{args.snapshot}' does not match current store '{live_snap['snapshot_digest']}'.",
                file=sys.stderr,
            )
            return 2

        errors, _ = _validate_unlocked(out_dir, strict_manifest=True, allow_disk_tmp=True)
        if errors:
            for err in errors:
                print(f"[VALIDATION ERROR] {err}", file=sys.stderr)
            return 2

        deliverables, meta = _build_deliverables_contents(out_dir)
        pub = wg.publish_versioned_release(
            out_dir,
            wg.ORGANIZER_RELEASE_ROOT,
            deliverables,
            metadata={
                "snapshot_digest": live_snap["snapshot_digest"],
                "subject_person": meta.get("subject_person", ""),
                "report_period": meta.get("report_period", ""),
                "store_version": meta.get("store_version", 1),
            },
        )

    print(json.dumps({
        "actual_output_dir": str(out_dir),
        "release_id": pub["release_id"],
        "release_dir": pub["release_dir"],
        "version": pub["version"],
        "reused": pub["reused"],
        "files": pub["files"],
        "snapshot_digest": live_snap["snapshot_digest"],
        "next_action": "DELIVER_TO_USER_OR_HANDOFF_WRITER",
    }, ensure_ascii=False, indent=2))
    return 0


def cmd_record_vision(args: argparse.Namespace) -> int:
    """
    Record vision extraction result (or explicit unsupported notice) for images / scanned pages.
    Stdin JSON: {file, unit, transcript, uncertain_items?, model_supports_vision: bool}
    """
    out_dir = wg.validate_existing_workspace(Path(args.output).expanduser())
    raw_in = sys.stdin.read()
    try:
        payload = json.loads(raw_in)
    except json.JSONDecodeError as exc:
        print(f"[ERROR] Invalid JSON on stdin: {exc}", file=sys.stderr)
        return 2
    if not isinstance(payload, dict) or not payload.get("file"):
        print("[ERROR] Vision payload requires 'file'.", file=sys.stderr)
        return 2

    with store_lock(out_dir):
        mindex = build_manifest_index(out_dir)
        if mindex is None:
            print("[ERROR] manifest.json missing; run bootstrap/scan first.", file=sys.stderr)
            return 2
        entry, err = match_manifest_entry(str(payload["file"]), "", mindex, allow_basename_fallback=True)
        if entry is None:
            print(f"[ERROR] {err}", file=sys.stderr)
            return 2
        if entry.get("withheld_for_secret") or entry.get("status") == "excluded":
            print(f"[WITHHELD_SECRET] Target '{entry['path']}' is withheld or excluded.", file=sys.stderr)
            return 3

        unit = str(payload.get("unit") or "image")
        key = f"{entry['path']}|{unit}"
        vis_rel = ".cache/vision_status.json"
        vis_p = wg.assert_no_symlink_chain(out_dir, vis_rel)
        vis_data = json.loads(wg.read_text_nofollow(out_dir, vis_rel)) if vis_p.exists() else {"items": {}}
        items = vis_data.setdefault("items", {})
        reg = wg.load_managed_registry(out_dir)

        if any(
            isinstance(it, dict)
            and it.get("path") == entry["path"]
            and it.get("sha256") == entry.get("sha256")
            and it.get("withheld_for_secret")
            for it in items.values()
        ):
            print(f"[WITHHELD_SECRET] Source '{entry['path']}' is already withheld due to prior secret vision detection.", file=sys.stderr)
            return 3

        supports_vision = bool(payload.get("model_supports_vision", True))
        if not supports_vision:
            items[key] = {
                "path": entry["path"],
                "sha256": entry.get("sha256", ""),
                "unit": unit,
                "status": "unsupported",
                "message": "当前模型不支持识图",
                "recorded_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }
            wg.write_managed_file(out_dir, vis_rel, json.dumps(vis_data, ensure_ascii=False, indent=2), kind="vision_status", reg=reg)
            wg.save_managed_registry(out_dir, reg)
            print(json.dumps({
                "status": "unsupported",
                "message": "当前模型不支持识图",
                "file": entry["path"],
                "unit": unit,
                "next_action": "REPORT_VISION_UNSUPPORTED_AND_CONTINUE_TEXT",
            }, ensure_ascii=False, indent=2))
            return 0

        transcript = str(payload.get("transcript") or "").strip()
        uncertain = payload.get("uncertain_items") or []
        secrets = scanner.detect_secret_signals(transcript + "\n" + json.dumps(uncertain, ensure_ascii=False))
        if secrets:
            target_sha = str(entry.get("sha256") or "")
            def _matches_withheld_entry(rec_obj: Dict[str, Any]) -> bool:
                if target_sha:
                    return rec_obj.get("sha256") == target_sha
                return rec_obj.get("path") == entry["path"] and rec_obj.get("sha256") == entry.get("sha256")

            # Propagate secret withholding across all copies/units sharing this sha256
            for ikey, it in list(items.items()):
                if isinstance(it, dict) and _matches_withheld_entry(it):
                    old_rel = str(it.get("extracted_text_file", ""))
                    if old_rel:
                        wg.safe_unlink_managed(out_dir, old_rel, reg)
                    it["status"] = "withheld_for_secret"
                    it["withheld_for_secret"] = True
                    it["secret_signals"] = secrets
                    it.pop("extracted_text_file", None)
                    it.pop("extracted_text_sha256", None)
            items[key] = {
                "path": entry["path"],
                "sha256": target_sha,
                "unit": unit,
                "status": "withheld_for_secret",
                "withheld_for_secret": True,
                "secret_signals": secrets,
                "recorded_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }
            wg.write_managed_file(out_dir, vis_rel, json.dumps(vis_data, ensure_ascii=False, indent=2), kind="vision_status", reg=reg)
            mdata_raw = json.loads(wg.read_text_nofollow(out_dir, ".cache/manifest.json"))
            for mf in mdata_raw.get("files", []):
                if _matches_withheld_entry(mf):
                    old_ex = str(mf.get("extracted_text_file", ""))
                    if old_ex:
                        wg.safe_unlink_managed(out_dir, old_ex, reg)
                    mf["withheld_for_secret"] = True
                    mf["status"] = "excluded"
                    mf["secret_signals"] = secrets
                    mf["extracted_text_file"] = ""
                    mf["extracted_text_sha256"] = ""
                    mf["extracted_chars"] = 0
                    mf["style_candidate"] = False
                    mf["style_candidate_reason"] = "withheld_for_secret"
                    mf["material_role"] = "unclassified"
                    mf["material_role_reason"] = "withheld_for_secret"
            vq = [v for v in mdata_raw.get("vision_queue", []) if not (isinstance(v, dict) and _matches_withheld_entry(v))]
            mdata_raw["vision_queue"] = vq
            style_seen: set = set()
            new_style_files: List[str] = []
            for mf in mdata_raw.get("files", []):
                if mf.get("withheld_for_secret") or mf.get("status") == "excluded" or not mf.get("style_candidate"):
                    continue
                mh = str(mf.get("sha256") or "")
                if mh and mh in style_seen:
                    continue
                if mh:
                    style_seen.add(mh)
                new_style_files.append(mf["path"])
            mdata_raw["style_candidate_files"] = new_style_files
            mdata_raw["material_role_summary"] = scanner.summarize_material_roles(mdata_raw.get("files", []))
            new_m_json = json.dumps(mdata_raw, ensure_ascii=False, indent=2)
            wg.safe_atomic_write(out_dir, ".cache/manifest.json", new_m_json)
            wg.save_managed_registry(out_dir, reg)

            wf = wg.load_workflow_state(out_dir)
            wf["manifest_sha256"] = wg.sha256_bytes(new_m_json.encode("utf-8"))
            wf["should_pause"] = True
            wf["checkpoint_a_cleared"] = False
            pr = list(wf.get("pause_reasons") or [])
            pr.append(f"识图环节在 '{Path(entry['path']).name}' ({unit}) 检测到涉密标识: {','.join(secrets)}")
            wf["pause_reasons"] = pr
            wf["pending_release_revocation"] = "prohibited_vision_secret_detected"
            wg.save_workflow_state(out_dir, wf)
            wg.revoke_releases(out_dir, release_root=None, reason="vision_secret_detected")
            print(json.dumps({
                "status": "withheld_for_secret",
                "secret_signals": secrets,
                "file": entry["path"],
                "unit": unit,
                "next_action": "STOP_AND_WAIT_FOR_USER_CHECKPOINT_A_THEN_RECONCILE",
            }, ensure_ascii=False, indent=2))
            return 3

        if not transcript:
            print("[ERROR] transcript cannot be empty when model_supports_vision=true.", file=sys.stderr)
            return 2

        vis_tag = scanner.sha256_bytes(key.encode("utf-8"))[:12]
        trel = f".cache/extracted/vis_{entry['sha256'][:12]}_{vis_tag}.txt"
        formatted = f"[{unit}]\n{transcript}\n"
        winfo = wg.write_managed_file(out_dir, trel, formatted, kind="vision_extracted", mode=0o600, reg=reg)

        items[key] = {
            "path": entry["path"],
            "sha256": entry.get("sha256", ""),
            "unit": unit,
            "status": "extracted",
            "withheld_for_secret": False,
            "extracted_text_file": trel,
            "extracted_text_sha256": winfo["sha256"],
            "uncertain_items": uncertain,
            "recorded_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        wg.write_managed_file(out_dir, vis_rel, json.dumps(vis_data, ensure_ascii=False, indent=2), kind="vision_status", reg=reg)
        wg.save_managed_registry(out_dir, reg)

    print(json.dumps({
        "status": "extracted",
        "file": entry["path"],
        "sha256": entry.get("sha256", ""),
        "unit": unit,
        "extracted_text_file": trel,
        "uncertain_items": uncertain,
    }, ensure_ascii=False, indent=2))
    return 0


def _strip_facts_from_style_sample(text: str) -> str:
    """Replace concrete numbers, dates, percentages so old-year facts never leak via style snippets."""
    s = re.sub(r"\d+(?:\.\d+)?\s*(?:%|个百分点|万元|元|亿|万|小时|天|人|次|家|个)?", "<NUM>", text)
    s = re.sub(r"(?:20\d{2}|19\d{2})\s*[年\-/]", "<YEAR>", s)
    return s.strip()


def cmd_build_style_profile(args: argparse.Namespace) -> int:
    """
    Build .cache/style_profile.json strictly from personal periodic/summary reports
    (周报/月报/过往总结/述职), NEVER from technical specs, proposals, or department compilations.
    """
    out_dir = wg.validate_existing_workspace(Path(args.output).expanduser())
    with store_lock(out_dir):
        m_p = wg.assert_no_symlink_chain(out_dir, ".cache/manifest.json")
        if not m_p.exists():
            print("[ERROR] manifest.json missing; run bootstrap/scan first.", file=sys.stderr)
            return 2
        manifest = json.loads(wg.read_text_nofollow(out_dir, ".cache/manifest.json"))
        files = [f for f in manifest.get("files", []) if "duplicate_of_hash" not in f]
        candidates = [
            f for f in files
            if f.get("style_candidate") and not f.get("withheld_for_secret") and f.get("status") in ("extracted", "partial")
        ]

        bound_sources: Dict[str, str] = {}
        first_person_hits = 0
        passive_team_hits = 0
        sent_lengths: List[int] = []
        snippets: List[Dict[str, str]] = []
        verb_counts: Dict[str, int] = {}
        probe_verbs = ("推进", "落地", "排查", "对齐", "梳理", "搭建", "优化", "解决", "协调", "交付", "复盘", "跟进")

        for f in candidates[:12]:
            trel = str(f.get("extracted_text_file", ""))
            if not trel:
                continue
            txt = wg.read_text_nofollow(out_dir, trel)
            bound_sources[f["path"]] = f.get("sha256", "")
            first_person_hits += len(re.findall(r"(?:我|本人)(?:主要|负责|参与|完成|推进|梳理|解决)", txt))
            passive_team_hits += len(re.findall(r"(?:团队|本部门|我组)(?:完成|推进|实现)", txt))
            for v in probe_verbs:
                c = txt.count(v)
                if c:
                    verb_counts[v] = verb_counts.get(v, 0) + c

            sents = [s.strip() for s in re.split(r"[。！？\n]+", txt) if len(s.strip()) >= 8 and not s.strip().startswith("[")]
            for s in sents[:20]:
                sent_lengths.append(len(s))
            if sents and len(snippets) < 6:
                cleaned = _strip_facts_from_style_sample("。".join(sents[:3]))
                if cleaned:
                    snippets.append({"source": Path(f["path"]).name, "de_facted_excerpt": cleaned[:260]})

        avg_len = round(sum(sent_lengths) / len(sent_lengths), 1) if sent_lengths else 0.0
        top_verbs = [v for v, _ in sorted(verb_counts.items(), key=lambda x: (-x[1], x[0]))[:8]]
        profile = {
            "schema_version": "1.0",
            "stale": False,
            "source_policy": "personal_reports_only_no_proposals_or_compilations",
            "candidate_count": len(candidates),
            "bound_sources": bound_sources,
            "avg_sentence_chars": avg_len,
            "person_preference": "第一人称（我/本人）" if first_person_hits >= passive_team_hits else "事态与个人动作结合",
            "frequent_action_verbs": top_verbs,
            "snippets": snippets,
            "note": "仅参考句长、人称和措辞节奏；阿拉伯数字与年份已替换占位，严禁将旧稿业绩或专名带入今年正文。",
            "built_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        sp_reg = wg.load_managed_registry(out_dir)
        wg.write_managed_file(
            out_dir,
            ".cache/style_profile.json",
            json.dumps(profile, ensure_ascii=False, indent=2),
            kind="style_profile",
            encoding="utf-8",
            mode=0o600,
            allow_existing_managed=True,
            reg=sp_reg,
        )
        wg.save_managed_registry(out_dir, sp_reg)

    print(json.dumps(profile, ensure_ascii=False, indent=2))
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="wanglaosi-yearend-organizer fact store manager")
    sub = parser.add_subparsers(dest="command", required=True)

    p_res = sub.add_parser("resolve-output", help="Zero-write workspace resolution preview")
    p_res.add_argument("--sources", nargs="+", required=True)
    p_res.add_argument("--output", default="")
    p_res.add_argument("--cwd", default="")

    p_boot = sub.add_parser("bootstrap", help="Validate workspace, initialize store, and scan sources under one lock")
    p_boot.add_argument("--sources", nargs="+", required=True)
    p_boot.add_argument("--output", default="")
    p_boot.add_argument("--cwd", default="")
    p_boot.add_argument("--role", default="")
    p_boot.add_argument("--period", default="")
    p_boot.add_argument("--framework", default="")
    p_boot.add_argument("--exclude-dirs", default="")
    p_boot.add_argument("--force", action="store_true")
    p_boot.add_argument("--max-zip-depth", type=int, default=2)
    p_boot.add_argument("--max-zip-bytes", type=int, default=20 * 1024 * 1024)
    p_boot.add_argument("--max-file-bytes", type=int, default=scanner.DEFAULT_MAX_FILE_BYTES)
    p_boot.add_argument("--max-chars-per-file", type=int, default=12000)

    p_init = sub.add_parser("init", help="Initialize fact store metadata")
    p_init.add_argument("--output", default="")
    p_init.add_argument("--cwd", default="")
    p_init.add_argument("--role", default="")
    p_init.add_argument("--period", default="")
    p_init.add_argument("--sources", nargs="*", default=[])
    p_init.add_argument("--framework", default="")
    p_init.add_argument("--force", action="store_true", help="Allow overwriting role/period on non-empty store")

    p_ack = sub.add_parser("ack-pause", help="Record Checkpoint A user confirmation for paused scan")
    p_ack.add_argument("--output", required=True)
    p_ack.add_argument("--scan-id", required=True)
    p_ack.add_argument("--note", default="")

    p_up = sub.add_parser("upsert", help="Validate and atomically upsert a candidate JSONL batch")
    p_up.add_argument("--output", required=True)
    p_up.add_argument("--input", default="")
    p_up.add_argument("--stdin", action="store_true", help="Read candidate JSONL batch from stdin (avoids lingering cache batch files)")

    p_dec = sub.add_parser("apply-decision", help="Record a user confirmation/override/exclusion")
    p_dec.add_argument("--output", required=True)
    p_dec.add_argument("--fact-id", required=True)
    p_dec.add_argument("--decision", required=True, choices=sorted(ALLOWED_DECISIONS))
    p_dec.add_argument("--override-json", default="")
    p_dec.add_argument("--reason", default="")

    p_rec = sub.add_parser("reconcile", help="Reconcile active facts against latest scan manifest.json")
    p_rec.add_argument("--output", required=True)

    p_val = sub.add_parser("validate", help="Zero-write validation of facts.jsonl, meta.json, and user_decisions.json")
    p_val.add_argument("--output", required=True)

    p_rcv = sub.add_parser("recover", help="Recover an interrupted .store_txn.json commit journal")
    p_rcv.add_argument("--output", required=True)

    p_rev = sub.add_parser("prepare-review", help="Verify store state and bind Checkpoint B review snapshot")
    p_rev.add_argument("--output", required=True)

    p_ren = sub.add_parser("render", help="Validate and atomically publish versioned MD, CSV, and inventory MD")
    p_ren.add_argument("--output", required=True)
    p_ren.add_argument("--snapshot", required=True, help="Checkpoint B snapshot_digest to enforce")

    p_vis = sub.add_parser("record-vision", help="Record vision extraction or unsupported notice for image/scanned page")
    p_vis.add_argument("--output", required=True)
    p_vis.add_argument("--stdin", action="store_true")

    p_sty = sub.add_parser("build-style-profile", help="Extract de-facted writing tone strictly from personal report files")
    p_sty.add_argument("--output", required=True)
    return parser


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    try:
        if args.command == "resolve-output":
            return cmd_resolve_output(args)
        if args.command == "bootstrap":
            return cmd_bootstrap(args)
        if args.command == "init":
            return cmd_init(args)
        if args.command == "ack-pause":
            return cmd_ack_pause(args)
        if args.command == "upsert":
            return cmd_upsert(args)
        if args.command == "apply-decision":
            return cmd_apply_decision(args)
        if args.command == "reconcile":
            return cmd_reconcile(args)
        if args.command == "validate":
            return cmd_validate(args)
        if args.command == "recover":
            return cmd_recover(args)
        if args.command == "prepare-review":
            return cmd_prepare_review(args)
        if args.command == "render":
            return cmd_render(args)
        if args.command == "record-vision":
            return cmd_record_vision(args)
        if args.command == "build-style-profile":
            return cmd_build_style_profile(args)
    except wg.WorkspaceError as exc:
        print(json.dumps(exc.to_dict(), ensure_ascii=False), file=sys.stderr)
        return 2
    except RuntimeError as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2
    return 1


if __name__ == "__main__":
    sys.exit(main())
