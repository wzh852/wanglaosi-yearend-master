#!/usr/bin/env python3
"""
Workspace isolation, outline & audit-bundle gating, upstream release binding,
fact-citation verification, and atomic exclusive versioned delivery guard
for wanglaosi-yearend-writer.

Pure Python 3.9+ standard library only; imports sibling workspace_guard.py.
"""

from __future__ import annotations

import argparse
import contextlib
import datetime as dt
import json
import os
import re
import sys
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Set, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import workspace_guard as wg  # noqa: E402
import export_formats as exporter  # noqa: E402
import docx_template_engine as docx_tpl  # noqa: E402

WRITER_STATE_REL = ".cache/writer_state.json"
WRITER_OUTLINE_REL = ".cache/writer_outline.md"
WRITER_AUDIT_REL = ".cache/writer_audit_snapshot.json"
WRITER_DOCX_INSPECT_REL = ".cache/docx_template_inspect.json"
FACT_ID_TOKEN_RE = re.compile(r"\b(F-\d{3,})\b")
MAX_CRITIC_ROUNDS = 2
ALLOWED_CRITIC_MODES = ("subagent", "new_session", "self_review_same_context")
ALLOWED_EXPORT_FORMATS = ("docx", "html", "txt", "pdf")


def _parse_docx_theme_arg(raw_val: Any, *, field_name: str = "docx_theme") -> str:
    """Validate optional Word theme selector: omitted or 'auto' -> 'auto', or one of DOCX_FLAGSHIP_THEMES."""
    if raw_val is None:
        raise wg.WorkspaceError(
            "INVALID_DOCX_THEME",
            f"{field_name} 不能为 null；请省略、传 'auto'，或指定 {exporter.DOCX_FLAGSHIP_THEMES} 之一。",
        )
    if not isinstance(raw_val, str):
        raise wg.WorkspaceError(
            "INVALID_DOCX_THEME",
            f"{field_name} 必须是字符串（'auto' 或 {exporter.DOCX_FLAGSHIP_THEMES} 之一）。",
        )
    val = raw_val.strip()
    if val == "auto":
        return "auto"
    if val in exporter.DOCX_FLAGSHIP_THEMES:
        return val
    raise wg.WorkspaceError(
        "INVALID_DOCX_THEME",
        f"不支持的 Word 主题 '{val}'；可选: ('auto',) + {exporter.DOCX_FLAGSHIP_THEMES}。",
    )


def _iter_json_strings(obj: Any) -> List[str]:
    out: List[str] = []
    if isinstance(obj, str):
        out.append(obj)
    elif isinstance(obj, list):
        for x in obj:
            out.extend(_iter_json_strings(x))
    elif isinstance(obj, dict):
        for v in obj.values():
            out.extend(_iter_json_strings(v))
    return out


def _resolve_template_file(raw_path: str, expected_ext: str, err_code: str) -> Path:
    raw_p = Path(raw_path).expanduser()
    try:
        res_p = raw_p.resolve(strict=True)
    except OSError as exc:
        raise wg.WorkspaceError(err_code, f"模板文件不存在或不可读: {raw_path} ({exc})")
    if not res_p.is_file() or res_p.suffix.lower() != expected_ext:
        raise wg.WorkspaceError(err_code, f"模板文件须为有效的 {expected_ext} 文件: {res_p}")
    return res_p


def _parse_jsonl_records(raw_text: str) -> List[Dict[str, Any]]:
    records: List[Dict[str, Any]] = []
    for line_no, raw_line in enumerate(raw_text.split("\n"), 1):
        line = raw_line.rstrip("\r").strip()
        if not line:
            continue
        obj = json.loads(line)
        if not isinstance(obj, dict):
            raise ValueError(f"facts.jsonl line {line_no}: expected JSON object")
        records.append(obj)
    return records


def _compute_organizer_snapshot(
    meta: Dict[str, Any],
    facts_raw: str,
    decs_raw: str,
    manifest_raw: str,
    wf: Dict[str, Any],
    submap_raw: str,
) -> str:
    meta_identity = json.dumps({
        "subject_person": meta.get("subject_person", ""),
        "report_period": meta.get("report_period", ""),
        "source_dirs": meta.get("source_dirs", []),
        "custom_framework": meta.get("custom_framework", []),
    }, ensure_ascii=False, sort_keys=True)
    wf_identity = json.dumps({
        "scan_id": wf.get("scan_id", ""),
        "scan_status": wf.get("scan_status", ""),
        "manifest_sha256": wf.get("manifest_sha256", ""),
        "should_pause": bool(wf.get("should_pause", False)),
        "checkpoint_a_cleared": bool(wf.get("checkpoint_a_cleared", False)),
        "pending_release_revocation": wf.get("pending_release_revocation", ""),
    }, ensure_ascii=False, sort_keys=True)
    return wg.sha256_str(
        f"{wg.sha256_str(meta_identity)}:{wg.sha256_str(facts_raw)}:{wg.sha256_str(decs_raw)}:"
        f"{wg.sha256_str(manifest_raw)}:{wg.sha256_str(wf_identity)}:{wg.sha256_str(submap_raw) if submap_raw else ''}"
    )


def _safe_write_writer_cache(out_dir: Path, rel_path: str, content: str, kind: str) -> None:
    """Safely write a Writer cache file using pre-registered managed intent and strict ownership checks."""
    wg.write_managed_file(
        out_dir,
        rel_path,
        content,
        kind=kind,
        encoding="utf-8",
        mode=0o600,
        allow_existing_managed=True,
    )


def _safe_clear_writer_audit(out_dir: Path) -> None:
    """Safely remove .cache/writer_audit_snapshot.json ONLY if verified as intact Writer-owned cache."""
    audit_p = wg.assert_no_symlink_chain(out_dir, WRITER_AUDIT_REL)
    if not audit_p.exists():
        return
    managed_reg, _ = wg.reconcile_pending_managed_files(out_dir)
    entry = managed_reg.get("files", {}).get(WRITER_AUDIT_REL)
    if not isinstance(entry, dict) or entry.get("kind") != "writer_audit" or not wg.is_managed_file_intact(out_dir, WRITER_AUDIT_REL, managed_reg):
        raise wg.WorkspaceError(
            "OVERWRITE_FORBIDDEN",
            f"Existing '{WRITER_AUDIT_REL}' is not an intact Writer-owned file; refusing to delete.",
        )
    if not wg.safe_unlink_managed(out_dir, WRITER_AUDIT_REL, managed_reg):
        raise wg.WorkspaceError(
            "OVERWRITE_FORBIDDEN",
            f"Failed verified ownership unlink for '{WRITER_AUDIT_REL}'.",
        )
    wg.save_managed_registry(out_dir, managed_reg)


def _evaluate_upstream_fact_store_locked(
    fs_res: Path,
    expected_rel_id: Optional[str] = None,
    expected_snap: Optional[str] = None,
) -> Tuple[str, str, str, Dict[str, Any]]:
    """
    Unified upstream Organizer workspace eligibility evaluator (must be called under fs_res LOCK_SH/LOCK_EX).
    Returns (verdict, error_code, detail_message, info_dict) where verdict is:
    - "ok": intact published release matching live 6-part snapshot and completed scan
    - "unavailable": transient state such as uncommitted .store_txn.json (never permanently revokes!)
    - "revoked": definitive invalidation (missing/revoked/unfinalized release, snapshot/manifest drift, paused/incomplete scan)
    """
    txn_p = wg.assert_no_symlink_chain(fs_res, ".store_txn.json")
    if txn_p.exists():
        return (
            "unavailable",
            "PENDING_STORE_TXN",
            f"Fact store '{fs_res}' has an uncommitted .store_txn.json; run recover first.",
            {},
        )

    for req in ("meta.json", "facts.jsonl", "user_decisions.json", ".cache/manifest.json", wg.WORKFLOW_STATE_REL):
        rp = wg.assert_no_symlink_chain(fs_res, req)
        if not rp.exists():
            return (
                "revoked",
                "INCOMPLETE_FACT_STORE",
                f"Fact store '{fs_res}' is missing required artifact '{req}'. Run Organizer bootstrap/render first.",
                {},
            )

    try:
        meta_raw = wg.read_text_nofollow(fs_res, "meta.json")
        facts_raw = wg.read_text_nofollow(fs_res, "facts.jsonl")
        decs_raw = wg.read_text_nofollow(fs_res, "user_decisions.json")
        manifest_raw = wg.read_text_nofollow(fs_res, ".cache/manifest.json")
        wf = wg.load_workflow_state(fs_res)
        sub_p = wg.assert_no_symlink_chain(fs_res, ".cache/submission_map.json")
        submap_raw = wg.read_text_nofollow(fs_res, ".cache/submission_map.json") if sub_p.exists() else ""
        rel_reg = wg.load_releases_registry(fs_res)
    except FileNotFoundError as exc:
        return ("revoked", "INCOMPLETE_FACT_STORE", f"Upstream artifact missing: {exc}", {})
    except OSError as exc:
        return ("unavailable", "UPSTREAM_IO_UNAVAILABLE", f"Transient upstream read error: {exc}", {})

    meta = json.loads(meta_raw)
    manifest = json.loads(manifest_raw)
    records = _parse_jsonl_records(facts_raw)
    decs_data = json.loads(decs_raw)
    decisions = decs_data.get("decisions", {}) if isinstance(decs_data, dict) else {}

    if wf.get("scan_status") != "completed":
        return (
            "revoked",
            "INCOMPLETE_SCAN",
            f"Fact store '{fs_res}' has an incomplete/interrupted scan; re-run Organizer bootstrap/scan.",
            {},
        )
    if wf.get("manifest_sha256") != wg.sha256_str(manifest_raw):
        return (
            "revoked",
            "MANIFEST_DRIFTED",
            f"Fact store '{fs_res}' manifest.json does not match completed scan state.",
            {},
        )
    if wf.get("should_pause") and not wf.get("checkpoint_a_cleared"):
        return (
            "revoked",
            "CHECKPOINT_A_UNRESOLVED",
            f"Fact store '{fs_res}' has unresolved Checkpoint A pause triggers.",
            {},
        )
    if wf.get("pending_release_revocation"):
        return (
            "revoked",
            "ORGANIZER_RELEASE_REVOKED",
            f"Fact store '{fs_res}' has pending release revocation; run reconcile, prepare-review, and render first.",
            {},
        )

    live_snap = _compute_organizer_snapshot(meta, facts_raw, decs_raw, manifest_raw, wf, submap_raw)
    org_releases = [r for r in rel_reg.get("releases", []) if r.get("release_root") == wg.ORGANIZER_RELEASE_ROOT]
    if not org_releases:
        return (
            "revoked",
            "NO_ORGANIZER_RELEASE",
            f"Fact store '{fs_res}' has no published Organizer release yet; run prepare-review and render first.",
            {},
        )

    if expected_rel_id is not None:
        matched = [u for u in org_releases if u.get("release_id") == expected_rel_id]
        if not matched:
            return (
                "revoked",
                "ORGANIZER_RELEASE_REVOKED",
                f"Upstream Organizer release '{expected_rel_id}' no longer exists in '{fs_res}'.",
                {},
            )
        target_org = matched[0]
    else:
        target_org = wg.select_latest_effective_release(rel_reg, wg.ORGANIZER_RELEASE_ROOT)
        if target_org is None:
            return (
                "revoked",
                "NO_ORGANIZER_RELEASE",
                f"Fact store '{fs_res}' has no published Organizer release yet; run prepare-review and render first.",
                {},
            )

    if target_org.get("status") in ("staging", "publishing"):
        return (
            "unavailable",
            "ORGANIZER_PUBLISH_IN_PROGRESS",
            f"Organizer release in '{fs_res}' is mid-publish; run Organizer render/recover first.",
            {},
        )
    if target_org.get("revoked") or target_org.get("status", "published") != "published":
        return (
            "revoked",
            "ORGANIZER_RELEASE_REVOKED",
            (
                f"Organizer release in '{fs_res}' is revoked or incomplete ({target_org.get('revoked_reason', '')}). "
                "Run reconcile, prepare-review, and render a clean Organizer release before writing."
            ),
            {"revoked_release_dir": str(fs_res / str(target_org.get("rel_dir", "")))},
        )
    if target_org.get("metadata", {}).get("snapshot_digest") != live_snap or (expected_snap and live_snap != expected_snap):
        return (
            "revoked",
            "ORGANIZER_RELEASE_STALE",
            f"Fact store '{fs_res}' changed after Organizer release; run reconcile/prepare-review/render first.",
            {},
        )
    rel_state, rel_reason = wg._verify_release_files_state(
        fs_res, str(target_org.get("rel_dir", "")), target_org.get("file_hashes", {})
    )
    if rel_state == "io_error":
        return (
            "unavailable",
            f"ORGANIZER_RELEASE_IO_UNAVAILABLE:{rel_reason}",
            f"Organizer release files in '{fs_res / str(target_org.get('rel_dir', ''))}' are temporarily unreadable: {rel_reason}",
            {},
        )
    if rel_state != "intact":
        return (
            "revoked",
            "ORGANIZER_RELEASE_CORRUPT",
            f"Organizer release files in '{fs_res / str(target_org.get('rel_dir', ''))}' are missing or altered ({rel_reason}).",
            {},
        )

    union_sources: List[str] = []
    for raw_sd in list(meta.get("source_dirs", [])) + list(manifest.get("source_dirs", [])):
        if raw_sd != "" and raw_sd not in union_sources:
            union_sources.append(str(raw_sd))

    fp = wg.sha256_str(f"{live_snap}:{target_org.get('release_id', '')}")
    return (
        "ok",
        "",
        "",
        {
            "fact_store_dir": str(fs_res),
            "fingerprint": fp,
            "organizer_release_id": str(target_org.get("release_id", "")),
            "organizer_snapshot_digest": live_snap,
            "organizer_release_dir": str(fs_res / str(target_org.get("rel_dir", ""))),
            "meta": meta,
            "records": records,
            "decisions": decisions,
            "source_dirs": union_sources,
        },
    )


def _inspect_fact_store_readonly(fs_dir_raw: Path, already_locked: bool = False) -> Dict[str, Any]:
    """
    Strictly read-only verification of an external or reused Organizer workspace.
    """
    fs_res = wg.validate_existing_workspace(fs_dir_raw, check_meta_sources=True, require_verified=True)
    ctx = contextlib.nullcontext() if already_locked else wg.store_lock(fs_res, require_verified=True, shared=True)
    with ctx:
        verdict, code, msg, info = _evaluate_upstream_fact_store_locked(fs_res)
        if verdict != "ok":
            raise wg.WorkspaceError(code, msg, info)
        return info


def _canonical_lock_plan(specs: List[Tuple[Path, bool, bool]]) -> List[Tuple[Path, bool, bool]]:
    """
    Deduplicate workspace lock specs by (st_dev, st_ino) (EX overrides SH) and sort
    in global ascending order by ((st_dev, st_ino), normcase(path)) to prevent AB-BA deadlocks.
    """
    merged: Dict[Tuple[Tuple[int, int], str], Tuple[Path, bool, bool]] = {}
    for raw_p, req_ver, shared in specs:
        p_res = raw_p.resolve()
        ident = wg._dir_identity(p_res) or (-1, -1)
        norm = os.path.normcase(str(p_res))
        key = (ident, norm)
        if key in merged:
            prev_p, prev_rv, prev_sh = merged[key]
            merged[key] = (prev_p, prev_rv or req_ver, prev_sh and shared)
        else:
            merged[key] = (p_res, req_ver, shared)
    return [merged[k] for k in sorted(merged.keys())]


def _acquire_canonical_locks_and_run(
    out_dir: Path,
    discover_upstreams: Callable[[], List[str]],
    action: Callable[[Set[str], Dict[str, str]], Any],
) -> Any:
    """
    Acquire multi-workspace locks in global canonical (dev, ino) order using a bounded retry
    if upstream paths changed concurrently before lock acquisition.
    """
    for _attempt in range(4):
        raw_upstreams = [u for u in discover_upstreams() if u]
        lock_specs: List[Tuple[Path, bool, bool]] = [(out_dir, True, False)]
        verified_upstreams: Dict[str, Path] = {}
        pre_unavailable: Dict[str, str] = {}
        for u_str in raw_upstreams:
            if u_str in verified_upstreams or u_str in pre_unavailable:
                continue
            try:
                u_res = wg.validate_existing_workspace(Path(u_str), check_meta_sources=True, require_verified=True)
                verified_upstreams[u_str] = u_res
                lock_specs.append((u_res, True, True))
            except Exception as exc:
                pre_unavailable[u_str] = f"upstream_fact_store_unavailable:{exc}"

        ordered_plan = _canonical_lock_plan(lock_specs)
        with contextlib.ExitStack() as stack:
            locked_norms: Set[str] = set()
            for lp, req_ver, sh in ordered_plan:
                try:
                    stack.enter_context(wg.store_lock(lp, require_verified=req_ver, shared=sh))
                    locked_norms.add(os.path.normcase(str(lp.resolve())))
                except Exception as exc:
                    if os.path.normcase(str(lp.resolve())) == os.path.normcase(str(out_dir.resolve())):
                        raise
                    for orig_s, ores in verified_upstreams.items():
                        if ores == lp:
                            pre_unavailable[orig_s] = f"upstream_lock_unavailable:{exc}"

            needed_now = {u for u in discover_upstreams() if u}
            covered_or_known = set(verified_upstreams.keys()) | set(pre_unavailable.keys())
            if not needed_now.issubset(covered_or_known):
                continue
            return action(locked_norms, pre_unavailable)

    raise wg.WorkspaceError("LOCK_ORDER_CONTENTION", "Referenced upstream workspaces changed repeatedly during lock acquisition.")


def _check_protected_inputs_disjoint(out_dir: Path, protected_inputs: List[str], target_rels: List[str]) -> None:
    out_res = out_dir.resolve()
    out_id = wg._dir_identity(out_res)
    for p_str in protected_inputs:
        if not p_str:
            continue
        p_raw = Path(p_str).expanduser()
        p_res = p_raw.resolve()
        p_norm = os.path.normcase(str(p_res))
        p_id = wg._dir_identity(p_res)
        if p_norm == os.path.normcase(str(out_res)) or (out_id is not None and p_id == out_id):
            raise wg.WorkspaceError("OVERWRITE_FORBIDDEN", f"Protected input matches workspace directory: {p_res}")
        for rel in target_rels:
            cand = (out_res / rel).resolve()
            c_id = wg._dir_identity(cand)
            if (
                os.path.normcase(str(cand)) == p_norm
                or (p_id is not None and c_id == p_id)
                or wg.is_subpath(cand, p_res)
                or wg.is_subpath(p_res, cand)
            ):
                raise wg.WorkspaceError("OVERWRITE_FORBIDDEN", f"Protected input file would be overwritten: {p_res}")


def _sync_upstream_revocations(
    out_dir: Path,
    locked_norms: Set[str],
    pre_unavailable: Optional[Dict[str, str]] = None,
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], Set[str]]:
    """
    Check all active local Writer releases against their ALREADY-LOCKED upstream Organizer fact stores.
    Returns (newly_revoked, temporarily_unavailable, unavailable_release_ids):
    - Definitive invalidations mark releases revoked=True in .cache/releases.json.
    - Transient issues (.store_txn.json, IO/lock failures) leave revoked=False so later calls can recover,
      while excluding those release_ids from active_writer_releases for the current response.
    """
    reg = wg.load_releases_registry(out_dir)
    revoked_now: List[Dict[str, Any]] = []
    unavailable_now: List[Dict[str, Any]] = []
    unavailable_ids: Set[str] = set()
    changed = False
    pre_unavail_map = pre_unavailable or {}

    for r in reg.get("releases", []):
        if r.get("release_root") != wg.WRITER_RELEASE_ROOT or r.get("revoked"):
            continue
        if r.get("status", "published") != "published":
            continue
        meta = r.get("metadata", {})
        fs_str = str(meta.get("fact_store_dir", ""))
        org_rel_id = str(meta.get("organizer_release_id", ""))
        org_snap = str(meta.get("organizer_snapshot_digest", ""))
        if not fs_str or not org_rel_id:
            continue

        verdict = "ok"
        reason = ""
        if fs_str in pre_unavail_map:
            verdict = "unavailable"
            reason = pre_unavail_map[fs_str]
        else:
            try:
                fs_res = Path(fs_str).resolve()
                if os.path.normcase(str(fs_res)) not in locked_norms:
                    verdict = "unavailable"
                    reason = "upstream_not_locked"
                else:
                    verdict, v_code, v_msg, _ = _evaluate_upstream_fact_store_locked(
                        fs_res, expected_rel_id=org_rel_id, expected_snap=org_snap or None
                    )
                    reason = v_code if verdict != "ok" else ""
            except Exception as exc:
                verdict = "unavailable"
                reason = f"upstream_fact_store_unavailable:{exc}"

        if verdict == "revoked":
            r["revoked"] = True
            r["revoked_reason"] = reason
            r["revoked_at"] = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            changed = True
            revoked_now.append({
                "release_id": r.get("release_id", ""),
                "version": r.get("version", ""),
                "release_dir": str(out_dir / str(r.get("rel_dir", ""))),
                "reason": reason,
            })
        elif verdict == "unavailable":
            rid = str(r.get("release_id", ""))
            unavailable_ids.add(rid)
            unavailable_now.append({
                "release_id": rid,
                "version": r.get("version", ""),
                "release_dir": str(out_dir / str(r.get("rel_dir", ""))),
                "reason": reason,
            })

    if changed:
        wg.save_releases_registry(out_dir, reg)
    return revoked_now, unavailable_now, unavailable_ids


def cmd_prepare_workspace(args: argparse.Namespace) -> int:
    if args.reuse_fact_store and not args.fact_store:
        raise wg.WorkspaceError("CONFLICTING_WORKSPACE_ARGS", "--reuse-fact-store requires --fact-store.")
    if args.reuse_fact_store and args.output != "":
        out_cand = Path(args.output).expanduser().resolve()
        fs_cand = Path(args.fact_store).expanduser().resolve()
        if out_cand != fs_cand:
            raise wg.WorkspaceError(
                "CONFLICTING_WORKSPACE_ARGS",
                f"Conflicting --output '{out_cand}' and --reuse-fact-store (fact-store='{fs_cand}'). Omit --output or drop --reuse-fact-store.",
            )

    protected_sources: List[str] = [str(Path(s).expanduser().resolve()) for s in (args.sources or []) if s != ""]
    protected_inputs: List[str] = [str(Path(p).expanduser().resolve()) for p in (args.input_files or []) if p != ""]

    docx_tpl_path: Optional[Path] = None
    docx_tpl_spec: Optional[Dict[str, Any]] = None
    if getattr(args, "docx_template", "") != "":
        docx_tpl_path = _resolve_template_file(args.docx_template, ".docx", "DOCX_TEMPLATE_NOT_FOUND")
        if str(docx_tpl_path) not in protected_inputs:
            protected_inputs.append(str(docx_tpl_path))
        try:
            docx_tpl_spec = docx_tpl.inspect_docx(docx_tpl_path)
        except Exception as exc:
            raise wg.WorkspaceError("DOCX_TEMPLATE_ERROR", f"解析 Word 模板失败: {exc}")

    req_docx_theme = _parse_docx_theme_arg(getattr(args, "docx_theme", "auto"), field_name="--docx-theme")

    fs_info: Dict[str, Any] = {}
    style_profile: Optional[Dict[str, Any]] = None
    if args.fact_store != "":
        fs_dir = Path(args.fact_store).expanduser()
        fs_info = _inspect_fact_store_readonly(fs_dir)
        for sd in fs_info["source_dirs"]:
            if sd not in protected_sources:
                protected_sources.append(sd)
        sp_p = Path(fs_info["fact_store_dir"]) / ".cache" / "style_profile.json"
        if sp_p.exists() and not sp_p.is_symlink():
            try:
                sp_raw = json.loads(wg.read_text_nofollow(Path(fs_info["fact_store_dir"]), ".cache/style_profile.json"))
                man_raw = json.loads(wg.read_text_nofollow(Path(fs_info["fact_store_dir"]), ".cache/manifest.json"))
                by_path = {f.get("path"): f for f in man_raw.get("files", []) if isinstance(f, dict)}
                bound = sp_raw.get("bound_sources") if isinstance(sp_raw, dict) else None
                sources_valid = isinstance(bound, dict) and len(bound) > 0 and all(
                    (ent := by_path.get(spath)) is not None
                    and not ent.get("withheld_for_secret")
                    and ent.get("status") != "excluded"
                    and ent.get("sha256") == shash
                    for spath, shash in bound.items()
                )
                if isinstance(sp_raw, dict) and not sp_raw.get("stale") and sp_raw.get("candidate_count", 0) > 0 and sources_valid:
                    style_profile = {
                        "candidate_count": sp_raw.get("candidate_count"),
                        "person_preference": sp_raw.get("person_preference"),
                        "avg_sentence_chars": sp_raw.get("avg_sentence_chars"),
                        "frequent_action_verbs": sp_raw.get("frequent_action_verbs", []),
                        "snippets": sp_raw.get("snippets", []),
                        "note": sp_raw.get("note", ""),
                    }
            except Exception:
                style_profile = None

    reuse_fs = False
    if fs_info and (args.reuse_fact_store or (args.output != "" and Path(args.output).expanduser().resolve() == Path(fs_info["fact_store_dir"]))):
        reuse_fs = True
        fs_path = Path(fs_info["fact_store_dir"])
        wg.check_disjoint_from_sources(fs_path, [Path(s) for s in protected_sources])
        out_dir = fs_path
        res_info = {
            "actual_output_dir": str(out_dir),
            "mode": "reuse_fact_store",
            "auto_nested_in_parent": False,
        }
    else:
        disjoint_targets = list(protected_sources)
        if fs_info:
            disjoint_targets.append(fs_info["fact_store_dir"])
        res_info = wg.resolve_workspace_dir(
            sources=disjoint_targets,
            output=args.output if args.output != "" else None,
            initial_cwd=args.cwd if args.cwd != "" else None,
            create=False,
        )
        # Check protected_inputs BEFORE creating/writing anything!
        _check_protected_inputs_disjoint(
            Path(res_info["actual_output_dir"]),
            protected_inputs,
            [".store.lock", ".cache/tmp_releases", WRITER_STATE_REL, WRITER_OUTLINE_REL, WRITER_AUDIT_REL, WRITER_DOCX_INSPECT_REL, wg.RELEASES_REGISTRY_REL, wg.MANAGED_REGISTRY_REL],
        )
        res_info = wg.resolve_workspace_dir(
            sources=disjoint_targets,
            output=args.output if args.output != "" else None,
            initial_cwd=args.cwd if args.cwd != "" else None,
            create=True,
        )
        out_dir = Path(res_info["actual_output_dir"])

    _check_protected_inputs_disjoint(
        out_dir,
        protected_inputs,
        [".store.lock", ".cache/tmp_releases", WRITER_STATE_REL, WRITER_OUTLINE_REL, WRITER_AUDIT_REL, WRITER_DOCX_INSPECT_REL, wg.RELEASES_REGISTRY_REL, wg.MANAGED_REGISTRY_REL],
    )

    with wg.store_lock(out_dir, require_verified=reuse_fs):
        prior_state: Dict[str, Any] = {}
        st_prev_p = wg.assert_no_symlink_chain(out_dir, WRITER_STATE_REL)
        if st_prev_p.exists():
            try:
                loaded_prev = json.loads(wg.read_text_nofollow(out_dir, WRITER_STATE_REL))
                if isinstance(loaded_prev, dict):
                    prior_state = loaded_prev
            except Exception:
                prior_state = {}
        for prev_sd in prior_state.get("protected_source_dirs", []) or []:
            if isinstance(prev_sd, str) and prev_sd and prev_sd not in protected_sources:
                protected_sources.append(prev_sd)
        for prev_in in prior_state.get("protected_input_files", []) or []:
            if isinstance(prev_in, str) and prev_in and prev_in not in protected_inputs:
                protected_inputs.append(prev_in)
        prev_tpl = str(prior_state.get("docx_template_path") or "").strip()
        if prev_tpl and prev_tpl not in protected_inputs:
            protected_inputs.append(prev_tpl)
        _check_protected_inputs_disjoint(
            out_dir,
            protected_inputs,
            [".store.lock", ".cache/tmp_releases", WRITER_STATE_REL, WRITER_OUTLINE_REL, WRITER_AUDIT_REL, WRITER_DOCX_INSPECT_REL, wg.RELEASES_REGISTRY_REL, wg.MANAGED_REGISTRY_REL],
        )

        wg.ensure_dir_no_symlink(out_dir, ".cache", mode=0o700)
        old_state_txt: Optional[str] = None
        if st_prev_p.exists() and not st_prev_p.is_symlink():
            st_reg, _ = wg.reconcile_pending_managed_files(out_dir)
            st_ent = st_reg.get("files", {}).get(WRITER_STATE_REL)
            if (
                not isinstance(st_ent, dict)
                or st_ent.get("kind") != "writer_state"
                or not wg.is_managed_file_intact(out_dir, WRITER_STATE_REL, st_reg)
            ):
                raise wg.WorkspaceError("OVERWRITE_FORBIDDEN", f"Existing '{WRITER_STATE_REL}' was modified outside managed state.")
            old_state_txt = wg.read_text_nofollow(out_dir, WRITER_STATE_REL)

        audit_p_chk = wg.assert_no_symlink_chain(out_dir, WRITER_AUDIT_REL)
        old_audit_txt: Optional[str] = None
        if audit_p_chk.exists():
            aud_reg, _ = wg.reconcile_pending_managed_files(out_dir)
            aud_ent = aud_reg.get("files", {}).get(WRITER_AUDIT_REL)
            if (
                not isinstance(aud_ent, dict)
                or aud_ent.get("kind") != "writer_audit"
                or not wg.is_managed_file_intact(out_dir, WRITER_AUDIT_REL, aud_reg)
            ):
                raise wg.WorkspaceError(
                    "OVERWRITE_FORBIDDEN",
                    f"Existing '{WRITER_AUDIT_REL}' is not an intact Writer-owned file; refusing to clear.",
                )
            old_audit_txt = wg.read_text_nofollow(out_dir, WRITER_AUDIT_REL)

        insp_p = wg.assert_no_symlink_chain(out_dir, WRITER_DOCX_INSPECT_REL)
        old_insp_txt: Optional[str] = None
        if insp_p.exists() and not insp_p.is_symlink():
            old_reg, _ = wg.reconcile_pending_managed_files(out_dir)
            old_ent = old_reg.get("files", {}).get(WRITER_DOCX_INSPECT_REL)
            if (
                not isinstance(old_ent, dict)
                or old_ent.get("kind") != "writer_docx_template_inspect"
                or not wg.is_managed_file_intact(out_dir, WRITER_DOCX_INSPECT_REL, old_reg)
            ):
                raise wg.WorkspaceError(
                    "OVERWRITE_FORBIDDEN",
                    f"Existing '{WRITER_DOCX_INSPECT_REL}' was modified outside managed state; refusing to overwrite or remove.",
                )
            old_insp_txt = wg.read_text_nofollow(out_dir, WRITER_DOCX_INSPECT_REL)
        elif insp_p.exists():
            raise wg.WorkspaceError("SYMLINK_FORBIDDEN", f"Refusing symlink at '{WRITER_DOCX_INSPECT_REL}'.")

        resolved_docx_theme: Optional[str] = None
        if docx_tpl_path is None:
            if req_docx_theme == "auto":
                prev_st_obj: Dict[str, Any] = {}
                if old_state_txt is not None:
                    try:
                        loaded_prev = json.loads(old_state_txt)
                        if isinstance(loaded_prev, dict):
                            prev_st_obj = loaded_prev
                    except Exception:
                        prev_st_obj = {}
                prev_req = str(prev_st_obj.get("docx_theme_requested") or "").strip()
                prev_res = prev_st_obj.get("docx_theme_resolved")
                if (
                    (not prev_req or prev_req == "auto")
                    and isinstance(prev_res, str)
                    and prev_res in exporter.DOCX_FLAGSHIP_THEMES
                ):
                    resolved_docx_theme = prev_res
                else:
                    resolved_docx_theme = exporter.pick_random_docx_theme()
            else:
                resolved_docx_theme = req_docx_theme

        state = {
            "suite": wg.SUITE_NAME,
            "mode": "fact_store" if fs_info else "lightweight",
            "fact_store_dir": fs_info.get("fact_store_dir", ""),
            "fact_store_fingerprint": fs_info.get("fingerprint", ""),
            "organizer_release_id": fs_info.get("organizer_release_id", ""),
            "organizer_snapshot_digest": fs_info.get("organizer_snapshot_digest", ""),
            "protected_source_dirs": protected_sources,
            "protected_input_files": protected_inputs,
            "docx_template_path": str(docx_tpl_path) if docx_tpl_path else "",
            "docx_template_sha256": docx_tpl_spec["template_sha256"] if docx_tpl_spec else "",
            "docx_theme_requested": req_docx_theme,
            "docx_theme_resolved": resolved_docx_theme,
            "docx_render_version": exporter.DOCX_RENDER_VERSION,
            "outline_sha256": "",
            "updated_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }

        pre_reg = wg.load_managed_registry(out_dir)
        pre_orphan_keys = {
            (str(o.get("target_rel", "")), str(o.get("tmp_rel", "")), o.get("dev"), o.get("ino"))
            for o in (pre_reg.get("orphaned_temps") or [])
            if isinstance(o, dict)
        }
        docx_tpl_summary: Optional[Dict[str, Any]] = None
        insp_mutated = False
        state_mutated = False
        audit_mutated = False
        try:
            if docx_tpl_path and docx_tpl_spec is not None:
                insp_mutated = True
                _safe_write_writer_cache(
                    out_dir,
                    WRITER_DOCX_INSPECT_REL,
                    json.dumps(docx_tpl_spec, ensure_ascii=False, indent=2),
                    kind="writer_docx_template_inspect",
                )
                docx_tpl_summary = {
                    "path": str(docx_tpl_path),
                    "sha256": docx_tpl_spec["template_sha256"],
                    "slot_count": docx_tpl_spec["slot_count"],
                    "section_count": len(docx_tpl_spec["sections"]),
                    "table_count": sum(1 for st in docx_tpl_spec["structure"] if st.get("kind") == "table"),
                    "inspect_path": str(out_dir / WRITER_DOCX_INSPECT_REL),
                }
            elif insp_p.exists():
                mreg, _ = wg.reconcile_pending_managed_files(out_dir)
                insp_mutated = True
                if not wg.safe_unlink_managed(out_dir, WRITER_DOCX_INSPECT_REL, mreg):
                    raise wg.WorkspaceError(
                        "OVERWRITE_FORBIDDEN",
                        f"Failed verified ownership unlink for '{WRITER_DOCX_INSPECT_REL}'.",
                    )
                wg.save_managed_registry(out_dir, mreg)

            state_mutated = True
            _safe_write_writer_cache(out_dir, WRITER_STATE_REL, json.dumps(state, ensure_ascii=False, indent=2), kind="writer_state")
            audit_mutated = True
            _safe_clear_writer_audit(out_dir)
        except Exception as orig_exc:
            rollback_errors: List[str] = []
            touched_rels: List[str] = []
            if insp_mutated:
                touched_rels.append(WRITER_DOCX_INSPECT_REL)
            if state_mutated:
                touched_rels.append(WRITER_STATE_REL)
            if audit_mutated:
                touched_rels.append(WRITER_AUDIT_REL)
            rec_reg: Optional[Dict[str, Any]] = None
            try:
                rec_reg, _ = wg.reconcile_pending_managed_files(out_dir)
            except Exception as rec_exc:
                rollback_errors.append(f"reconcile:{rec_exc}")
            if rec_reg is not None:
                files_map = rec_reg.get("files", {})
                for chk_rel in touched_rels:
                    meta = files_map.get(chk_rel)
                    if isinstance(meta, dict) and (meta.get("pending_sha256") or meta.get("pending_cleanup_note")):
                        rollback_errors.append(
                            f"pending:{chk_rel}:{meta.get('pending_cleanup_note') or meta.get('pending_sha256')}"
                        )
                for orph in (rec_reg.get("orphaned_temps") or []):
                    if not isinstance(orph, dict):
                        continue
                    trel = str(orph.get("target_rel", ""))
                    okey = (trel, str(orph.get("tmp_rel", "")), orph.get("dev"), orph.get("ino"))
                    if trel in touched_rels and orph.get("status") in ("io_error", "mismatch") and okey not in pre_orphan_keys:
                        rollback_errors.append(f"orphan:{trel}:{orph.get('status')}:{orph.get('tmp_rel')}")
            if audit_mutated and old_audit_txt is not None and not audit_p_chk.exists():
                try:
                    _safe_write_writer_cache(out_dir, WRITER_AUDIT_REL, old_audit_txt, kind="writer_audit")
                except Exception as rb_exc:
                    rollback_errors.append(f"audit:{rb_exc}")
            if state_mutated:
                try:
                    if old_state_txt is not None:
                        _safe_write_writer_cache(out_dir, WRITER_STATE_REL, old_state_txt, kind="writer_state")
                    elif st_prev_p.exists():
                        sreg, _ = wg.reconcile_pending_managed_files(out_dir)
                        if not wg.safe_unlink_managed(out_dir, WRITER_STATE_REL, sreg):
                            raise wg.WorkspaceError("OVERWRITE_FORBIDDEN", f"Failed rollback unlink of '{WRITER_STATE_REL}'.")
                        wg.save_managed_registry(out_dir, sreg)
                except Exception as rb_exc:
                    rollback_errors.append(f"state:{rb_exc}")
            if insp_mutated:
                try:
                    if old_insp_txt is not None:
                        _safe_write_writer_cache(out_dir, WRITER_DOCX_INSPECT_REL, old_insp_txt, kind="writer_docx_template_inspect")
                    elif insp_p.exists():
                        rmreg, _ = wg.reconcile_pending_managed_files(out_dir)
                        if not wg.safe_unlink_managed(out_dir, WRITER_DOCX_INSPECT_REL, rmreg):
                            raise wg.WorkspaceError("OVERWRITE_FORBIDDEN", f"Failed rollback unlink of '{WRITER_DOCX_INSPECT_REL}'.")
                        wg.save_managed_registry(out_dir, rmreg)
                except Exception as rb_exc:
                    rollback_errors.append(f"inspect:{rb_exc}")
            if rollback_errors:
                raise wg.WorkspaceError(
                    "PREPARE_ROLLBACK_FAILED",
                    f"准备写作工作区失败且状态回滚未完全成功（初始错误: {orig_exc}；回滚失败: {'; '.join(rollback_errors)}）。",
                ) from orig_exc
            raise

    print(json.dumps({
        "actual_output_dir": str(out_dir),
        "mode": state["mode"],
        "fact_store_dir": state["fact_store_dir"],
        "organizer_release_id": state["organizer_release_id"],
        "subject_person": fs_info.get("meta", {}).get("subject_person", ""),
        "report_period": fs_info.get("meta", {}).get("report_period", ""),
        "style_profile": style_profile,
        "docx_template": docx_tpl_summary,
        "docx_theme_requested": state["docx_theme_requested"],
        "docx_theme_resolved": state["docx_theme_resolved"],
        "docx_render_version": state["docx_render_version"],
        "protected_source_dirs": protected_sources,
        "protected_input_files": protected_inputs,
        "auto_nested_in_parent": bool(res_info.get("auto_nested_in_parent")),
        "next_action": "DRAFT_OUTLINE_AND_RECORD_OUTLINE",
    }, ensure_ascii=False, indent=2))
    return 0


def cmd_record_outline(args: argparse.Namespace) -> int:
    out_dir = wg.validate_existing_workspace(Path(args.output).expanduser(), require_verified=True)
    outline_text = sys.stdin.read()
    if not outline_text or not outline_text.strip():
        print("[ERROR] Outline text from stdin cannot be empty.", file=sys.stderr)
        return 2

    with wg.store_lock(out_dir, require_verified=True):
        st_p = wg.assert_no_symlink_chain(out_dir, WRITER_STATE_REL)
        if not st_p.exists():
            print("[ERROR] writer_state.json missing; run prepare-workspace first.", file=sys.stderr)
            return 2
        wstate = json.loads(wg.read_text_nofollow(out_dir, WRITER_STATE_REL))
        _check_protected_inputs_disjoint(
            out_dir,
            wstate.get("protected_input_files", []),
            [WRITER_STATE_REL, WRITER_OUTLINE_REL, WRITER_AUDIT_REL],
        )
        digest = wg.sha256_str(outline_text.strip())
        _safe_write_writer_cache(out_dir, WRITER_OUTLINE_REL, outline_text.strip() + "\n", kind="writer_outline")
        if wstate.get("outline_sha256") != digest:
            wstate.pop("critic_state", None)
        wstate["outline_sha256"] = digest
        wstate["outline_recorded_at"] = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        _safe_write_writer_cache(out_dir, WRITER_STATE_REL, json.dumps(wstate, ensure_ascii=False, indent=2), kind="writer_state")
        _safe_clear_writer_audit(out_dir)

    print(json.dumps({
        "actual_output_dir": str(out_dir),
        "outline_digest": digest,
        "next_action": "PROCEED_TO_DRAFT",
    }, ensure_ascii=False, indent=2))
    return 0


def cmd_record_critic(args: argparse.Namespace) -> int:
    """
    Record a same-model critic review / auto-revision round with a hard cap of MAX_CRITIC_ROUNDS=2.
    Supports modes: 'subagent' | 'new_session' | 'self_review_same_context'.
    """
    out_dir = wg.validate_existing_workspace(Path(args.output).expanduser(), require_verified=True)
    raw_in = sys.stdin.read()
    try:
        payload = json.loads(raw_in)
    except json.JSONDecodeError as exc:
        print(f"[ERROR] Invalid JSON payload on stdin: {exc}", file=sys.stderr)
        return 2
    if not isinstance(payload, dict):
        print("[ERROR] Critic payload must be a JSON object.", file=sys.stderr)
        return 2

    mode = str(payload.get("mode", "subagent")).strip()
    if mode not in ALLOWED_CRITIC_MODES:
        raise wg.WorkspaceError("INVALID_CRITIC_MODE", f"mode must be one of {ALLOWED_CRITIC_MODES}, got '{mode}'.")
    outline_digest = str(payload.get("outline_digest", "")).strip()
    blocking_count = int(payload.get("blocking_count", 0))
    revision_applied = bool(payload.get("revision_applied", False))
    issues = payload.get("issues") or []
    if blocking_count < 0:
        raise wg.WorkspaceError("INVALID_PAYLOAD", "blocking_count cannot be negative.")

    with wg.store_lock(out_dir, require_verified=True):
        st_p = wg.assert_no_symlink_chain(out_dir, WRITER_STATE_REL)
        if not st_p.exists():
            raise wg.WorkspaceError("INVALID_WORKSPACE", "writer_state.json missing; run prepare-workspace first.")
        wstate = json.loads(wg.read_text_nofollow(out_dir, WRITER_STATE_REL))
        recorded_outline = str(wstate.get("outline_sha256", "")).strip()
        if not recorded_outline or outline_digest != recorded_outline:
            raise wg.WorkspaceError("OUTLINE_DIGEST_MISMATCH", "outline_digest mismatch in record-critic; re-run after current outline.")

        cstate = wstate.get("critic_state") or {}
        if cstate.get("outline_sha256") != recorded_outline:
            cstate = {"outline_sha256": recorded_outline, "revisions_applied": 0, "checks": 0, "history": []}

        rev_count = int(cstate.get("revisions_applied", 0))
        if revision_applied and rev_count >= MAX_CRITIC_ROUNDS:
            raise wg.WorkspaceError(
                "CRITIC_MAX_ROUNDS_EXCEEDED",
                f"已达到同模型苛刻纠错自动改稿上限（最多 {MAX_CRITIC_ROUNDS} 轮）；若仍有阻断项，请以 draft 工作稿交付并交由用户拍板。",
            )

        if revision_applied:
            rev_count += 1
        cstate["checks"] = int(cstate.get("checks", 0)) + 1
        cstate["revisions_applied"] = rev_count
        cstate["last_mode"] = mode
        cstate["last_blocking_count"] = blocking_count
        cstate.setdefault("history", []).append({
            "check_seq": cstate["checks"],
            "mode": mode,
            "revision_applied": revision_applied,
            "revision_round": rev_count,
            "blocking_count": blocking_count,
            "issue_count": len(issues) if isinstance(issues, list) else 0,
            "recorded_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        })
        wstate["critic_state"] = cstate
        _safe_write_writer_cache(out_dir, WRITER_STATE_REL, json.dumps(wstate, ensure_ascii=False, indent=2), kind="writer_state")

    can_finalize = blocking_count == 0
    if blocking_count > 0 and rev_count >= MAX_CRITIC_ROUNDS:
        next_act = "STOP_AUTO_REVISION_DELIVER_DRAFT_TO_USER"
    elif blocking_count > 0:
        next_act = f"APPLY_REVISION_ROUND_{rev_count + 1}"
    else:
        next_act = "PROCEED_TO_PREPARE_AUDIT"

    print(json.dumps({
        "actual_output_dir": str(out_dir),
        "mode": mode,
        "revisions_applied": rev_count,
        "max_critic_rounds": MAX_CRITIC_ROUNDS,
        "remaining_revision_rounds": max(0, MAX_CRITIC_ROUNDS - rev_count),
        "blocking_count": blocking_count,
        "can_finalize": can_finalize,
        "next_action": next_act,
    }, ensure_ascii=False, indent=2))
    return 0


def _compute_bundle_digest(
    doc_kind: str,
    outline_digest: str,
    body_md: str,
    checklist_md: str,
    handoff_md: str,
    docx_template_plan: Optional[Dict[str, Any]] = None,
    docx_template_path: str = "",
    docx_template_sha256: str = "",
    docx_mode: str = "editorial",
    docx_theme_resolved: Optional[str] = None,
    docx_render_version: str = "",
) -> str:
    payload_obj: Dict[str, Any] = {
        "doc_kind": doc_kind,
        "outline_digest": outline_digest,
        "body_markdown": body_md,
        "checklist_markdown": checklist_md,
        "ppt_handoff_markdown": handoff_md,
    }
    if docx_template_plan is not None or docx_template_path:
        payload_obj["docx_template_plan"] = docx_template_plan
        raw_toc = docx_template_plan.get("toc_text_replacements") if isinstance(docx_template_plan, dict) else None
        if isinstance(raw_toc, dict):
            payload_obj["toc_text_replacements_ordered"] = [[str(k), str(v)] for k, v in raw_toc.items()]
        elif isinstance(raw_toc, list):
            payload_obj["toc_text_replacements_ordered"] = raw_toc
        payload_obj["docx_template_path"] = docx_template_path
        payload_obj["docx_template_sha256"] = docx_template_sha256
    else:
        payload_obj["docx_mode"] = docx_mode
        payload_obj["docx_theme"] = docx_theme_resolved
        payload_obj["docx_render_version"] = docx_render_version
    blob = json.dumps(payload_obj, ensure_ascii=False, sort_keys=True)
    return wg.sha256_str(blob)


def _validate_writer_bundle_locked(
    out_dir: Path,
    payload: Dict[str, Any],
    already_locked_fs: bool = False,
    audit_snapshot: Optional[Dict[str, Any]] = None,
    allow_state_backfill: bool = False,
) -> Dict[str, Any]:
    doc_kind = str(payload.get("doc_kind", "")).strip()
    if doc_kind not in ("draft", "final"):
        raise wg.WorkspaceError("INVALID_PAYLOAD", "doc_kind must be 'draft' or 'final'.")

    body_md = str(payload.get("body_markdown", ""))
    checklist_md = str(payload.get("checklist_markdown", ""))
    handoff_md = str(payload.get("ppt_handoff_markdown", ""))
    provided_outline_digest = str(payload.get("outline_digest", "")).strip()

    if not body_md.strip() or not checklist_md.strip() or not handoff_md.strip():
        raise wg.WorkspaceError(
            "INVALID_PAYLOAD",
            "body_markdown, checklist_markdown, and ppt_handoff_markdown must all be non-empty.",
        )

    if doc_kind == "final" and ("【待补" in body_md or "【待补" in handoff_md):
        raise wg.WorkspaceError(
            "UNRESOLVED_PLACEHOLDER_IN_FINAL",
            "'年终总结_终稿.md' and 'ppt_handoff.md' cannot contain '【待补' placeholders. Resolve with user or deliver as 'draft'.",
        )

    st_p = wg.assert_no_symlink_chain(out_dir, WRITER_STATE_REL)
    if not st_p.exists():
        raise wg.WorkspaceError("INVALID_WORKSPACE", "writer_state.json missing; run prepare-workspace first.")
    st_reg, _ = wg.reconcile_pending_managed_files(out_dir)
    st_ent = st_reg.get("files", {}).get(WRITER_STATE_REL)
    if (
        not isinstance(st_ent, dict)
        or st_ent.get("kind") != "writer_state"
        or not wg.is_managed_file_intact(out_dir, WRITER_STATE_REL, st_reg)
    ):
        raise wg.WorkspaceError("OVERWRITE_FORBIDDEN", f"Existing '{WRITER_STATE_REL}' is not an intact writer_state managed file.")
    wstate = json.loads(wg.read_text_nofollow(out_dir, WRITER_STATE_REL))

    payload_req_theme = _parse_docx_theme_arg(payload["docx_theme"], field_name="docx_theme") if "docx_theme" in payload else "auto"

    docx_tpl_plan = payload.get("docx_template_plan")
    resolved_tpl_path = ""
    resolved_tpl_sha = ""
    tpl_text_blob = ""
    rendered_docx_bytes: Optional[bytes] = None
    rendered_docx_text = ""
    rendered_docx_cites: Set[str] = set()
    plan_to_apply: Optional[Dict[str, Any]] = None
    if docx_tpl_plan is not None:
        if not isinstance(docx_tpl_plan, dict):
            raise wg.WorkspaceError("INVALID_PAYLOAD", "docx_template_plan must be a JSON object.")
        if "expected_template_sha256" in docx_tpl_plan and not isinstance(docx_tpl_plan["expected_template_sha256"], str):
            raise wg.WorkspaceError("INVALID_PAYLOAD", "docx_template_plan.expected_template_sha256 必须是字符串。")
        if "edits" in docx_tpl_plan:
            edits_raw = docx_tpl_plan["edits"]
            if not isinstance(edits_raw, list):
                raise wg.WorkspaceError("INVALID_PAYLOAD", "docx_template_plan.edits 必须是列表。")
            for ed in edits_raw:
                if (
                    not isinstance(ed, dict)
                    or not isinstance(ed.get("slot_id"), str)
                    or ed.get("value") is None
                    or isinstance(ed.get("value"), (dict, list))
                ):
                    raise wg.WorkspaceError("INVALID_PAYLOAD", "docx_template_plan.edits[].value 必须是纯文本或非空标量。")
        if "table_updates" in docx_tpl_plan:
            tu_raw = docx_tpl_plan["table_updates"]
            if not isinstance(tu_raw, list):
                raise wg.WorkspaceError("INVALID_PAYLOAD", "docx_template_plan.table_updates 必须是列表。")
            for tu in tu_raw:
                if not isinstance(tu, dict):
                    raise wg.WorkspaceError("INVALID_PAYLOAD", "docx_template_plan.table_updates 项必须是对象。")
                for idx_field in ("template_row_idx", "keep_header_rows", "keep_tail_rows"):
                    if idx_field in tu and (type(tu[idx_field]) is not int or tu[idx_field] < 0):
                        raise wg.WorkspaceError("INVALID_PAYLOAD", f"docx_template_plan.table_updates[].{idx_field} 必须是非负整数。")
                if "rows" in tu:
                    rows_raw = tu["rows"]
                    if not isinstance(rows_raw, list):
                        raise wg.WorkspaceError("INVALID_PAYLOAD", "docx_template_plan.table_updates[].rows 必须是二维列表。")
                    for row in rows_raw:
                        if not isinstance(row, list) or any(cell is None or isinstance(cell, (dict, list)) for cell in row):
                            raise wg.WorkspaceError("INVALID_PAYLOAD", "docx_template_plan.table_updates[].rows 每行必须是基础标量列表。")
        if "append_before_body_index" in docx_tpl_plan:
            app_spec = docx_tpl_plan["append_before_body_index"]
            if not isinstance(app_spec, dict) or ("items" in app_spec and not isinstance(app_spec["items"], list)):
                raise wg.WorkspaceError("INVALID_PAYLOAD", "docx_template_plan.append_before_body_index.items 必须是列表。")
            if "anchor_body_index" not in app_spec or type(app_spec["anchor_body_index"]) is not int or app_spec["anchor_body_index"] < 0:
                raise wg.WorkspaceError("INVALID_PAYLOAD", "docx_template_plan.append_before_body_index.anchor_body_index 必须是非负整数。")
            for it in app_spec.get("items", []):
                if not isinstance(it, dict):
                    raise wg.WorkspaceError("INVALID_PAYLOAD", "docx_template_plan.append_before_body_index.items 项必须是对象。")
                if "clone_body_index" not in it or type(it["clone_body_index"]) is not int or it["clone_body_index"] < 0:
                    raise wg.WorkspaceError("INVALID_PAYLOAD", "docx_template_plan.append_before_body_index.items[].clone_body_index 必须是非负整数。")
                if "runs" in it:
                    if not isinstance(it["runs"], list) or any(rv is None or isinstance(rv, (dict, list)) for rv in it["runs"]):
                        raise wg.WorkspaceError("INVALID_PAYLOAD", "docx_template_plan.append_before_body_index.items[].runs 必须是基础标量列表。")
                else:
                    val_key = "text" if "text" in it else "value"
                    if val_key not in it or it[val_key] is None or isinstance(it[val_key], (dict, list)):
                        raise wg.WorkspaceError("INVALID_PAYLOAD", "docx_template_plan.append_before_body_index.items 文本必须是基础标量。")
        if "delete_body_indices" in docx_tpl_plan:
            del_idx_raw = docx_tpl_plan["delete_body_indices"]
            if not isinstance(del_idx_raw, list) or any(type(x) is not int or x < 0 for x in del_idx_raw):
                raise wg.WorkspaceError("INVALID_PAYLOAD", "docx_template_plan.delete_body_indices 必须是非负整数列表。")
        if "toc_text_replacements" in docx_tpl_plan:
            raw_toc = docx_tpl_plan["toc_text_replacements"]
            if isinstance(raw_toc, dict):
                for tk, tv in raw_toc.items():
                    if tk is None or isinstance(tk, (dict, list)) or not str(tk) or tv is None or isinstance(tv, (dict, list)):
                        raise wg.WorkspaceError("INVALID_PAYLOAD", "docx_template_plan.toc_text_replacements 键值必须是非空基础标量。")
            elif isinstance(raw_toc, list):
                for pair in raw_toc:
                    if (
                        not isinstance(pair, list)
                        or len(pair) != 2
                        or any(x is None or isinstance(x, (dict, list)) for x in pair)
                        or not str(pair[0])
                    ):
                        raise wg.WorkspaceError("INVALID_PAYLOAD", "docx_template_plan.toc_text_replacements 列表项必须是二元非空基础标量列表。")
            else:
                raise wg.WorkspaceError("INVALID_PAYLOAD", "docx_template_plan.toc_text_replacements 格式无效。")
        req_fmts = payload.get("export_formats")
        if req_fmts is not None:
            if not isinstance(req_fmts, list):
                raise wg.WorkspaceError("INVALID_PAYLOAD", "export_formats must be a list of format names.")
            eff_fmts = [str(f).strip().lower().lstrip(".") for f in req_fmts if str(f).strip()]
            if "docx" not in eff_fmts:
                raise wg.WorkspaceError("INVALID_PAYLOAD", "提供 docx_template_plan 时 export_formats 必须包含 'docx'。")
        raw_tpl_arg = str(payload.get("docx_template") or "").strip()
        bound_tpl_arg = str(wstate.get("docx_template_path") or "").strip()
        bound_tpl_sha = str(wstate.get("docx_template_sha256") or "").strip()
        chosen_raw = raw_tpl_arg or bound_tpl_arg
        if not chosen_raw:
            raise wg.WorkspaceError("DOCX_TEMPLATE_REQUIRED", "使用 docx_template_plan 时须先通过 --docx-template 绑定或传入模板路径。")
        tpl_p = _resolve_template_file(chosen_raw, ".docx", "DOCX_TEMPLATE_NOT_FOUND")
        if bound_tpl_arg and tpl_p != Path(bound_tpl_arg).resolve():
            raise wg.WorkspaceError(
                "DOCX_TEMPLATE_MISMATCH",
                f"模板路径与 prepare-workspace 绑定不一致（已绑定 '{bound_tpl_arg}'，传入 '{tpl_p}'）。",
            )
        tpl_bytes = tpl_p.read_bytes()
        live_tpl_sha = wg.sha256_bytes(tpl_bytes)
        if bound_tpl_sha and live_tpl_sha != bound_tpl_sha:
            raise wg.WorkspaceError("DOCX_TEMPLATE_MISMATCH", "Word 模板原文件在 prepare-workspace 后发生变化。")
        plan_exp_sha = str(docx_tpl_plan.get("expected_template_sha256") or "").strip()
        if plan_exp_sha and plan_exp_sha != live_tpl_sha:
            raise wg.WorkspaceError("DOCX_TEMPLATE_MISMATCH", "docx_template_plan.expected_template_sha256 与模板哈希不符。")
        plan_to_apply = dict(docx_tpl_plan)
        plan_to_apply["expected_template_sha256"] = live_tpl_sha
        try:
            rendered_docx_bytes, _ = docx_tpl.apply_docx_plan_raw(tpl_bytes, tpl_p, plan_to_apply)
            rendered_docx_text = docx_tpl.extract_docx_visible_text(rendered_docx_bytes)
            rendered_docx_cites = docx_tpl.extract_docx_citation_ids(rendered_docx_bytes)
        except Exception as exc:
            raise wg.WorkspaceError("DOCX_TEMPLATE_ERROR", f"套用 Word 模板失败: {exc}")
        tpl_text_blob = "\n".join(_iter_json_strings(docx_tpl_plan))
        if doc_kind == "final" and ("【待补" in tpl_text_blob or "【待补" in rendered_docx_text):
            raise wg.WorkspaceError(
                "UNRESOLVED_PLACEHOLDER_IN_FINAL",
                "Word 模板填充成品或方案中仍存在未决 '【待补' 占位符，请补齐或先以 'draft' 交付。",
            )
        try:
            rendered_docx_bytes = docx_tpl.migrate_docx_citations_to_traceability_appendix(rendered_docx_bytes)
        except Exception as exc:
            raise wg.WorkspaceError("DOCX_TEMPLATE_ERROR", f"Word 模板事实依据索引整理失败: {exc}")
        resolved_tpl_path = str(tpl_p)
        resolved_tpl_sha = live_tpl_sha

    protected_sources = [Path(s) for s in wstate.get("protected_source_dirs", []) if s != ""]
    wg.check_disjoint_from_sources(out_dir, protected_sources)

    recorded_outline = str(wstate.get("outline_sha256", "")).strip()
    out_md_p = wg.assert_no_symlink_chain(out_dir, WRITER_OUTLINE_REL)
    if not recorded_outline or not out_md_p.exists():
        raise wg.WorkspaceError("OUTLINE_NOT_RECORDED", "Outline not recorded yet; run 'record-outline' and confirm with user first.")
    live_outline_digest = wg.sha256_str(wg.read_text_nofollow(out_dir, WRITER_OUTLINE_REL).strip())
    if live_outline_digest != recorded_outline:
        raise wg.WorkspaceError("OUTLINE_DRIFTED", "Recorded outline file on disk was modified; re-run 'record-outline'.")
    if not provided_outline_digest or provided_outline_digest != recorded_outline:
        raise wg.WorkspaceError(
            "OUTLINE_DIGEST_MISMATCH",
            f"outline_digest is required and must match '{recorded_outline}' (got '{provided_outline_digest}').",
        )

    cstate = wstate.get("critic_state") or {}
    if doc_kind == "final" and cstate.get("outline_sha256") == recorded_outline and int(cstate.get("last_blocking_count", 0)) > 0:
        raise wg.WorkspaceError(
            "UNRESOLVED_CRITIC_BLOCKERS",
            f"苛刻纠错仍存在 {cstate.get('last_blocking_count')} 项阻断问题（已修改 {cstate.get('revisions_applied', 0)}/{MAX_CRITIC_ROUNDS} 轮），禁止直接发布终稿，请改用 doc_kind='draft' 交付给用户定夺。",
        )

    warnings: List[str] = []
    cited_excerpts: List[Dict[str, Any]] = []
    fs_info: Dict[str, Any] = {}
    if wstate.get("mode") == "fact_store":
        fs_dir_str = str(wstate.get("fact_store_dir", ""))
        if not fs_dir_str:
            raise wg.WorkspaceError("INVALID_WORKSPACE", "Missing fact_store_dir in writer_state.json.")
        fs_info = _inspect_fact_store_readonly(Path(fs_dir_str), already_locked=already_locked_fs)
        if fs_info["fingerprint"] != wstate.get("fact_store_fingerprint"):
            raise wg.WorkspaceError(
                "FACT_STORE_DRIFTED",
                "Fact store changed after prepare-workspace; re-run prepare-workspace and confirm outline.",
            )

        by_id: Dict[str, Dict[str, Any]] = {r["fact_id"]: r for r in fs_info["records"]}
        excluded_ids: Set[str] = {
            fid for fid, dec in fs_info["decisions"].items()
            if isinstance(dec, dict) and dec.get("decision") == "exclude" and not dec.get("stale")
        }

        body_cites = exporter.extract_prose_fact_citations(body_md)
        checklist_cites = exporter.extract_prose_fact_citations(checklist_md)
        handoff_cites = exporter.extract_prose_fact_citations(handoff_md)
        tpl_cites = set(FACT_ID_TOKEN_RE.findall(tpl_text_blob)) if tpl_text_blob else set()
        if docx_tpl_plan is None:
            rendered_docx_cites = set()
        all_cites = body_cites | checklist_cites | handoff_cites | tpl_cites | rendered_docx_cites
        deliverable_cites = body_cites | handoff_cites | tpl_cites | rendered_docx_cites

        if by_id and not body_cites:
            raise wg.WorkspaceError(
                "ZERO_CITATIONS_IN_BODY",
                "In fact_store mode with active facts, body_markdown must cite [F-xxx] IDs for traceability.",
            )
        if by_id and not handoff_cites:
            raise wg.WorkspaceError(
                "ZERO_CITATIONS_IN_HANDOFF",
                "In fact_store mode with active facts, ppt_handoff_markdown must cite [F-xxx] IDs.",
            )
        if by_id and docx_tpl_plan is not None and not rendered_docx_cites:
            raise wg.WorkspaceError(
                "ZERO_CITATIONS_IN_DOCX_TEMPLATE",
                "fact_store 模式下 Word 模板填充成果必须保留 [F-xxx] 依据标注。",
            )

        bad_excluded = sorted(fid for fid in all_cites if fid in excluded_ids)
        if bad_excluded:
            raise wg.WorkspaceError(
                "EXCLUDED_FACT_CITED",
                f"Bundle (body/checklist/handoff) cites excluded fact(s): {', '.join(bad_excluded)}.",
            )

        bad_unknown = sorted(fid for fid in all_cites if fid not in by_id)
        if bad_unknown:
            raise wg.WorkspaceError(
                "UNKNOWN_FACT_CITED",
                f"Bundle (body/checklist/handoff) cites non-existent fact(s): {', '.join(bad_unknown)}.",
            )

        conflict_deliverable_cites = sorted(fid for fid in deliverable_cites if by_id[fid].get("verify_state") == "conflict")
        conflict_checklist_only = sorted(
            fid for fid in checklist_cites
            if by_id[fid].get("verify_state") == "conflict" and fid not in deliverable_cites
        )
        if conflict_deliverable_cites:
            if doc_kind == "final":
                raise wg.WorkspaceError(
                    "CONFLICT_FACT_IN_FINAL",
                    f"Final deliverable (body/handoff/template) cites unresolved conflict fact(s): {', '.join(conflict_deliverable_cites)}. Move disputed details to checklist_markdown or mark doc_kind='draft'.",
                )
            warnings.append(f"Cited conflict fact(s) in working draft: {', '.join(conflict_deliverable_cites)}")
        if conflict_checklist_only:
            warnings.append(
                f"Checklist lists unresolved conflict fact(s) for user awareness: {', '.join(conflict_checklist_only)}"
            )

        needs_confirm_cites = sorted(fid for fid in all_cites if by_id[fid].get("verify_state") == "needs_confirm")
        if needs_confirm_cites:
            warnings.append(
                f"Cited needs_confirm fact(s) (ensure non-assertive/qualified wording): {', '.join(needs_confirm_cites)}"
            )

        for fid in sorted(all_cites):
            rec = by_id[fid]
            cited_excerpts.append({
                "fact_id": fid,
                "subject": rec.get("subject"),
                "fact_type": rec.get("fact_type"),
                "status": rec.get("status"),
                "verify_state": rec.get("verify_state"),
                "claim": rec.get("claim"),
                "metric_detail": rec.get("metric_detail"),
                "quotes": [
                    {"file": s.get("file"), "loc": s.get("loc"), "quote": s.get("quote")}
                    for s in rec.get("sources", [])
                ],
            })

    if docx_tpl_plan is not None:
        docx_mode = "template"
        effective_docx_theme: Optional[str] = None
        effective_theme_source = "template"
        effective_render_version = ""
    else:
        docx_mode = "editorial"
        effective_render_version = exporter.DOCX_RENDER_VERSION
        ws_req_raw = wstate.get("docx_theme_requested")
        ws_req = str(ws_req_raw).strip() if isinstance(ws_req_raw, str) and ws_req_raw.strip() else ""
        ws_res = wstate.get("docx_theme_resolved")
        if ws_req and ws_req != "auto" and payload_req_theme != "auto" and payload_req_theme != ws_req:
            raise wg.WorkspaceError(
                "CONFLICTING_DOCX_THEME",
                f"载荷 docx_theme='{payload_req_theme}' 与 prepare-workspace 绑定的主题 '{ws_req}' 冲突。",
            )
        snap_theme = (
            audit_snapshot.get("docx_theme_resolved")
            if isinstance(audit_snapshot, dict) and audit_snapshot.get("docx_mode") == "editorial"
            else None
        )
        if ws_req and ws_req != "auto" and isinstance(snap_theme, str) and snap_theme and snap_theme != ws_req:
            raise wg.WorkspaceError(
                "CONFLICTING_DOCX_THEME",
                f"审计快照主题 '{snap_theme}' 与工作区显式绑定的主题 '{ws_req}' 冲突。",
            )
        if payload_req_theme != "auto":
            effective_docx_theme = payload_req_theme
            effective_theme_source = "explicit_payload" if ws_req != payload_req_theme else "workspace_explicit"
        elif ws_req and ws_req != "auto":
            if allow_state_backfill and (
                wstate.get("docx_theme_resolved") != ws_req
                or wstate.get("docx_render_version") != effective_render_version
            ):
                wstate["docx_theme_resolved"] = ws_req
                wstate["docx_render_version"] = effective_render_version
                _safe_write_writer_cache(
                    out_dir,
                    WRITER_STATE_REL,
                    json.dumps(wstate, ensure_ascii=False, indent=2),
                    kind="writer_state",
                )
            effective_docx_theme = ws_req
            effective_theme_source = "workspace_explicit"
        else:
            if isinstance(snap_theme, str) and snap_theme in exporter.DOCX_FLAGSHIP_THEMES:
                effective_docx_theme = snap_theme
                effective_theme_source = str(audit_snapshot.get("docx_theme_source") or "workspace_auto")  # type: ignore[union-attr]
            elif isinstance(ws_res, str) and ws_res in exporter.DOCX_FLAGSHIP_THEMES:
                effective_docx_theme = ws_res
                effective_theme_source = "workspace_auto"
            elif allow_state_backfill:
                chosen = ws_req if (ws_req in exporter.DOCX_FLAGSHIP_THEMES) else exporter.pick_random_docx_theme()
                wstate["docx_theme_requested"] = ws_req or "auto"
                wstate["docx_theme_resolved"] = chosen
                wstate["docx_render_version"] = effective_render_version
                _safe_write_writer_cache(
                    out_dir,
                    WRITER_STATE_REL,
                    json.dumps(wstate, ensure_ascii=False, indent=2),
                    kind="writer_state",
                )
                effective_docx_theme = chosen
                effective_theme_source = "workspace_auto"
            else:
                raise wg.WorkspaceError(
                    "BUNDLE_AUDIT_STALE",
                    "当前工作区尚未锁定有效的 Word 主题，请重新运行 'prepare-audit' 后再交付。",
                )

    bundle_digest = _compute_bundle_digest(
        doc_kind,
        provided_outline_digest,
        body_md,
        checklist_md,
        handoff_md,
        docx_template_plan=docx_tpl_plan,
        docx_template_path=resolved_tpl_path,
        docx_template_sha256=resolved_tpl_sha,
        docx_mode=docx_mode,
        docx_theme_resolved=effective_docx_theme,
        docx_render_version=effective_render_version,
    )
    return {
        "doc_kind": doc_kind,
        "body_markdown": body_md,
        "checklist_markdown": checklist_md,
        "ppt_handoff_markdown": handoff_md,
        "docx_template_plan": docx_tpl_plan,
        "docx_template_plan_applied": plan_to_apply,
        "rendered_docx_bytes": rendered_docx_bytes,
        "docx_template_path": resolved_tpl_path,
        "docx_template_sha256": resolved_tpl_sha,
        "docx_mode": docx_mode,
        "docx_theme_resolved": effective_docx_theme,
        "docx_theme_source": effective_theme_source,
        "docx_render_version": effective_render_version,
        "outline_digest": provided_outline_digest,
        "bundle_digest": bundle_digest,
        "wstate": wstate,
        "fs_info": fs_info,
        "warnings": warnings,
        "cited_excerpts": cited_excerpts,
    }


def _read_upstream_dirs_for_state(out_dir: Path) -> List[str]:
    ups: List[str] = []
    st_p = wg.assert_no_symlink_chain(out_dir, WRITER_STATE_REL)
    if st_p.exists():
        try:
            ws = json.loads(wg.read_text_nofollow(out_dir, WRITER_STATE_REL))
            if isinstance(ws, dict) and ws.get("mode") == "fact_store" and ws.get("fact_store_dir"):
                ups.append(str(ws["fact_store_dir"]))
        except Exception:
            pass
    return ups


def _read_upstream_dirs_for_releases(out_dir: Path) -> List[str]:
    ups = _read_upstream_dirs_for_state(out_dir)
    reg_p = wg.assert_no_symlink_chain(out_dir, wg.RELEASES_REGISTRY_REL)
    if reg_p.exists():
        try:
            reg = json.loads(wg.read_text_nofollow(out_dir, wg.RELEASES_REGISTRY_REL))
            for r in reg.get("releases", []):
                if isinstance(r, dict) and r.get("release_root") == wg.WRITER_RELEASE_ROOT and not r.get("revoked"):
                    fs_d = str((r.get("metadata") or {}).get("fact_store_dir", ""))
                    if fs_d and fs_d not in ups:
                        ups.append(fs_d)
        except Exception:
            pass
    return ups


def cmd_prepare_audit(args: argparse.Namespace) -> int:
    out_dir = wg.validate_existing_workspace(Path(args.output).expanduser(), require_verified=True)
    raw_in = sys.stdin.read()
    try:
        payload = json.loads(raw_in)
    except json.JSONDecodeError as exc:
        print(f"[ERROR] Invalid JSON payload on stdin: {exc}", file=sys.stderr)
        return 2
    if not isinstance(payload, dict):
        print("[ERROR] Audit payload must be a JSON object.", file=sys.stderr)
        return 2

    def _run(locked_norms: Set[str], pre_unavail: Dict[str, str]) -> Dict[str, Any]:
        st_p = wg.assert_no_symlink_chain(out_dir, WRITER_STATE_REL)
        if not st_p.exists():
            raise wg.WorkspaceError("INVALID_WORKSPACE", "writer_state.json missing; run prepare-workspace first.")
        wstate_chk = json.loads(wg.read_text_nofollow(out_dir, WRITER_STATE_REL))
        fs_locked = False
        if wstate_chk.get("mode") == "fact_store" and wstate_chk.get("fact_store_dir"):
            fs_str = str(wstate_chk["fact_store_dir"])
            fs_res = Path(fs_str).resolve()
            fs_locked = os.path.normcase(str(fs_res)) in locked_norms
            if not fs_locked:
                raise wg.WorkspaceError(
                    "UPSTREAM_FACT_STORE_UNAVAILABLE",
                    pre_unavail.get(fs_str)
                    or f"Upstream fact store '{fs_str}' was unavailable during canonical lock acquisition; retry after recovery.",
                )
        checked = _validate_writer_bundle_locked(
            out_dir,
            payload,
            already_locked_fs=fs_locked,
            allow_state_backfill=True,
        )
        wstate = checked["wstate"]
        _check_protected_inputs_disjoint(
            out_dir,
            wstate.get("protected_input_files", []),
            [WRITER_AUDIT_REL, wg.MANAGED_REGISTRY_REL],
        )
        audit_snap = {
            "bundle_digest": checked["bundle_digest"],
            "doc_kind": checked["doc_kind"],
            "outline_digest": checked["outline_digest"],
            "fact_store_fingerprint": wstate.get("fact_store_fingerprint", ""),
            "docx_mode": checked["docx_mode"],
            "docx_theme_resolved": checked["docx_theme_resolved"],
            "docx_theme_source": checked["docx_theme_source"],
            "docx_render_version": checked["docx_render_version"],
            "prepared_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        _safe_write_writer_cache(out_dir, WRITER_AUDIT_REL, json.dumps(audit_snap, ensure_ascii=False, indent=2), kind="writer_audit")
        return checked

    checked = _acquire_canonical_locks_and_run(out_dir, lambda: _read_upstream_dirs_for_state(out_dir), _run)
    print(json.dumps({
        "actual_output_dir": str(out_dir),
        "bundle_digest": checked["bundle_digest"],
        "outline_digest": checked["outline_digest"],
        "docx_mode": checked["docx_mode"],
        "docx_theme_resolved": checked["docx_theme_resolved"],
        "docx_render_version": checked["docx_render_version"],
        "warnings": checked["warnings"],
        "cited_excerpts": checked["cited_excerpts"],
        "next_action": "COMPLETE_STEP5_SEMANTIC_AUDIT_THEN_DELIVER",
    }, ensure_ascii=False, indent=2))
    return 0


def cmd_deliver(args: argparse.Namespace) -> int:
    out_dir = wg.validate_existing_workspace(Path(args.output).expanduser(), require_verified=True)
    raw_in = sys.stdin.read()
    try:
        payload = json.loads(raw_in)
    except json.JSONDecodeError as exc:
        print(f"[ERROR] Invalid JSON payload on stdin: {exc}", file=sys.stderr)
        return 2
    if not isinstance(payload, dict):
        print("[ERROR] Delivery payload must be a JSON object.", file=sys.stderr)
        return 2

    provided_bundle_digest = str(payload.get("bundle_digest", "")).strip()
    if not provided_bundle_digest:
        print(
            "[VALIDATION ERROR] BUNDLE_AUDIT_REQUIRED: bundle_digest is required; run 'prepare-audit' after Step 5 assembly and pass its bundle_digest.",
            file=sys.stderr,
        )
        return 2

    def _run(locked_norms: Set[str], pre_unavail: Dict[str, str]) -> Tuple[int, Dict[str, Any]]:
        st_p = wg.assert_no_symlink_chain(out_dir, WRITER_STATE_REL)
        if not st_p.exists():
            raise wg.WorkspaceError("INVALID_WORKSPACE", "writer_state.json missing; run prepare-workspace first.")
        st_reg_del, _ = wg.reconcile_pending_managed_files(out_dir)
        st_ent_del = st_reg_del.get("files", {}).get(WRITER_STATE_REL)
        if (
            not isinstance(st_ent_del, dict)
            or st_ent_del.get("kind") != "writer_state"
            or not wg.is_managed_file_intact(out_dir, WRITER_STATE_REL, st_reg_del)
        ):
            raise wg.WorkspaceError("OVERWRITE_FORBIDDEN", f"Existing '{WRITER_STATE_REL}' is not an intact writer_state managed file.")
        wstate_pre = json.loads(wg.read_text_nofollow(out_dir, WRITER_STATE_REL))
        fs_locked = False
        if wstate_pre.get("mode") == "fact_store" and wstate_pre.get("fact_store_dir"):
            fs_str = str(wstate_pre["fact_store_dir"])
            fs_res = Path(fs_str).resolve()
            fs_locked = os.path.normcase(str(fs_res)) in locked_norms
            if not fs_locked:
                raise wg.WorkspaceError(
                    "UPSTREAM_FACT_STORE_UNAVAILABLE",
                    pre_unavail.get(fs_str)
                    or f"Upstream fact store '{fs_str}' was unavailable during canonical lock acquisition; retry after recovery.",
                )

        _sync_upstream_revocations(out_dir, locked_norms, pre_unavail)
        audit_p = wg.assert_no_symlink_chain(out_dir, WRITER_AUDIT_REL)
        audit_data_pre: Optional[Dict[str, Any]] = None
        if audit_p.exists():
            aud_reg_del, _ = wg.reconcile_pending_managed_files(out_dir)
            aud_ent_del = aud_reg_del.get("files", {}).get(WRITER_AUDIT_REL)
            if (
                not isinstance(aud_ent_del, dict)
                or aud_ent_del.get("kind") != "writer_audit"
                or not wg.is_managed_file_intact(out_dir, WRITER_AUDIT_REL, aud_reg_del)
            ):
                raise wg.WorkspaceError(
                    "OVERWRITE_FORBIDDEN",
                    f"Existing '{WRITER_AUDIT_REL}' is not an intact writer_audit managed file; re-run 'prepare-audit'.",
                )
            loaded_aud = json.loads(wg.read_text_nofollow(out_dir, WRITER_AUDIT_REL))
            if not isinstance(loaded_aud, dict):
                raise wg.WorkspaceError("BUNDLE_AUDIT_STALE", "writer_audit_snapshot.json is invalid; re-run 'prepare-audit'.")
            audit_data_pre = loaded_aud

        checked = _validate_writer_bundle_locked(
            out_dir,
            payload,
            already_locked_fs=fs_locked,
            audit_snapshot=audit_data_pre,
            allow_state_backfill=False,
        )
        if provided_bundle_digest != checked["bundle_digest"]:
            return 2, {
                "error": f"[VALIDATION ERROR] BUNDLE_DRIFTED: Bundle changed since 'prepare-audit' (expected '{checked['bundle_digest']}', got '{provided_bundle_digest}'). Re-run 'prepare-audit' and Step 5 semantic audit."
            }

        if not audit_p.exists() or audit_data_pre is None:
            return 2, {"error": "[VALIDATION ERROR] writer_audit_snapshot.json missing; run 'prepare-audit' first."}
        audit_data = audit_data_pre
        if (
            audit_data.get("bundle_digest") != checked["bundle_digest"]
            or audit_data.get("docx_mode") != checked["docx_mode"]
            or audit_data.get("docx_theme_resolved") != checked["docx_theme_resolved"]
            or audit_data.get("docx_render_version") != checked["docx_render_version"]
        ):
            return 2, {"error": "[VALIDATION ERROR] BUNDLE_AUDIT_STALE: writer_audit_snapshot.json does not match current bundle; re-run 'prepare-audit'."}

        wstate = checked["wstate"]
        doc_kind = checked["doc_kind"]
        body_stem = "年终总结_终稿" if doc_kind == "final" else "年终总结_工作稿"
        body_filename = f"{body_stem}.md"

        req_formats = payload.get("export_formats")
        if req_formats is None:
            req_formats = ["docx"]
        if not isinstance(req_formats, list):
            raise wg.WorkspaceError("INVALID_PAYLOAD", "export_formats must be a list of format names.")
        fmt_set: Set[str] = set()
        for fmt in req_formats:
            fn = str(fmt).strip().lower().lstrip(".")
            if fn and fn != "md":
                if fn not in ALLOWED_EXPORT_FORMATS:
                    raise wg.WorkspaceError("UNSUPPORTED_EXPORT_FORMAT", f"Unsupported export format '{fn}'; allowed: {ALLOWED_EXPORT_FORMATS}")
                fmt_set.add(fn)
        clean_formats: List[str] = [fn for fn in ALLOWED_EXPORT_FORMATS if fn in fmt_set]

        files: Dict[str, Any] = {
            body_filename: (checked["body_markdown"], "utf-8"),
            "待补充数据与核验清单.md": (checked["checklist_markdown"], "utf-8"),
            "ppt_handoff.md": (checked["ppt_handoff_markdown"], "utf-8"),
        }
        tmp_dir = wg.ensure_dir_no_symlink(out_dir, ".cache/tmp", mode=0o700)
        protected_inputs = list(wstate.get("protected_input_files", []))
        if checked.get("docx_template_path") and checked["docx_template_path"] not in protected_inputs:
            protected_inputs.append(checked["docx_template_path"])
        _check_protected_inputs_disjoint(
            out_dir,
            protected_inputs,
            [wg.RELEASES_REGISTRY_REL, ".cache/tmp_releases", ".cache/tmp", f"{wg.WRITER_RELEASE_ROOT}"],
        )

        effective_render_theme = checked["docx_theme_resolved"] or exporter.DEFAULT_DOCX_THEME
        tpl_plan_used: Optional[Dict[str, Any]] = None
        pdf_source_html_sha256 = ""
        for fmt in clean_formats:
            if fmt == "docx":
                if checked.get("rendered_docx_bytes") is not None:
                    tpl_p = Path(checked["docx_template_path"])
                    if wg.sha256_bytes(tpl_p.read_bytes()) != checked["docx_template_sha256"]:
                        raise wg.WorkspaceError("OVERWRITE_FORBIDDEN", "Word template source hash changed unexpectedly.")
                    tpl_plan_used = checked["docx_template_plan_applied"]
                    files[f"{body_stem}.docx"] = checked["rendered_docx_bytes"]
                    files["docx_template_plan.json"] = (json.dumps(tpl_plan_used, ensure_ascii=False, indent=2), "utf-8")
                else:
                    files[f"{body_stem}.docx"] = exporter.render_docx_bytes(
                        checked["body_markdown"], title=body_stem, theme=effective_render_theme
                    )
            elif fmt == "html":
                files[f"{body_stem}.html"] = exporter.render_html_bytes(
                    checked["body_markdown"], title=body_stem, theme=effective_render_theme
                )
            elif fmt == "txt":
                files[f"{body_stem}.txt"] = exporter.render_txt_bytes(checked["body_markdown"])
            elif fmt == "pdf":
                pdf_src_html = exporter.render_html_bytes(
                    checked["body_markdown"], title=body_stem, theme=effective_render_theme
                )
                pdf_source_html_sha256 = wg.sha256_bytes(pdf_src_html)
                reused_pdf_bytes: Optional[bytes] = None
                pdf_name = f"{body_stem}.pdf"
                reg_snap = wg.load_releases_registry(out_dir)
                for prev_r in reversed(reg_snap.get("releases", [])):
                    if (
                        not isinstance(prev_r, dict)
                        or prev_r.get("release_root") != wg.WRITER_RELEASE_ROOT
                        or prev_r.get("revoked")
                        or prev_r.get("status", "published") != "published"
                    ):
                        continue
                    pmeta = prev_r.get("metadata") or {}
                    if (
                        pmeta.get("bundle_digest") == checked["bundle_digest"]
                        and pmeta.get("export_formats") == clean_formats
                        and pmeta.get("docx_theme_resolved") == checked["docx_theme_resolved"]
                        and pmeta.get("docx_render_version") == checked["docx_render_version"]
                        and pmeta.get("pdf_source_html_sha256") == pdf_source_html_sha256
                    ):
                        prev_rel_dir = str(prev_r.get("rel_dir", ""))
                        prev_hashes = prev_r.get("file_hashes") or {}
                        exp_pdf_hash = prev_hashes.get(pdf_name)
                        if prev_rel_dir and exp_pdf_hash:
                            try:
                                cand_bytes = wg.read_bytes_nofollow(out_dir, f"{prev_rel_dir}/{pdf_name}")
                                if wg.sha256_bytes(cand_bytes) == exp_pdf_hash:
                                    reused_pdf_bytes = cand_bytes
                                    break
                            except Exception:
                                pass
                files[pdf_name] = (
                    reused_pdf_bytes
                    if reused_pdf_bytes is not None
                    else exporter.render_pdf_bytes(
                        checked["body_markdown"],
                        title=body_stem,
                        tmp_dir=tmp_dir,
                        theme=effective_render_theme,
                        html_bytes=pdf_src_html,
                    )
                )

        def _recheck_writer_before_publish() -> None:
            wg.check_disjoint_from_sources(out_dir, [Path(s) for s in wstate.get("protected_source_dirs", []) if s])
            if checked.get("docx_template_path"):
                tp = Path(checked["docx_template_path"])
                if wg.sha256_bytes(tp.read_bytes()) != checked["docx_template_sha256"]:
                    raise wg.WorkspaceError("OVERWRITE_FORBIDDEN", "Word template source hash changed unexpectedly.")
            if wstate.get("mode") == "fact_store" and wstate.get("fact_store_dir"):
                cur_fs = _inspect_fact_store_readonly(Path(str(wstate["fact_store_dir"])), already_locked=fs_locked)
                if cur_fs["fingerprint"] != wstate.get("fact_store_fingerprint"):
                    raise wg.WorkspaceError("FACT_STORE_DRIFTED", "Fact store changed before publish; re-run prepare-workspace.")

        cstate = wstate.get("critic_state") or {}
        pub_meta: Dict[str, Any] = {
            "doc_kind": doc_kind,
            "outline_digest": checked["outline_digest"],
            "bundle_digest": checked["bundle_digest"],
            "export_formats": clean_formats,
            "docx_mode": checked["docx_mode"],
            "docx_theme_resolved": checked["docx_theme_resolved"],
            "docx_theme_source": audit_data.get("docx_theme_source", checked["docx_theme_source"]),
            "docx_render_version": checked["docx_render_version"],
            "docx_template_mode": bool(tpl_plan_used is not None),
            "docx_template_path": checked.get("docx_template_path", ""),
            "docx_template_sha256": checked.get("docx_template_sha256", ""),
            "critic_revisions": int(cstate.get("revisions_applied", 0)) if cstate.get("outline_sha256") == checked["outline_digest"] else 0,
            "mode": wstate.get("mode"),
            "fact_store_dir": wstate.get("fact_store_dir", ""),
            "organizer_release_id": wstate.get("organizer_release_id", ""),
            "organizer_snapshot_digest": wstate.get("organizer_snapshot_digest", ""),
            "protected_source_dirs": list(wstate.get("protected_source_dirs", [])),
            "protected_input_files": protected_inputs,
        }
        if pdf_source_html_sha256:
            pub_meta["pdf_source_html_sha256"] = pdf_source_html_sha256
        pub = wg.publish_versioned_release(
            out_dir,
            wg.WRITER_RELEASE_ROOT,
            files,
            metadata=pub_meta,
            pre_publish_check=_recheck_writer_before_publish,
        )
        protected_norm = {os.path.normcase(str(Path(p).resolve())) for p in protected_inputs if p}
        for delivered_p in pub["files"].values():
            if os.path.normcase(str(Path(delivered_p).resolve())) in protected_norm:
                raise wg.WorkspaceError("OVERWRITE_FORBIDDEN", f"Delivery collided with protected input file: {delivered_p}")

        return 0, {"pub": pub, "checked": checked, "doc_kind": doc_kind}

    rc, res_data = _acquire_canonical_locks_and_run(out_dir, lambda: _read_upstream_dirs_for_releases(out_dir), _run)
    if rc != 0:
        print(res_data["error"], file=sys.stderr)
        return rc
    pub = res_data["pub"]
    checked = res_data["checked"]
    print(json.dumps({
        "actual_output_dir": str(out_dir),
        "doc_kind": res_data["doc_kind"],
        "release_id": pub["release_id"],
        "release_dir": pub["release_dir"],
        "version": pub["version"],
        "reused": pub["reused"],
        "files": pub["files"],
        "bundle_digest": checked["bundle_digest"],
        "docx_mode": checked["docx_mode"],
        "docx_theme_resolved": checked["docx_theme_resolved"],
        "docx_render_version": checked["docx_render_version"],
        "warnings": checked["warnings"],
        "deterministic_checks_passed": [
            "工作区与源目录/受保护原稿隔离校验",
            "提纲摘要与三件套(正文+核验清单+ppt_handoff)内容摘要绑定",
            "fact_store 模式下三件套 [F-xxx] 存在性及零排除引用校验",
            "终稿无未决【待补】及无 conflict 定论校验",
        ],
        "manual_semantic_audit_required": [
            "请确认第 5 步已由人工/Agent 对照 prepare-audit 输出的 sources[].quote 完成：数字口径一致、主体未从参与拔高为主导、预计未改写为实绩。"
        ],
        "next_action": "DELIVER_TO_USER",
    }, ensure_ascii=False, indent=2))
    return 0


def cmd_check_status(args: argparse.Namespace) -> int:
    out_dir = wg.validate_existing_workspace(Path(args.output).expanduser(), require_verified=True)

    def _run(locked_norms: Set[str], pre_unavail: Dict[str, str]) -> Dict[str, Any]:
        wg.recover_unfinalized_releases(out_dir)
        revoked_now, unavailable_now, unavailable_ids = _sync_upstream_revocations(out_dir, locked_norms, pre_unavail)
        reg = wg.load_releases_registry(out_dir)
        active = [
            {"version": r.get("version"), "release_dir": str(out_dir / str(r.get("rel_dir", "")))}
            for r in reg.get("releases", [])
            if (
                r.get("release_root") == wg.WRITER_RELEASE_ROOT
                and not r.get("revoked")
                and str(r.get("release_id", "")) not in unavailable_ids
                and r.get("status", "published") == "published"
                and wg._release_files_match_and_intact(out_dir, str(r.get("rel_dir", "")), r.get("file_hashes", {}))
            )
        ]
        return {"revoked_now": revoked_now, "unavailable_now": unavailable_now, "active": active}

    st_res = _acquire_canonical_locks_and_run(out_dir, lambda: _read_upstream_dirs_for_releases(out_dir), _run)
    revoked_now = st_res["revoked_now"]
    unavailable_now = st_res["unavailable_now"]
    active = st_res["active"]
    warnings: List[str] = []
    if revoked_now:
        warnings.append(
            "检测到上游事实库版本已被撤销，以下写作交付已标记失效（旧文件保留未改，请勿继续使用）："
            + ", ".join(r["release_dir"] for r in revoked_now)
        )
    if unavailable_now:
        warnings.append(
            "检测到以下写作交付对应的上游事实库暂时不可用或存在未恢复事务（暂未列入可用列表，恢复后可重检）："
            + ", ".join(r["release_dir"] for r in unavailable_now)
        )
    print(json.dumps({
        "actual_output_dir": str(out_dir),
        "newly_revoked_releases": revoked_now,
        "temporarily_unavailable_releases": unavailable_now,
        "active_writer_releases": active,
        "warning": "；".join(warnings),
    }, ensure_ascii=False, indent=2))
    return 0


def cmd_inspect_status(args: argparse.Namespace) -> int:
    """Strictly zero-write inspection of Writer releases for downstream tools (e.g. wanglaosi-yearend-ppt)."""
    out_dir = wg.validate_existing_workspace(Path(args.output).expanduser(), require_verified=True)
    ro = wg.inspect_releases_readonly(out_dir, wg.WRITER_RELEASE_ROOT)
    active_out: List[Dict[str, Any]] = []
    unavailable_out: List[Dict[str, Any]] = list(ro["unavailable_releases"])

    for r in ro["active_releases"]:
        meta = r.get("metadata") or {}
        rel_dir = r["rel_dir"]
        handoff_p = out_dir / rel_dir / "ppt_handoff.md"
        handoff_sha = wg.sha256_bytes(wg.read_bytes_nofollow(out_dir, f"{rel_dir}/ppt_handoff.md")) if handoff_p.exists() else ""
        upstream_ok = True
        upstream_reason = ""
        if meta.get("mode") == "fact_store" and meta.get("fact_store_dir"):
            fs_path = Path(str(meta["fact_store_dir"]))
            verdict, vcode, _, _ = _evaluate_upstream_fact_store_locked(
                fs_path,
                expected_rel_id=str(meta.get("organizer_release_id", "")),
                expected_snap=str(meta.get("organizer_snapshot_digest", "")) or None,
            )
            if verdict != "ok":
                upstream_ok = False
                upstream_reason = vcode or verdict
        item = {
            "release_id": r["release_id"],
            "version": r["version"],
            "release_dir": r["release_dir"],
            "doc_kind": meta.get("doc_kind", "draft"),
            "handoff_path": str(handoff_p),
            "handoff_sha256": handoff_sha,
            "mode": meta.get("mode", "lightweight"),
            "fact_store_dir": meta.get("fact_store_dir", ""),
            "organizer_release_id": meta.get("organizer_release_id", ""),
            "organizer_snapshot_digest": meta.get("organizer_snapshot_digest", ""),
        }
        if upstream_ok:
            active_out.append(item)
        else:
            item["unavailable_reason"] = f"upstream:{upstream_reason}"
            unavailable_out.append(item)

    print(json.dumps({
        "actual_output_dir": str(out_dir),
        "readonly": True,
        "has_unfinalized": ro["has_unfinalized"],
        "active_writer_releases": active_out,
        "revoked_writer_releases": ro["revoked_releases"],
        "unavailable_writer_releases": unavailable_out,
    }, ensure_ascii=False, indent=2))
    return 0


def cmd_inspect_template(args: argparse.Namespace) -> int:
    """Strictly read-only Word (.docx) template structure & editable-slot scanner (stdout only)."""
    tpl_p = _resolve_template_file(args.template, ".docx", "DOCX_TEMPLATE_NOT_FOUND")
    try:
        spec = docx_tpl.inspect_docx(tpl_p)
    except Exception as exc:
        raise wg.WorkspaceError("DOCX_TEMPLATE_ERROR", f"解析 Word 模板失败: {exc}")
    print(json.dumps(spec, ensure_ascii=False, indent=2))
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="wanglaosi-yearend-writer safety & delivery guard")
    sub = parser.add_subparsers(dest="command", required=True)

    p_prep = sub.add_parser("prepare-workspace", help="Resolve safe output workspace and lock protected inputs")
    p_prep.add_argument("--output", default="", help="Optional output workspace directory")
    p_prep.add_argument("--fact-store", default="", help="Optional Organizer fact-store directory")
    p_prep.add_argument("--sources", nargs="*", default=[], help="Optional read-only source directories")
    p_prep.add_argument("--input-files", nargs="*", default=[], help="User manuscript files that must never be overwritten")
    p_prep.add_argument("--docx-template", default="", help="Optional read-only Word (.docx) template to inspect and clone")
    p_prep.add_argument("--docx-theme", default="auto", help="Optional editorial Word theme ('auto' or one of the 3 built-in flagship themes)")
    p_prep.add_argument("--cwd", default="", help="Optional initial working directory override")
    p_prep.add_argument("--reuse-fact-store", action="store_true", help="Reuse fact-store directory as output workspace")

    p_tpl = sub.add_parser("inspect-template", help="Read-only inspection of a Word (.docx) template slots and sections")
    p_tpl.add_argument("--template", required=True)

    p_out = sub.add_parser("record-outline", help="Record Step 1 outline digest from stdin before drafting")
    p_out.add_argument("--output", required=True)
    p_out.add_argument("--stdin", action="store_true", help="Read outline markdown from stdin")

    p_cri = sub.add_parser("record-critic", help="Track same-model critic review / auto-revision (max 2 rounds)")
    p_cri.add_argument("--output", required=True)
    p_cri.add_argument("--stdin", action="store_true", help="Read critic summary JSON from stdin")

    p_aud = sub.add_parser("prepare-audit", help="Validate 3-file bundle, bind bundle_digest, and emit source quotes for Step 5 audit")
    p_aud.add_argument("--output", required=True)
    p_aud.add_argument("--stdin", action="store_true", help="Read bundle JSON from stdin")

    p_del = sub.add_parser("deliver", help="Verify audit snapshot and atomically publish versioned Writer bundle from stdin JSON")
    p_del.add_argument("--output", required=True)
    p_del.add_argument("--stdin", action="store_true", help="Read delivery JSON bundle from stdin")

    p_chk = sub.add_parser("check-status", help="Sync upstream Organizer revocations onto local Writer releases")
    p_chk.add_argument("--output", required=True)

    p_ins = sub.add_parser("inspect-status", help="Strictly zero-write inspection of active/revoked Writer releases")
    p_ins.add_argument("--output", required=True)
    return parser


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    try:
        if args.command == "prepare-workspace":
            return cmd_prepare_workspace(args)
        if args.command == "record-outline":
            return cmd_record_outline(args)
        if args.command == "record-critic":
            return cmd_record_critic(args)
        if args.command == "prepare-audit":
            return cmd_prepare_audit(args)
        if args.command == "deliver":
            return cmd_deliver(args)
        if args.command == "check-status":
            return cmd_check_status(args)
        if args.command == "inspect-template":
            return cmd_inspect_template(args)
        if args.command == "inspect-status":
            return cmd_inspect_status(args)
    except wg.WorkspaceError as exc:
        print(json.dumps(exc.to_dict(), ensure_ascii=False), file=sys.stderr)
        return 2
    except RuntimeError as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2
    return 1


if __name__ == "__main__":
    sys.exit(main())
