#!/usr/bin/env python3
"""
Workspace isolation, strictly read-only upstream Writer/Organizer verification, OOXML/layout QA gating,
and atomic versioned PPTX delivery guard for wanglaosi-yearend-ppt.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import ppt_builder as builder  # noqa: E402
import ppt_template_engine as ppt_tpl  # noqa: E402
import workspace_guard as wg  # noqa: E402

PPT_STATE_REL = ".cache/ppt_state.json"
PPT_TEMPLATE_INSPECT_REL = ".cache/pptx_template_inspect.json"
FACT_ID_TOKEN_RE = re.compile(r"\b(F-\d{3,})\b")


def _parse_ppt_theme_arg(raw_val: Any, *, field_name: str = "theme") -> str:
    """Validate optional PPT theme selector: omitted or 'auto' -> 'auto', or any theme in builder.THEMES."""
    allowed = tuple(builder.THEMES.keys())
    if raw_val is None:
        raise wg.WorkspaceError(
            "INVALID_PPT_THEME",
            f"{field_name} 不能为 null；请省略、传 'auto'，或指定 {allowed} 之一。",
        )
    if not isinstance(raw_val, str):
        raise wg.WorkspaceError(
            "INVALID_PPT_THEME",
            f"{field_name} 必须是字符串（'auto' 或 {allowed} 之一）。",
        )
    val = raw_val.strip()
    if val == "auto":
        return "auto"
    if val in builder.THEMES:
        return val
    raise wg.WorkspaceError(
        "INVALID_PPT_THEME",
        f"不支持的 PPT 主题 '{val}'；可选: ('auto',) + {allowed}。",
    )
_YEAR_OR_QUARTER_RE = re.compile(
    r"(?:19|20)\d{2}\s*年(?:度)?|(?<![\d.])(?:19|20)\d{2}[-/](?:0?[1-9]|1[0-2])(?:[-/](?:0?[1-9]|[12]\d|3[01]))?(?![\d])|"
    r"(?<![\d.])(?:19|20)\d{2}\.(?:0?[1-9]|1[0-2])\.(?:0?[1-9]|[12]\d|3[01])(?![\d])|"
    r"(?:^|(?<=[\s·•/|—–\-（(]))20[2-3]\d(?=$|[\s·•/|—–\-）)])|(?<![A-Za-z0-9])Q[1-4](?!\d)"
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


def _resolve_pptx_template(raw_path: str) -> Path:
    raw_p = Path(raw_path).expanduser()
    try:
        res_p = raw_p.resolve(strict=True)
    except OSError as exc:
        raise wg.WorkspaceError("PPTX_TEMPLATE_NOT_FOUND", f"PPT 模板文件不存在或不可读: {raw_path} ({exc})")
    if not res_p.is_file() or res_p.suffix.lower() != ".pptx":
        raise wg.WorkspaceError("PPTX_TEMPLATE_NOT_FOUND", f"模板文件须为有效的 .pptx 文件: {res_p}")
    return res_p


def _expand_template_items_for_guard(
    plan: Dict[str, Any],
    tpl_spec: Dict[str, Any],
) -> List[Dict[str, Any]]:
    if isinstance(plan.get("slides"), list):
        return [it if isinstance(it, dict) else {} for it in plan["slides"]]
    g_edits = plan.get("edits") or {}
    g_tables = list(plan.get("table_updates") or [])
    expanded: List[Dict[str, Any]] = []
    for s in tpl_spec.get("slides", []):
        s_tables_ids = {t.get("table_id") for t in (s.get("tables") or []) if t.get("table_id")}
        matched_tables = [
            tu for tu in g_tables
            if isinstance(tu, dict) and (
                tu.get("source_slide") == s["slide_num"]
                or (tu.get("table_id") and tu["table_id"] in s_tables_ids)
            )
        ]
        item: Dict[str, Any] = {
            "source_slide": s["slide_num"],
            "edits": {sl["slot_id"]: g_edits[sl["slot_id"]] for sl in s["slots"] if sl["slot_id"] in g_edits},
        }
        if matched_tables:
            item["table_updates"] = matched_tables
        expanded.append(item)
    return expanded


def _build_template_html_preview_bytes(
    plan: Dict[str, Any],
    tpl_spec: Dict[str, Any],
    title: str,
    rendered_slides: Optional[List[Dict[str, Any]]] = None,
) -> bytes:
    """Adapt template_plan and rendered .pptx slide contents cleanly into builder.build_html_preview_bytes."""
    items = _expand_template_items_for_guard(plan, tpl_spec)
    global_strip_notes = bool(plan.get("strip_notes", False))
    preview_slides: List[Dict[str, Any]] = []
    for idx, it in enumerate(items, 1):
        src_num = int(it["source_slide"])
        r_info = rendered_slides[idx - 1] if rendered_slides and idx - 1 < len(rendered_slides) else None
        is_stripped = global_strip_notes or bool(it.get("strip_notes", False))
        if r_info is not None:
            vals = [str(v).strip() for v in r_info.get("texts", []) if str(v).strip()]
            notes_val = "" if is_stripped else str(r_info.get("notes_text") or it.get("notes") or "")
        else:
            edits = it.get("edits") or {}
            vals = [str(v).strip() for v in edits.values() if str(v).strip()]
            notes_val = "" if is_stripped else str(it.get("notes") or "")
        s_title = vals[0].splitlines()[0][:60] if vals else f"第 {idx} 页（源自模板第 {src_num} 页）"
        bullets = vals[1:7]
        preview_slide: Dict[str, Any] = {
            "layout": "cover" if idx == 1 else "project_cards",
            "kicker": f"模板第 {src_num} 页 → 输出第 {idx} 页",
            "title": s_title,
            "bullets": bullets,
            "notes": notes_val,
            "citations": [str(c) for c in (it.get("citations") or [])],
        }
        t_upds = it.get("table_updates") or []
        if t_upds and isinstance(t_upds[0], dict) and t_upds[0].get("rows"):
            tu0 = t_upds[0]
            rows0 = [[str(c) for c in r] for r in (tu0.get("rows") or [])]
            hdrs0 = [str(h) for h in (tu0.get("headers") or (rows0[0] if rows0 else []))]
            if hdrs0:
                preview_slide["table"] = {"headers": hdrs0, "rows": rows0}
        c_upds = it.get("chart_updates") or []
        if c_upds and isinstance(c_upds[0], dict) and c_upds[0].get("series"):
            s0 = c_upds[0]["series"][0]
            try:
                num_vals = [float(x) for x in s0.get("values", [])]
            except (TypeError, ValueError):
                num_vals = []
            if len(num_vals) >= 2 and len(num_vals) == len(s0.get("categories", [])):
                preview_slide["chart"] = {
                    "title": s0.get("name") or "模板同步图表",
                    "categories": [str(x) for x in s0["categories"]],
                    "values": num_vals,
                    "unit": "",
                }
        preview_slides.append(preview_slide)

    return builder.build_html_preview_bytes({
        "theme": "dashi_research_light",
        "meta": {"title": title},
        "slides": preview_slides,
    })


def _compute_organizer_snapshot_ro(
    meta: Dict[str, Any],
    facts_raw: str,
    decs_raw: str,
    manifest_raw: str,
    wf: Dict[str, Any],
    submap_raw: str,
) -> str:
    meta_id = wg.sha256_str(json.dumps({
        "subject_person": meta.get("subject_person", ""),
        "report_period": meta.get("report_period", ""),
        "source_dirs": meta.get("source_dirs", []),
        "custom_framework": meta.get("custom_framework", []),
    }, ensure_ascii=False, sort_keys=True))
    wf_id = wg.sha256_str(json.dumps({
        "scan_id": wf.get("scan_id", ""),
        "scan_status": wf.get("scan_status", ""),
        "manifest_sha256": wf.get("manifest_sha256", ""),
        "should_pause": bool(wf.get("should_pause", False)),
        "checkpoint_a_cleared": bool(wf.get("checkpoint_a_cleared", False)),
        "pending_release_revocation": wf.get("pending_release_revocation", ""),
    }, ensure_ascii=False, sort_keys=True))
    return wg.sha256_str(
        f"{meta_id}:{wg.sha256_str(facts_raw)}:{wg.sha256_str(decs_raw)}:{wg.sha256_str(manifest_raw)}:{wf_id}:{wg.sha256_str(submap_raw) if submap_raw else ''}"
    )


def _evaluate_fact_store_readonly(
    fs_dir: Path,
    expected_rel_id: str = "",
    expected_snap: str = "",
) -> Tuple[str, str, str, Dict[str, Any]]:
    """
    Strictly read-only verification of upstream Organizer workspace (zero locks, zero writes).
    Returns ('ok'|'revoked'|'unavailable', code, message, fact_details).
    """
    try:
        if not fs_dir.exists():
            return "unavailable", "UPSTREAM_FACT_STORE_UNAVAILABLE", f"Organizer store '{fs_dir}' is unreachable or not mounted.", {}
        fs_res = wg.validate_existing_workspace(fs_dir, check_meta_sources=False, require_verified=True)
    except OSError as exc:
        return "unavailable", "UPSTREAM_IO_UNAVAILABLE", str(exc), {}
    except wg.WorkspaceError as exc:
        if exc.code == "WORKSPACE_NOT_FOUND":
            return "unavailable", "UPSTREAM_FACT_STORE_UNAVAILABLE", str(exc), {}
        return "revoked", "UPSTREAM_FACT_STORE_INVALID", str(exc), {}
    except Exception as exc:
        return "revoked", "UPSTREAM_FACT_STORE_INVALID", str(exc), {}

    txn_p = fs_res / ".store_txn.json"
    if txn_p.exists() or txn_p.is_symlink():
        return "unavailable", "ORGANIZER_TXN_PENDING", f"Organizer store '{fs_res}' has pending .store_txn.json.", {}

    try:
        meta_raw = wg.read_text_nofollow(fs_res, "meta.json")
        facts_raw = wg.read_text_nofollow(fs_res, "facts.jsonl")
        decs_raw = wg.read_text_nofollow(fs_res, "user_decisions.json")
        manifest_raw = wg.read_text_nofollow(fs_res, ".cache/manifest.json")
        wf = wg.load_workflow_state(fs_res)
        sub_p = fs_res / ".cache" / "submission_map.json"
        submap_raw = wg.read_text_nofollow(fs_res, ".cache/submission_map.json") if sub_p.exists() else ""
        org_ro = wg.inspect_releases_readonly(fs_res, wg.ORGANIZER_RELEASE_ROOT)
    except FileNotFoundError as exc:
        return "revoked", "INCOMPLETE_FACT_STORE", f"Upstream artifact missing: {exc}", {}
    except OSError as exc:
        return "unavailable", "UPSTREAM_IO_UNAVAILABLE", f"Transient upstream read error: {exc}", {}

    meta = json.loads(meta_raw)
    if wf.get("scan_status") != "completed":
        return "revoked", "INCOMPLETE_SCAN", f"Fact store '{fs_res}' scan incomplete.", {}
    if wf.get("manifest_sha256") != wg.sha256_str(manifest_raw):
        return "revoked", "MANIFEST_DRIFTED", f"Fact store '{fs_res}' manifest drifted from workflow state.", {}
    if wf.get("should_pause") and not wf.get("checkpoint_a_cleared"):
        return "revoked", "CHECKPOINT_A_UNRESOLVED", f"Fact store '{fs_res}' has unresolved Checkpoint A pause triggers.", {}
    if wf.get("pending_release_revocation"):
        return "revoked", "ORGANIZER_RELEASE_REVOKED", f"Fact store '{fs_res}' has pending release revocation.", {}
    if org_ro["has_unfinalized"]:
        return "unavailable", "ORGANIZER_PUBLISH_IN_PROGRESS", f"Organizer release in '{fs_res}' is mid-publish.", {}

    live_snap = _compute_organizer_snapshot_ro(meta, facts_raw, decs_raw, manifest_raw, wf, submap_raw)
    if expected_snap and live_snap != expected_snap:
        return "revoked", "ORGANIZER_RELEASE_STALE", f"Fact store '{fs_res}' snapshot changed after Writer binding.", {}

    matched_active = [
        r for r in org_ro["active_releases"]
        if (not expected_rel_id or r["release_id"] == expected_rel_id)
    ]
    if not matched_active:
        for r in org_ro.get("unavailable_releases", []):
            if (not expected_rel_id or r.get("release_id") == expected_rel_id) and r.get("unavailable_state") == "io_error":
                return (
                    "unavailable",
                    "ORGANIZER_RELEASE_IO_UNAVAILABLE",
                    f"Organizer release '{expected_rel_id or r.get('release_id', '')}' temporarily unreadable ({r.get('unavailable_reason', '')}).",
                    {},
                )
        return "revoked", "ORGANIZER_RELEASE_REVOKED", f"Bound Organizer release '{expected_rel_id}' is revoked, missing, or corrupt.", {}
    target_org = matched_active[-1]
    if target_org.get("metadata", {}).get("snapshot_digest") != live_snap:
        return "revoked", "ORGANIZER_RELEASE_STALE", f"Organizer release '{target_org['release_id']}' snapshot stale.", {}

    records = [json.loads(ln) for ln in facts_raw.splitlines() if ln.strip()]
    decs_data = json.loads(decs_raw)
    decisions = decs_data.get("decisions", {}) if isinstance(decs_data, dict) else {}
    return "ok", "", "", {"meta": meta, "records": records, "decisions": decisions}


def _check_protected_inputs_disjoint(out_dir: Path, protected_inputs: List[str], target_rels: List[str]) -> None:
    out_res = out_dir.resolve()
    out_id = wg._dir_identity(out_res)
    for p_str in protected_inputs:
        if not p_str:
            continue
        p_res = Path(p_str).expanduser().resolve()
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


def _match_writer_release_selector(writer_res: Path, rel: Dict[str, Any], selector: str) -> bool:
    """Match an explicit --writer-release selector against release_id, vN, 版本_vN, or enclosed handoff path."""
    req = str(selector or "").strip()
    if not req:
        return False
    ver = str(rel.get("version") or "").strip()
    rel_id = str(rel.get("release_id", ""))
    rel_dir = str(rel.get("rel_dir", ""))
    candidates = {rel_id}
    if ver:
        candidates.add(ver)
        m_num = re.search(r"(\d+)$", ver)
        if m_num:
            n_str = m_num.group(1)
            candidates.update({f"v{n_str}", f"V{n_str}", f"版本_v{n_str}", n_str})
    if req in candidates or req.rstrip("/\\") == rel_dir.rstrip("/\\"):
        return True
    try:
        req_p = Path(req).expanduser().resolve()
        rel_abs = (writer_res / rel_dir).resolve()
        handoff_abs = (rel_abs / "ppt_handoff.md").resolve()
        return req_p in (rel_abs, handoff_abs)
    except OSError:
        return False


def _inspect_writer_workspace_readonly(writer_dir: Path, writer_release: str = "") -> Dict[str, Any]:
    """
    Inspect external Writer workspace completely read-only (zero locks, zero cache/temp writes).
    Inherits protected_source_dirs and protected_input_files bound to the selected release and verifies upstream Organizer store.
    """
    ro = wg.inspect_releases_readonly(writer_dir, wg.WRITER_RELEASE_ROOT)
    writer_res = Path(ro["actual_output_dir"])
    if ro["has_unfinalized"]:
        raise wg.WorkspaceError("UPSTREAM_WRITER_UNAVAILABLE", f"Upstream Writer '{writer_res}' has unfinalized publish.")

    req_rel = str(writer_release or "").strip()
    if req_rel:
        for rr in ro["revoked_releases"]:
            if _match_writer_release_selector(writer_res, rr, req_rel):
                raise wg.WorkspaceError(
                    "UPSTREAM_WRITER_REVOKED",
                    f"Specified Writer release '{req_rel}' in '{writer_res}' has been revoked ({rr.get('revoked_reason') or rr.get('release_id')}).",
                )
        matched_active = [ar for ar in ro["active_releases"] if _match_writer_release_selector(writer_res, ar, req_rel)]
        if not matched_active:
            for ur in ro.get("unavailable_releases", []):
                if _match_writer_release_selector(writer_res, ur, req_rel):
                    raise wg.WorkspaceError("UPSTREAM_WRITER_UNAVAILABLE", f"Specified Writer release '{req_rel}' is unavailable: {ur.get('unavailable_reason', '')}")
            raise wg.WorkspaceError(
                "UPSTREAM_WRITER_RELEASE_NOT_FOUND",
                f"Specified Writer release '{req_rel}' not found among active releases in '{writer_res}'.",
            )
        latest = matched_active[-1]
    else:
        if not ro["active_releases"]:
            code = "UPSTREAM_WRITER_REVOKED" if ro["revoked_releases"] else "UPSTREAM_WRITER_NOT_FOUND"
            raise wg.WorkspaceError(code, f"No intact active Writer release found in '{writer_res}'.")
        latest = ro["active_releases"][-1]
    meta = latest.get("metadata") or {}
    rel_dir = latest["rel_dir"]
    handoff_p = writer_res / rel_dir / "ppt_handoff.md"
    if not handoff_p.exists():
        raise wg.WorkspaceError("UPSTREAM_HANDOFF_MISSING", f"ppt_handoff.md missing in {latest['release_dir']}")
    handoff_sha = wg.sha256_bytes(wg.read_bytes_nofollow(writer_res, f"{rel_dir}/ppt_handoff.md"))

    if "protected_source_dirs" not in meta or "protected_input_files" not in meta:
        raise wg.WorkspaceError(
            "LEGACY_WRITER_RELEASE_UNBOUND",
            f"Writer release '{latest['release_id']}' lacks release-bound protection metadata; re-run Writer deliver before generating PPT.",
        )
    protected_sources: List[str] = []
    protected_inputs: List[str] = []
    for s in meta.get("protected_source_dirs", []) or []:
        if s and s not in protected_sources:
            protected_sources.append(str(Path(s).resolve()))
    for ip in meta.get("protected_input_files", []) or []:
        if ip and ip not in protected_inputs:
            protected_inputs.append(str(Path(ip).resolve()))

    fs_dir_str = str(meta.get("fact_store_dir", "")).strip()
    org_rel_id = str(meta.get("organizer_release_id", "")).strip()
    org_snap = str(meta.get("organizer_snapshot_digest", "")).strip()
    if meta.get("mode") == "fact_store" and fs_dir_str:
        verdict, vcode, vmsg, fdetails = _evaluate_fact_store_readonly(Path(fs_dir_str), org_rel_id, org_snap)
        if verdict != "ok":
            err_code = "UPSTREAM_FACT_STORE_REVOKED" if verdict == "revoked" else "UPSTREAM_WRITER_UNAVAILABLE"
            raise wg.WorkspaceError(err_code, f"{vcode}: {vmsg}")
        for s in (fdetails.get("meta") or {}).get("source_dirs", []):
            sr = str(Path(s).resolve())
            if sr not in protected_sources:
                protected_sources.append(sr)

    return {
        "writer_dir": str(writer_res),
        "writer_release_id": latest["release_id"],
        "writer_version": latest["version"],
        "writer_release_dir": latest["release_dir"],
        "doc_kind": meta.get("doc_kind", "draft"),
        "handoff_path": str(handoff_p),
        "handoff_sha256": handoff_sha,
        "mode": meta.get("mode", "lightweight"),
        "fact_store_dir": fs_dir_str,
        "organizer_release_id": org_rel_id,
        "organizer_snapshot_digest": org_snap,
        "source_dirs": protected_sources,
        "protected_input_files": protected_inputs,
    }


def _find_enclosing_writer_workspace(hp: Path) -> Optional[Path]:
    """Return enclosing Writer workspace ancestor if hp resides inside one, else None."""
    try:
        resolved = hp.expanduser().resolve()
    except OSError:
        return None
    for anc in resolved.parents:
        ws_cand = anc / ".cache" / "writer_state.json"
        rel_cand = anc / ".cache" / "releases.json"
        if ws_cand.exists() and not ws_cand.is_symlink():
            return anc
        if (
            rel_cand.exists()
            and not rel_cand.is_symlink()
            and wg.WRITER_RELEASE_ROOT in rel_cand.read_text(encoding="utf-8", errors="ignore")
        ):
            return anc
    return None


def _evaluate_bound_writer_readonly(pstate: Dict[str, Any]) -> Tuple[str, str, Dict[str, Any]]:
    """Return ('ok'|'revoked'|'unavailable', reason, fact_details) completely read-only."""
    if pstate.get("mode") != "writer_release":
        hp_str = str(pstate.get("handoff_path", "")).strip()
        if not hp_str:
            return "unavailable", "standalone_handoff_path_missing", {}
        hp = Path(hp_str)
        if _find_enclosing_writer_workspace(hp) is not None:
            return "revoked", "HANDOFF_UNBOUND_WRITER_WORKSPACE", {}
        if not hp.exists() or not hp.is_file():
            return "unavailable", f"standalone_handoff_missing:{hp_str}", {}
        if wg.sha256_bytes(hp.read_bytes()) != pstate.get("handoff_sha256"):
            return "revoked", "standalone_handoff_modified", {}
        return "ok", "", {}

    w_dir = Path(str(pstate.get("writer_dir", "")))
    expected_rid = str(pstate.get("writer_release_id", ""))
    try:
        ro = wg.inspect_releases_readonly(w_dir, wg.WRITER_RELEASE_ROOT)
    except Exception as exc:
        return "unavailable", f"writer_workspace_unavailable:{exc}", {}

    for r in ro["revoked_releases"]:
        if r["release_id"] == expected_rid:
            return "revoked", f"writer_release_revoked:{r.get('revoked_reason') or expected_rid}", {}
    if ro["has_unfinalized"]:
        return "unavailable", "writer_workspace_unfinalized", {}
    for r in ro["active_releases"]:
        if r["release_id"] == expected_rid:
            meta = r.get("metadata") or {}
            if meta.get("mode") == "fact_store" and meta.get("fact_store_dir"):
                verdict, vcode, vmsg, fdetails = _evaluate_fact_store_readonly(
                    Path(str(meta["fact_store_dir"])),
                    str(meta.get("organizer_release_id", "")),
                    str(meta.get("organizer_snapshot_digest", "")),
                )
                if verdict != "ok":
                    return verdict, f"{vcode}:{vmsg}", {}
                return "ok", "", fdetails
            return "ok", "", {}
    for r in ro.get("unavailable_releases", []):
        if r.get("release_id") == expected_rid and r.get("unavailable_state") == "io_error":
            return "unavailable", f"writer_release_io_unavailable:{r.get('unavailable_reason', '')}", {}
    return "unavailable", f"writer_release_missing_or_corrupt:{expected_rid}", {}


def cmd_prepare_workspace(args: argparse.Namespace) -> int:
    if bool(args.writer_dir) == bool(args.handoff):
        raise wg.WorkspaceError("INVALID_ARGS", "Specify exactly one of --writer-dir or --handoff.")
    if args.reuse_writer and not args.writer_dir:
        raise wg.WorkspaceError("CONFLICTING_WORKSPACE_ARGS", "--reuse-writer requires --writer-dir.")
    if getattr(args, "writer_release", "") and not args.writer_dir:
        raise wg.WorkspaceError("CONFLICTING_WORKSPACE_ARGS", "--writer-release requires --writer-dir.")

    protected_sources = [str(Path(s).expanduser().resolve()) for s in (args.sources or []) if s != ""]
    winfo: Dict[str, Any] = {}
    handoff_file: Optional[Path] = None

    if args.writer_dir:
        wdir = Path(args.writer_dir).expanduser()
        winfo = _inspect_writer_workspace_readonly(wdir, writer_release=getattr(args, "writer_release", ""))
        for sd in winfo["source_dirs"]:
            if sd not in protected_sources:
                protected_sources.append(sd)
        mode = "writer_release"
    else:
        hp = Path(args.handoff).expanduser().resolve()
        if not hp.exists() or not hp.is_file():
            raise wg.WorkspaceError("HANDOFF_NOT_FOUND", f"Handoff file not found: {hp}")
        enc_wr = _find_enclosing_writer_workspace(hp)
        if enc_wr is not None:
            raise wg.WorkspaceError(
                "USE_WRITER_DIR_INSTEAD",
                f"交接稿 '{hp}' 位于写作工作区 '{enc_wr}' 内，请改用 '--writer-dir \"{enc_wr}\" --writer-release \"{hp}\"' 以精确锁定所选版本并保持事实库、draft 门禁与撤销联动。",
            )
        handoff_file = hp
        mode = "standalone_handoff"

    protected_inputs = list(winfo.get("protected_input_files", []))
    pptx_tpl_path: Optional[Path] = None
    pptx_tpl_spec: Optional[Dict[str, Any]] = None
    if getattr(args, "template", "") != "":
        pptx_tpl_path = _resolve_pptx_template(args.template)
        if str(pptx_tpl_path) not in protected_inputs:
            protected_inputs.append(str(pptx_tpl_path))
        try:
            pptx_tpl_spec = ppt_tpl.inspect_pptx(pptx_tpl_path)
        except Exception as exc:
            raise wg.WorkspaceError("PPTX_TEMPLATE_ERROR", f"解析 PPT 模板失败: {exc}")

    req_ppt_theme = _parse_ppt_theme_arg(getattr(args, "theme", "auto"), field_name="--theme")

    prep_targets = [
        ".store.lock",
        PPT_STATE_REL,
        PPT_TEMPLATE_INSPECT_REL,
        wg.RELEASES_REGISTRY_REL,
        wg.MANAGED_REGISTRY_REL,
        ".cache/tmp_releases",
        wg.PPT_RELEASE_ROOT,
    ]

    if args.reuse_writer:
        out_dir = Path(winfo["writer_dir"])
        if args.output != "" and Path(args.output).expanduser().resolve() != out_dir:
            raise wg.WorkspaceError("CONFLICTING_WORKSPACE_ARGS", "--reuse-writer conflicts with a different --output path.")
        wg.check_disjoint_from_sources(out_dir, [Path(s) for s in protected_sources])
        _check_protected_inputs_disjoint(out_dir, protected_inputs, prep_targets)
        res_info = {"actual_output_dir": str(out_dir), "auto_nested_in_parent": False}
    else:
        disjoint_targets = list(protected_sources)
        if winfo:
            disjoint_targets.append(winfo["writer_dir"])
            if winfo.get("fact_store_dir"):
                disjoint_targets.append(winfo["fact_store_dir"])
        if handoff_file is not None:
            disjoint_targets.append(str(handoff_file.parent))
        preview_info = wg.resolve_workspace_dir(
            sources=disjoint_targets,
            output=args.output if args.output != "" else None,
            initial_cwd=args.cwd if args.cwd != "" else None,
            create=False,
        )
        _check_protected_inputs_disjoint(Path(preview_info["actual_output_dir"]), protected_inputs, prep_targets)
        res_info = wg.resolve_workspace_dir(
            sources=disjoint_targets,
            output=args.output if args.output != "" else None,
            initial_cwd=args.cwd if args.cwd != "" else None,
            create=True,
        )
        out_dir = Path(res_info["actual_output_dir"])
        _check_protected_inputs_disjoint(out_dir, protected_inputs, prep_targets)

    with wg.store_lock(out_dir, require_verified=bool(args.reuse_writer)):
        prev_st_p = wg.assert_no_symlink_chain(out_dir, PPT_STATE_REL)
        if prev_st_p.exists():
            try:
                prev_ps = json.loads(wg.read_text_nofollow(out_dir, PPT_STATE_REL))
                if isinstance(prev_ps, dict):
                    for prev_sd in prev_ps.get("protected_source_dirs", []) or []:
                        if isinstance(prev_sd, str) and prev_sd and prev_sd not in protected_sources:
                            protected_sources.append(prev_sd)
                    for prev_in in prev_ps.get("protected_input_files", []) or []:
                        if isinstance(prev_in, str) and prev_in and prev_in not in protected_inputs:
                            protected_inputs.append(prev_in)
                    prev_tpl = str(prev_ps.get("pptx_template_path") or "").strip()
                    if prev_tpl and prev_tpl not in protected_inputs:
                        protected_inputs.append(prev_tpl)
            except Exception:
                pass
        _check_protected_inputs_disjoint(out_dir, protected_inputs, prep_targets)

        wg.ensure_dir_no_symlink(out_dir, ".cache", mode=0o700)
        old_state_txt: Optional[str] = None
        if prev_st_p.exists() and not prev_st_p.is_symlink():
            st_reg, _ = wg.reconcile_pending_managed_files(out_dir)
            st_ent = st_reg.get("files", {}).get(PPT_STATE_REL)
            if (
                not isinstance(st_ent, dict)
                or st_ent.get("kind") != "ppt_state"
                or not wg.is_managed_file_intact(out_dir, PPT_STATE_REL, st_reg)
            ):
                raise wg.WorkspaceError("OVERWRITE_FORBIDDEN", f"Existing '{PPT_STATE_REL}' was modified outside managed state.")
            old_state_txt = wg.read_text_nofollow(out_dir, PPT_STATE_REL)

        insp_p = wg.assert_no_symlink_chain(out_dir, PPT_TEMPLATE_INSPECT_REL)
        old_insp_txt: Optional[str] = None
        if insp_p.exists() and not insp_p.is_symlink():
            old_reg, _ = wg.reconcile_pending_managed_files(out_dir)
            old_ent = old_reg.get("files", {}).get(PPT_TEMPLATE_INSPECT_REL)
            if (
                not isinstance(old_ent, dict)
                or old_ent.get("kind") != "ppt_template_inspect"
                or not wg.is_managed_file_intact(out_dir, PPT_TEMPLATE_INSPECT_REL, old_reg)
            ):
                raise wg.WorkspaceError(
                    "OVERWRITE_FORBIDDEN",
                    f"Existing '{PPT_TEMPLATE_INSPECT_REL}' was modified outside managed state; refusing to overwrite or remove.",
                )
            old_insp_txt = wg.read_text_nofollow(out_dir, PPT_TEMPLATE_INSPECT_REL)
        elif insp_p.exists():
            raise wg.WorkspaceError("SYMLINK_FORBIDDEN", f"Refusing symlink at '{PPT_TEMPLATE_INSPECT_REL}'.")

        resolved_ppt_theme: Optional[str] = None
        if pptx_tpl_path is None:
            if req_ppt_theme == "auto":
                prev_pst_obj: Dict[str, Any] = {}
                if old_state_txt is not None:
                    try:
                        loaded_pp = json.loads(old_state_txt)
                        if isinstance(loaded_pp, dict):
                            prev_pst_obj = loaded_pp
                    except Exception:
                        prev_pst_obj = {}
                prev_preq = str(prev_pst_obj.get("theme_requested") or "").strip()
                prev_pres = prev_pst_obj.get("theme_resolved")
                if (
                    (not prev_preq or prev_preq == "auto")
                    and isinstance(prev_pres, str)
                    and prev_pres in builder.THEMES
                ):
                    resolved_ppt_theme = prev_pres
                else:
                    resolved_ppt_theme = builder.pick_random_flagship_theme()
            else:
                resolved_ppt_theme = req_ppt_theme

        pstate = {
            "suite": wg.SUITE_NAME,
            "mode": mode,
            "writer_dir": winfo.get("writer_dir", ""),
            "writer_release_id": winfo.get("writer_release_id", ""),
            "writer_version": winfo.get("writer_version", ""),
            "doc_kind": winfo.get("doc_kind", "draft"),
            "handoff_path": winfo.get("handoff_path", str(handoff_file or "")),
            "handoff_sha256": winfo.get("handoff_sha256", wg.sha256_bytes(handoff_file.read_bytes()) if handoff_file else ""),
            "fact_store_dir": winfo.get("fact_store_dir", ""),
            "organizer_release_id": winfo.get("organizer_release_id", ""),
            "organizer_snapshot_digest": winfo.get("organizer_snapshot_digest", ""),
            "protected_source_dirs": protected_sources,
            "protected_input_files": protected_inputs,
            "pptx_template_path": str(pptx_tpl_path) if pptx_tpl_path else "",
            "pptx_template_sha256": pptx_tpl_spec["template_sha256"] if pptx_tpl_spec else "",
            "theme_requested": req_ppt_theme,
            "theme_resolved": resolved_ppt_theme,
            "updated_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }

        reg = wg.load_managed_registry(out_dir)
        pre_orphan_keys = {
            (str(o.get("target_rel", "")), str(o.get("tmp_rel", "")), o.get("dev"), o.get("ino"))
            for o in (reg.get("orphaned_temps") or [])
            if isinstance(o, dict)
        }
        pptx_tpl_summary: Optional[Dict[str, Any]] = None
        insp_mutated = False
        state_mutated = False
        try:
            if pptx_tpl_path and pptx_tpl_spec is not None:
                insp_mutated = True
                wg.write_managed_file(
                    out_dir,
                    PPT_TEMPLATE_INSPECT_REL,
                    json.dumps(pptx_tpl_spec, ensure_ascii=False, indent=2),
                    kind="ppt_template_inspect",
                    reg=reg,
                    allow_existing_managed=True,
                )
                pptx_tpl_summary = {
                    "path": str(pptx_tpl_path),
                    "sha256": pptx_tpl_spec["template_sha256"],
                    "slide_count": pptx_tpl_spec["slide_count"],
                    "inspect_path": str(out_dir / PPT_TEMPLATE_INSPECT_REL),
                }
            elif insp_p.exists():
                mreg, _ = wg.reconcile_pending_managed_files(out_dir)
                insp_mutated = True
                if not wg.safe_unlink_managed(out_dir, PPT_TEMPLATE_INSPECT_REL, mreg):
                    raise wg.WorkspaceError(
                        "OVERWRITE_FORBIDDEN",
                        f"Failed verified ownership unlink for '{PPT_TEMPLATE_INSPECT_REL}'.",
                    )
                wg.save_managed_registry(out_dir, mreg)
                reg = wg.load_managed_registry(out_dir)

            state_mutated = True
            wg.write_managed_file(out_dir, PPT_STATE_REL, json.dumps(pstate, ensure_ascii=False, indent=2), kind="ppt_state", reg=reg, allow_existing_managed=True)
        except Exception as orig_exc:
            rollback_errors: List[str] = []
            touched_rels: List[str] = []
            if insp_mutated:
                touched_rels.append(PPT_TEMPLATE_INSPECT_REL)
            if state_mutated:
                touched_rels.append(PPT_STATE_REL)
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
            if state_mutated:
                try:
                    rb_sreg = wg.load_managed_registry(out_dir)
                    if old_state_txt is not None:
                        wg.write_managed_file(out_dir, PPT_STATE_REL, old_state_txt, kind="ppt_state", reg=rb_sreg, allow_existing_managed=True)
                    elif prev_st_p.exists():
                        sreg, _ = wg.reconcile_pending_managed_files(out_dir)
                        if not wg.safe_unlink_managed(out_dir, PPT_STATE_REL, sreg):
                            raise wg.WorkspaceError("OVERWRITE_FORBIDDEN", f"Failed rollback unlink of '{PPT_STATE_REL}'.")
                        wg.save_managed_registry(out_dir, sreg)
                except Exception as rb_exc:
                    rollback_errors.append(f"state:{rb_exc}")
            if insp_mutated:
                try:
                    rb_reg = wg.load_managed_registry(out_dir)
                    if old_insp_txt is not None:
                        wg.write_managed_file(
                            out_dir,
                            PPT_TEMPLATE_INSPECT_REL,
                            old_insp_txt,
                            kind="ppt_template_inspect",
                            reg=rb_reg,
                            allow_existing_managed=True,
                        )
                    elif insp_p.exists():
                        rmreg, _ = wg.reconcile_pending_managed_files(out_dir)
                        if not wg.safe_unlink_managed(out_dir, PPT_TEMPLATE_INSPECT_REL, rmreg):
                            raise wg.WorkspaceError("OVERWRITE_FORBIDDEN", f"Failed rollback unlink of '{PPT_TEMPLATE_INSPECT_REL}'.")
                        wg.save_managed_registry(out_dir, rmreg)
                except Exception as rb_exc:
                    rollback_errors.append(f"inspect:{rb_exc}")
            if rollback_errors:
                raise wg.WorkspaceError(
                    "PREPARE_ROLLBACK_FAILED",
                    f"准备 PPT 工作区失败且状态回滚未完全成功（初始错误: {orig_exc}；回滚失败: {'; '.join(rollback_errors)}）。",
                ) from orig_exc
            raise

    print(json.dumps({
        "actual_output_dir": str(out_dir),
        "mode": mode,
        "writer_release_id": pstate["writer_release_id"],
        "writer_version": pstate["writer_version"],
        "doc_kind": pstate["doc_kind"],
        "handoff_path": pstate["handoff_path"],
        "pptx_template": pptx_tpl_summary,
        "theme_requested": pstate["theme_requested"],
        "theme_resolved": pstate["theme_resolved"],
        "auto_nested_in_parent": bool(res_info.get("auto_nested_in_parent")),
        "next_action": "FILL_TEMPLATE_PLAN_AND_BUILD" if pptx_tpl_summary else "DESIGN_DECK_JSON_AND_BUILD_AND_DELIVER",
    }, ensure_ascii=False, indent=2))
    return 0


def cmd_build_and_deliver(args: argparse.Namespace) -> int:
    out_dir = wg.validate_existing_workspace(Path(args.output).expanduser(), require_verified=True)
    raw_in = sys.stdin.read()
    try:
        deck = json.loads(raw_in)
    except json.JSONDecodeError as exc:
        print(f"[ERROR] Invalid JSON deck payload on stdin: {exc}", file=sys.stderr)
        return 2
    if not isinstance(deck, dict):
        print("[ERROR] Deck payload must be a JSON object.", file=sys.stderr)
        return 2

    with wg.store_lock(out_dir, require_verified=True):
        st_p = wg.assert_no_symlink_chain(out_dir, PPT_STATE_REL)
        if not st_p.exists():
            raise wg.WorkspaceError("INVALID_WORKSPACE", "ppt_state.json missing; run prepare-workspace first.")
        pstate = json.loads(wg.read_text_nofollow(out_dir, PPT_STATE_REL))

        verdict, reason, fdetails = _evaluate_bound_writer_readonly(pstate)
        if verdict == "revoked":
            raise wg.WorkspaceError("UPSTREAM_WRITER_REVOKED", f"Upstream handoff invalidated ({reason}); refresh Writer first.")
        if verdict == "unavailable":
            raise wg.WorkspaceError("UPSTREAM_WRITER_UNAVAILABLE", f"Upstream handoff unavailable ({reason}).")

        req_kind = str((deck.get("meta") or {}).get("doc_kind") or pstate.get("doc_kind") or "draft").strip()
        if req_kind not in ("draft", "final"):
            raise wg.WorkspaceError("INVALID_PAYLOAD", "meta.doc_kind must be 'draft' or 'final'.")
        meta_title = str((deck.get("meta") or {}).get("title") or "")
        if req_kind == "final" and "【待补" in meta_title:
            raise wg.WorkspaceError("UNRESOLVED_PLACEHOLDER_IN_FINAL", "正式终稿 PPT 标题中禁止残留 '【待补' 占位符。")
        if pstate.get("mode") == "writer_release" and req_kind == "final" and pstate.get("doc_kind") == "draft":
            raise wg.WorkspaceError("FINAL_PPT_FROM_DRAFT_FORBIDDEN", "上游写作交付仅是工作稿 (draft)，禁止发布 final 版 PPT。")

        is_tpl_mode = deck.get("template_plan") is not None
        protected_inputs = list(pstate.get("protected_input_files", []))
        tpl_p: Optional[Path] = None
        live_tpl_sha = ""

        if is_tpl_mode:
            tpl_plan = deck.get("template_plan")
            if not isinstance(tpl_plan, dict) or (
                not tpl_plan.get("slides") and not tpl_plan.get("edits") and not tpl_plan.get("table_updates")
            ):
                raise wg.WorkspaceError("INVALID_PAYLOAD", "template_plan 必须是非空的 JSON 对象，且包含 slides、edits 或 table_updates。")
            raw_tpl = str(deck.get("template") or "").strip()
            bound_tpl = str(pstate.get("pptx_template_path") or "").strip()
            bound_sha = str(pstate.get("pptx_template_sha256") or "").strip()
            chosen_tpl = raw_tpl or bound_tpl
            if not chosen_tpl:
                raise wg.WorkspaceError("PPTX_TEMPLATE_REQUIRED", "使用 template_plan 时须先通过 --template 绑定或传入模板路径。")
            tpl_p = _resolve_pptx_template(chosen_tpl)
            if bound_tpl and tpl_p != Path(bound_tpl).resolve():
                raise wg.WorkspaceError(
                    "PPTX_TEMPLATE_MISMATCH",
                    f"模板路径与 prepare-workspace 绑定不一致（已绑定 '{bound_tpl}'，传入 '{tpl_p}'）。",
                )
            tpl_bytes = tpl_p.read_bytes()
            live_tpl_sha = wg.sha256_bytes(tpl_bytes)
            if bound_sha and live_tpl_sha != bound_sha:
                raise wg.WorkspaceError("PPTX_TEMPLATE_MISMATCH", "PPT 模板原文件在 prepare-workspace 后发生变化。")
            plan_exp_sha = str(tpl_plan.get("expected_template_sha256") or "").strip()
            if plan_exp_sha and plan_exp_sha != live_tpl_sha:
                raise wg.WorkspaceError("PPTX_TEMPLATE_MISMATCH", "template_plan.expected_template_sha256 与模板哈希不符。")
            if str(tpl_p) not in protected_inputs:
                protected_inputs.append(str(tpl_p))

            _check_protected_inputs_disjoint(
                out_dir,
                protected_inputs,
                [wg.RELEASES_REGISTRY_REL, ".cache/tmp_releases", wg.PPT_RELEASE_ROOT],
            )
            plan_to_apply = dict(tpl_plan)
            plan_to_apply["expected_template_sha256"] = live_tpl_sha
            try:
                tpl_spec = ppt_tpl.inspect_pptx_bytes(tpl_bytes, tpl_p)
                pptx_bytes, apply_res = ppt_tpl.apply_pptx_plan_raw(tpl_bytes, tpl_p, plan_to_apply)
                rendered_slides = ppt_tpl.extract_pptx_slide_texts(pptx_bytes)
            except Exception as exc:
                raise wg.WorkspaceError("PPTX_TEMPLATE_ERROR", f"套用 PPT 模板失败: {exc}")

            expanded_slides = _expand_template_items_for_guard(plan_to_apply, tpl_spec)
            if len(expanded_slides) != len(rendered_slides):
                raise wg.WorkspaceError("PPTX_TEMPLATE_ERROR", "渲染后 PPT 页数与模板规划不一致。")

            global_strip = bool(plan_to_apply.get("strip_notes", False))
            kept_plan_slides: List[Dict[str, Any]] = []
            for p_it in expanded_slides:
                if global_strip or bool(p_it.get("strip_notes", False)):
                    p_copy = dict(p_it)
                    p_copy.pop("notes", None)
                    kept_plan_slides.append(p_copy)
                else:
                    kept_plan_slides.append(p_it)
            plan_for_scan = dict(plan_to_apply)
            if "slides" in plan_for_scan:
                plan_for_scan["slides"] = kept_plan_slides
            all_tpl_strings = "\n".join(_iter_json_strings(plan_for_scan))
            master_layout_text = "\n".join(ppt_tpl.extract_pptx_master_layout_texts(pptx_bytes))
            all_rendered_text = "\n".join(
                "\n".join(rs["texts"] + rs["chart_texts"] + ([rs["notes_text"]] if rs["notes_text"] else []))
                for rs in rendered_slides
            )
            if req_kind == "final" and ("【待补" in all_tpl_strings or "【待补" in all_rendered_text or "【待补" in master_layout_text):
                raise wg.WorkspaceError("UNRESOLVED_PLACEHOLDER_IN_FINAL", "正式终稿 PPT 模板成品、母版或方案中禁止残留 '【待补' 占位符。")

            if pstate.get("fact_store_dir"):
                records = fdetails.get("records") or []
                decisions = fdetails.get("decisions") or {}
                by_id = {r.get("fact_id"): r for r in records if isinstance(r, dict) and r.get("fact_id")}
                active_ids = set(by_id.keys())
                excluded_ids = {
                    fid for fid, dec in decisions.items()
                    if isinstance(dec, dict) and dec.get("decision") == "exclude" and not dec.get("stale")
                }
                rendered_cites_global = set(FACT_ID_TOKEN_RE.findall(all_rendered_text))
                plan_cites_global = set(FACT_ID_TOKEN_RE.findall(all_tpl_strings))
                title_cites = set(FACT_ID_TOKEN_RE.findall(meta_title))
                master_cites = set(FACT_ID_TOKEN_RE.findall(master_layout_text))
                cites = rendered_cites_global | plan_cites_global | title_cites | master_cites
                if active_ids and not rendered_cites_global:
                    raise wg.WorkspaceError("ZERO_CITATIONS_IN_PPT", "fact_store 模式下模板幻灯片成品（正文或演讲者备注）中必须保留 [F-xxx] 依据标注。")
                bad_excl = sorted(cid for cid in cites if cid in excluded_ids)
                if bad_excl:
                    raise wg.WorkspaceError("EXCLUDED_FACT_CITED", f"PPT 模板成品或方案引用了已排除事实: {', '.join(bad_excl)}")
                bad_unk = sorted(cid for cid in cites if cid not in active_ids)
                if bad_unk:
                    raise wg.WorkspaceError("UNKNOWN_FACT_CITED", f"PPT 模板成品或方案引用了不存在的事实编号: {', '.join(bad_unk)}")
                if req_kind == "final":
                    conflict_cites = sorted(cid for cid in cites if by_id[cid].get("verify_state") == "conflict")
                    if conflict_cites:
                        raise wg.WorkspaceError("CONFLICT_FACT_IN_FINAL", f"正式终稿 PPT 引用了未解决冲突事实: {', '.join(conflict_cites)}")

                if active_ids:
                    for idx, (k_item, r_slide) in enumerate(zip(kept_plan_slides, rendered_slides), 1):
                        r_txt = "\n".join(r_slide["texts"] + r_slide["chart_texts"] + ([r_slide["notes_text"]] if r_slide["notes_text"] else []))
                        slide_cites = set(FACT_ID_TOKEN_RE.findall(r_txt))
                        declared_slide_cites = set(FACT_ID_TOKEN_RE.findall(json.dumps(k_item, ensure_ascii=False)))
                        missing_in_pptx = sorted(declared_slide_cites - slide_cites)
                        if missing_in_pptx:
                            raise wg.WorkspaceError(
                                "UNCITED_SLIDE_IN_PPT",
                                f"fact_store 模式下模板第 {idx} 页生成后的 PPT 成品遗失了声明的依据标注: {', '.join(missing_in_pptx)}。",
                            )
                        stripped_txt = _YEAR_OR_QUARTER_RE.sub("", r_txt)
                        needs_cite = (
                            bool(r_slide["has_chart"])
                            or bool(k_item.get("chart_updates"))
                            or bool(k_item.get("table_updates"))
                            or bool(re.search(r"\d", stripped_txt))
                        )
                        if needs_cite and not slide_cites:
                            raise wg.WorkspaceError(
                                "UNCITED_SLIDE_IN_PPT",
                                f"fact_store 模式下模板第 {idx} 页包含数据、表格或图表，但生成后的 PPT 中缺少 [F-xxx] 依据标注。",
                            )

            files: Dict[str, Any] = {
                "年终述职汇报.pptx": pptx_bytes,
                "template_plan.json": (json.dumps(plan_for_scan, ensure_ascii=False, indent=2), "utf-8"),
            }
            if not args.no_html:
                p_title = meta_title or "年终述职汇报（模板套用）"
                files["述职演示_演讲者预览.html"] = _build_template_html_preview_bytes(
                    plan_for_scan, tpl_spec, title=p_title, rendered_slides=rendered_slides
                )

            qa = {"warnings": []}
            rel_meta = {
                "mode": pstate.get("mode", "writer_release"),
                "template_mode": True,
                "pptx_template_path": str(tpl_p),
                "pptx_template_sha256": live_tpl_sha,
                "slide_count": apply_res["slide_count"],
                "doc_kind": req_kind,
                "writer_dir": pstate.get("writer_dir", ""),
                "writer_release_id": pstate.get("writer_release_id", ""),
                "handoff_path": pstate.get("handoff_path", ""),
                "handoff_sha256": pstate.get("handoff_sha256", ""),
                "fact_store_dir": pstate.get("fact_store_dir", ""),
                "organizer_release_id": pstate.get("organizer_release_id", ""),
                "organizer_snapshot_digest": pstate.get("organizer_snapshot_digest", ""),
                "protected_input_files": protected_inputs,
            }
        else:
            deck_req_theme = _parse_ppt_theme_arg(deck["theme"], field_name="deck.theme") if "theme" in deck else "auto"
            ws_req_raw = pstate.get("theme_requested")
            ws_req = str(ws_req_raw).strip() if isinstance(ws_req_raw, str) and ws_req_raw.strip() else ""
            ws_res = pstate.get("theme_resolved")
            if ws_req and ws_req != "auto" and deck_req_theme != "auto" and deck_req_theme != ws_req:
                raise wg.WorkspaceError(
                    "CONFLICTING_PPT_THEME",
                    f"载荷 deck.theme='{deck_req_theme}' 与 prepare-workspace 绑定的主题 '{ws_req}' 冲突。",
                )
            if deck_req_theme != "auto":
                resolved_theme = deck_req_theme
                theme_source = "explicit_payload" if ws_req != deck_req_theme else "workspace_explicit"
            elif isinstance(ws_res, str) and ws_res in builder.THEMES:
                resolved_theme = ws_res
                theme_source = "workspace_auto" if (not ws_req or ws_req == "auto") else "workspace_explicit"
            elif "theme_requested" not in pstate:
                chosen = builder.pick_random_flagship_theme()
                pstate["theme_requested"] = "auto"
                pstate["theme_resolved"] = chosen
                reg_upd = wg.load_managed_registry(out_dir)
                wg.write_managed_file(
                    out_dir,
                    PPT_STATE_REL,
                    json.dumps(pstate, ensure_ascii=False, indent=2),
                    kind="ppt_state",
                    reg=reg_upd,
                    allow_existing_managed=True,
                )
                resolved_theme = chosen
                theme_source = "workspace_auto"
            else:
                # Workspace bound a template earlier, now building a deck without template_plan
                chosen = ws_req if (ws_req in builder.THEMES) else builder.pick_random_flagship_theme()
                pstate["theme_resolved"] = chosen
                reg_upd = wg.load_managed_registry(out_dir)
                wg.write_managed_file(
                    out_dir,
                    PPT_STATE_REL,
                    json.dumps(pstate, ensure_ascii=False, indent=2),
                    kind="ppt_state",
                    reg=reg_upd,
                    allow_existing_managed=True,
                )
                resolved_theme = chosen
                theme_source = "workspace_auto" if (not ws_req or ws_req == "auto") else "workspace_explicit"

            norm_deck = dict(deck)
            norm_deck["theme"] = resolved_theme

            qa = builder.validate_deck(norm_deck)
            if not qa["ok"]:
                raise wg.WorkspaceError("PPT_QA_FAILED", "PPT 版式或数据质检未通过: " + "; ".join(qa["errors"]))

            slides = norm_deck.get("slides") or []
            slides_txt = json.dumps(slides, ensure_ascii=False)
            if req_kind == "final" and ("【待补" in slides_txt or "【待补" in meta_title):
                raise wg.WorkspaceError("UNRESOLVED_PLACEHOLDER_IN_FINAL", "正式终稿 PPT 页面或标题中禁止残留 '【待补' 占位符。")

            if pstate.get("fact_store_dir"):
                slide_cites_global = set(FACT_ID_TOKEN_RE.findall(slides_txt))
                title_cites = set(FACT_ID_TOKEN_RE.findall(meta_title))
                cites = slide_cites_global | title_cites
                records = fdetails.get("records") or []
                decisions = fdetails.get("decisions") or {}
                by_id = {r.get("fact_id"): r for r in records if isinstance(r, dict) and r.get("fact_id")}
                active_ids = set(by_id.keys())
                excluded_ids = {
                    fid for fid, dec in decisions.items()
                    if isinstance(dec, dict) and dec.get("decision") == "exclude" and not dec.get("stale")
                }
                if active_ids and not slide_cites_global:
                    raise wg.WorkspaceError("ZERO_CITATIONS_IN_PPT", "fact_store 模式下幻灯片页面必须保留 [F-xxx] 依据标注。")
                bad_excl = sorted(cid for cid in cites if cid in excluded_ids)
                if bad_excl:
                    raise wg.WorkspaceError("EXCLUDED_FACT_CITED", f"PPT 页面引用了已排除事实: {', '.join(bad_excl)}")
                bad_unk = sorted(cid for cid in cites if cid not in active_ids)
                if bad_unk:
                    raise wg.WorkspaceError("UNKNOWN_FACT_CITED", f"PPT 页面引用了不存在的事实编号: {', '.join(bad_unk)}")
                if req_kind == "final":
                    conflict_cites = sorted(cid for cid in cites if by_id[cid].get("verify_state") == "conflict")
                    if conflict_cites:
                        raise wg.WorkspaceError("CONFLICT_FACT_IN_FINAL", f"正式终稿 PPT 引用了未解决冲突事实: {', '.join(conflict_cites)}")
                if active_ids:
                    data_layouts = {
                        "overview_kpi", "project_cards", "data_chart", "comparison_table",
                        "split_focus", "timeline_steps", "quadrant_grid", "ledger_list",
                    }
                    for idx, slide in enumerate(slides, 1):
                        if not isinstance(slide, dict):
                            continue
                        slide_cites = set(FACT_ID_TOKEN_RE.findall(json.dumps(slide, ensure_ascii=False)))
                        layout = str(slide.get("layout", ""))
                        if layout in data_layouts:
                            needs_cite = True
                        else:
                            text_chunks: List[str] = []
                            for k in (
                                "title", "quote", "section_num", "kicker", "subtitle", "bullets", "reflections",
                                "plans", "left_block", "right_block", "left_panel", "items",
                                "steps", "quadrants", "takeaway", "highlight_stat",
                            ):
                                val = slide.get(k)
                                if val:
                                    text_chunks.append(json.dumps(val, ensure_ascii=False) if not isinstance(val, str) else val)
                            joined_txt = _YEAR_OR_QUARTER_RE.sub("", " ".join(text_chunks))
                            needs_cite = bool(re.search(r"\d", joined_txt))
                        if needs_cite and not slide_cites:
                            raise wg.WorkspaceError(
                                "UNCITED_SLIDE_IN_PPT",
                                f"fact_store 模式下第 {idx} 页（{layout}）包含事实或指标，但缺少 [F-xxx] 依据标注。",
                            )

            _check_protected_inputs_disjoint(
                out_dir,
                protected_inputs,
                [wg.RELEASES_REGISTRY_REL, ".cache/tmp_releases", wg.PPT_RELEASE_ROOT],
            )

            pptx_bytes = builder.build_pptx_bytes(norm_deck)
            if pstate.get("fact_store_dir") and active_ids:
                rendered_def = ppt_tpl.extract_pptx_slide_texts(pptx_bytes)
                r_txts = [
                    "\n".join(rs["texts"] + rs["chart_texts"] + ([rs["notes_text"]] if rs["notes_text"] else []))
                    for rs in rendered_def
                ]
                if not set(FACT_ID_TOKEN_RE.findall("\n".join(r_txts))):
                    raise wg.WorkspaceError("ZERO_CITATIONS_IN_PPT", "fact_store 模式下生成的 PPT 成品中必须保留 [F-xxx] 依据标注。")
                for idx, (slide, r_txt) in enumerate(zip(slides, r_txts), 1):
                    if not isinstance(slide, dict):
                        continue
                    declared_cites = set(FACT_ID_TOKEN_RE.findall(json.dumps(slide, ensure_ascii=False)))
                    rendered_slide_cites = set(FACT_ID_TOKEN_RE.findall(r_txt))
                    missing_in_pptx = sorted(declared_cites - rendered_slide_cites)
                    if missing_in_pptx:
                        raise wg.WorkspaceError(
                            "UNCITED_SLIDE_IN_PPT",
                            f"fact_store 模式下第 {idx} 页生成后的 PPT 成品遗失了依据标注: {', '.join(missing_in_pptx)}。",
                        )
            files = {
                "年终述职汇报.pptx": pptx_bytes,
                "deck.json": (json.dumps(norm_deck, ensure_ascii=False, indent=2, sort_keys=True), "utf-8"),
            }
            if not args.no_html:
                files["述职演示_演讲者预览.html"] = builder.build_html_preview_bytes(norm_deck)

            rel_meta = {
                "mode": pstate.get("mode", "writer_release"),
                "template_mode": False,
                "theme": resolved_theme,
                "theme_source": theme_source,
                "slide_count": len(norm_deck["slides"]),
                "doc_kind": req_kind,
                "writer_dir": pstate.get("writer_dir", ""),
                "writer_release_id": pstate.get("writer_release_id", ""),
                "handoff_path": pstate.get("handoff_path", ""),
                "handoff_sha256": pstate.get("handoff_sha256", ""),
                "fact_store_dir": pstate.get("fact_store_dir", ""),
                "organizer_release_id": pstate.get("organizer_release_id", ""),
                "organizer_snapshot_digest": pstate.get("organizer_snapshot_digest", ""),
            }

        def _recheck_before_publish() -> None:
            verdict2, reason2, _ = _evaluate_bound_writer_readonly(pstate)
            if verdict2 == "revoked":
                raise wg.WorkspaceError("UPSTREAM_WRITER_REVOKED", f"Upstream handoff invalidated during build ({reason2}); refresh Writer first.")
            if verdict2 == "unavailable":
                raise wg.WorkspaceError("UPSTREAM_WRITER_UNAVAILABLE", f"Upstream handoff unavailable during build ({reason2}).")
            if tpl_p is not None and wg.sha256_bytes(tpl_p.read_bytes()) != live_tpl_sha:
                raise wg.WorkspaceError("OVERWRITE_FORBIDDEN", "PPT template source hash changed unexpectedly.")

        _recheck_before_publish()
        pub = wg.publish_versioned_release(
            out_dir,
            wg.PPT_RELEASE_ROOT,
            files,
            metadata=rel_meta,
            pre_publish_check=_recheck_before_publish,
        )
        protected_norm = {os.path.normcase(str(Path(p).resolve())) for p in protected_inputs if p}
        for delivered_p in pub["files"].values():
            if os.path.normcase(str(Path(delivered_p).resolve())) in protected_norm:
                raise wg.WorkspaceError("OVERWRITE_FORBIDDEN", f"PPT delivery collided with protected input file: {delivered_p}")

    print(json.dumps({
        "actual_output_dir": str(out_dir),
        "release_id": pub["release_id"],
        "release_dir": pub["release_dir"],
        "version": pub["version"],
        "reused": pub["reused"],
        "theme": rel_meta.get("theme"),
        "files": pub["files"],
        "qa_warnings": qa["warnings"],
        "next_action": "DELIVER_PPT_TO_USER",
    }, ensure_ascii=False, indent=2))
    return 0


def cmd_check_status(args: argparse.Namespace) -> int:
    out_dir = wg.validate_existing_workspace(Path(args.output).expanduser(), require_verified=True)
    with wg.store_lock(out_dir, require_verified=True):
        wg.recover_unfinalized_releases(out_dir)
        reg = wg.load_releases_registry(out_dir)
        changed = False
        revoked_now: List[Dict[str, Any]] = []
        unavailable_now: List[Dict[str, Any]] = []
        active: List[Dict[str, Any]] = []

        for r in reg.get("releases", []):
            if not isinstance(r, dict) or r.get("release_root") != wg.PPT_RELEASE_ROOT or r.get("revoked"):
                continue
            if r.get("status", "published") != "published":
                continue
            rmeta = r.get("metadata") or {}
            fake_state = {
                "mode": rmeta.get("mode") or ("writer_release" if rmeta.get("writer_dir") else "standalone_handoff"),
                "writer_dir": rmeta.get("writer_dir", ""),
                "writer_release_id": rmeta.get("writer_release_id", ""),
                "handoff_path": rmeta.get("handoff_path", ""),
                "handoff_sha256": rmeta.get("handoff_sha256", ""),
            }
            verdict, reason, _ = _evaluate_bound_writer_readonly(fake_state)
            if verdict == "revoked":
                r["revoked"] = True
                r["revoked_reason"] = reason
                r["revoked_at"] = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                changed = True
                revoked_now.append({"release_id": r.get("release_id", ""), "release_dir": str(out_dir / str(r.get("rel_dir", ""))), "reason": reason})
            elif verdict == "unavailable":
                unavailable_now.append({"release_id": r.get("release_id", ""), "release_dir": str(out_dir / str(r.get("rel_dir", ""))), "reason": reason})
            else:
                active.append({"version": r.get("version"), "release_dir": str(out_dir / str(r.get("rel_dir", "")))})
        if changed:
            wg.save_releases_registry(out_dir, reg)

    print(json.dumps({
        "actual_output_dir": str(out_dir),
        "newly_revoked_ppt_releases": revoked_now,
        "temporarily_unavailable_ppt_releases": unavailable_now,
        "active_ppt_releases": active,
    }, ensure_ascii=False, indent=2))
    return 0


def cmd_inspect_template(args: argparse.Namespace) -> int:
    """Strictly read-only PowerPoint (.pptx) template structure & editable-slot scanner (stdout only)."""
    tpl_p = _resolve_pptx_template(args.template)
    try:
        spec = ppt_tpl.inspect_pptx(tpl_p)
    except Exception as exc:
        raise wg.WorkspaceError("PPTX_TEMPLATE_ERROR", f"解析 PPT 模板失败: {exc}")
    print(json.dumps(spec, ensure_ascii=False, indent=2))
    return 0


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="wanglaosi-yearend-ppt isolation & delivery guard")
    sub = p.add_subparsers(dest="command", required=True)

    p_prep = sub.add_parser("prepare-workspace", help="Bind read-only Writer release/handoff and resolve PPT output workspace")
    p_prep.add_argument("--writer-dir", default="", help="Writer workspace directory to inspect read-only")
    p_prep.add_argument("--writer-release", default="", help="Optional specific Writer release_id, vN, or ppt_handoff.md path inside --writer-dir")
    p_prep.add_argument("--handoff", default="", help="Standalone ppt_handoff.md path")
    p_prep.add_argument("--template", default="", help="Optional read-only .pptx template to inspect and clone")
    p_prep.add_argument("--theme", default="auto", help="Optional built-in PPT theme ('auto' to pick randomly from the 3 flagship themes, or one of 6 themes)")
    p_prep.add_argument("--output", default="", help="Optional output workspace directory")
    p_prep.add_argument("--cwd", default="", help="Optional initial working directory override")
    p_prep.add_argument("--sources", nargs="*", default=[], help="Optional extra protected source dirs")
    p_prep.add_argument("--reuse-writer", action="store_true", help="Publish PPT交付 inside Writer workspace")

    p_tpl = sub.add_parser("inspect-template", help="Read-only inspection of a PowerPoint (.pptx) template")
    p_tpl.add_argument("--template", required=True)

    p_build = sub.add_parser("build-and-deliver", help="QA deck.json or template_plan, build native .pptx + HTML preview, publish PPT交付/版本_vN")
    p_build.add_argument("--output", required=True)
    p_build.add_argument("--stdin", action="store_true")
    p_build.add_argument("--no-html", action="store_true", help="Only deliver .pptx and plan JSON")

    p_chk = sub.add_parser("check-status", help="Sync upstream Writer/Organizer revocations onto PPT releases")
    p_chk.add_argument("--output", required=True)
    return p


def main() -> int:
    args = build_parser().parse_args()
    try:
        if args.command == "prepare-workspace":
            return cmd_prepare_workspace(args)
        if args.command == "inspect-template":
            return cmd_inspect_template(args)
        if args.command == "build-and-deliver":
            return cmd_build_and_deliver(args)
        if args.command == "check-status":
            return cmd_check_status(args)
    except wg.WorkspaceError as exc:
        print(json.dumps(exc.to_dict(), ensure_ascii=False), file=sys.stderr)
        return 2
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2
    return 1


if __name__ == "__main__":
    sys.exit(main())
