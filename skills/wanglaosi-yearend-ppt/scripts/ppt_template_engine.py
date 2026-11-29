#!/usr/bin/env python3
"""
Pure-Python PowerPoint (.pptx) template recognizer and applier.
Zero third-party dependencies. Never modifies the source template file.

Capabilities:
  - inspect: reads ppt/presentation.xml slide order, traverses p:spTree recursively
    into arbitrary-depth p:grpSp groups, extracts editable a:r/a:t text slots
    (skipping a:fld slide-number fields), inspects a:tbl tables and c:chart data.
  - apply: clones original .pptx ZIP atomically via temp file, supports selecting,
    reordering, or cloning sample slides OR editing all slides in place, preserves all
    Expat XML namespaces & mc:Choice, retains selected notesSlides by default (with opt-out),
    remaps internal slide jump links, clones/updates c:chart XML + formulas + embedded .xlsx
    in sync, applies CJK-aware font scaling + valid a:normAutofit, updates docProps/app.xml,
    prunes unreachable sample charts/xlsx, and validates every XML & rel target before replace.
"""

from __future__ import annotations

import argparse
import hashlib
import io
import json
import os
import posixpath
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import ooxml_common as ox  # noqa: E402


SLIDE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
SLIDE_CT = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
NOTES_CT = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"
CHART_CT = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"

_PROOF_NOISE_ATTRS = {"lang", "altLang", "dirty", "err", "smtClean", "noProof", "kumimoji"}


def _norm_arpr_key(r_el: ET.Element) -> str:
    for _, ch in ox.iter_element_children(r_el):
        if ox.local_name(ch.tag) == "rPr":
            attrs = sorted(
                (k, v) for k, v in ch.attrib.items()
                if ox.local_name(k) not in _PROOF_NOISE_ATTRS
            )
            kids = sorted(
                (ox.local_name(s.tag), tuple(sorted(s.attrib.items())))
                for _, s in ox.iter_element_children(ch)
                if ox.local_name(s.tag) not in ("lang",)
            )
            return f"{attrs}|{kids}"
    return ""


def _arpr_summary(r_el: ET.Element) -> Dict[str, Any]:
    out: Dict[str, Any] = {}
    for _, ch in ox.iter_element_children(r_el):
        if ox.local_name(ch.tag) == "rPr":
            if "sz" in ch.attrib:
                try:
                    out["sz_pt"] = round(int(ch.attrib["sz"]) / 100.0, 1)
                except ValueError:
                    pass
            if ch.attrib.get("b") in ("1", "true"):
                out["bold"] = True
            for _, sub in ox.iter_element_children(ch):
                ln = ox.local_name(sub.tag)
                if ln == "solidFill":
                    for _, c in ox.iter_element_children(sub):
                        if "val" in c.attrib:
                            out["color"] = c.attrib["val"]
                elif ln in ("ea", "latin") and "typeface" in sub.attrib:
                    out[ln] = sub.attrib["typeface"]
    return out


def _sp_geometry(sp_el: ET.Element) -> Dict[str, Any]:
    name = ""
    is_ph = False
    ph_type = ""
    pos: Dict[str, int] = {}
    for _, ch in ox.iter_element_children(sp_el):
        ln = ox.local_name(ch.tag)
        if ln == "nvSpPr":
            for _, sub in ox.iter_element_children(ch):
                sln = ox.local_name(sub.tag)
                if sln == "cNvPr":
                    name = sub.attrib.get("name", "")
                elif sln == "nvPr":
                    for _, ph in ox.iter_element_children(sub):
                        if ox.local_name(ph.tag) == "ph":
                            is_ph = True
                            ph_type = ph.attrib.get("type", "body")
        elif ln == "spPr":
            for _, xf in ox.iter_element_children(ch):
                if ox.local_name(xf.tag) == "xfrm":
                    for _, g in ox.iter_element_children(xf):
                        gln = ox.local_name(g.tag)
                        if gln == "off":
                            pos["x"] = int(g.attrib.get("x", "0"))
                            pos["y"] = int(g.attrib.get("y", "0"))
                        elif gln == "ext":
                            pos["w"] = int(g.attrib.get("cx", "0"))
                            pos["h"] = int(g.attrib.get("cy", "0"))
    return {"shape_name": name, "is_placeholder": is_ph, "ph_type": ph_type, "pos_emu": pos}


def _extract_txbody_slots(
    tx_el: ET.Element,
    tx_path: Tuple[int, ...],
    slide_num: int,
    part: str,
    context_base: Dict[str, Any],
    slots: List[Dict[str, Any]],
    counter: List[int],
) -> None:
    tx_valign = ""
    for _, tch in ox.iter_element_children(tx_el):
        if ox.local_name(tch.tag) == "bodyPr":
            tx_valign = tch.attrib.get("anchor", "")
            break

    for p_idx, p_el in ox.iter_element_children(tx_el):
        if ox.local_name(p_el.tag) != "p":
            continue
        p_path = ox.child_path(tx_path, p_idx)
        p_align = ""
        for _, pch in ox.iter_element_children(p_el):
            if ox.local_name(pch.tag) == "pPr":
                p_align = pch.attrib.get("algn", "")
                break
        cur_group: Optional[Dict[str, Any]] = None

        def flush() -> None:
            nonlocal cur_group
            if cur_group and cur_group["text"].strip():
                counter[0] += 1
                sid = f"S{slide_num:02d}_{counter[0]:03d}"
                slots.append({
                    "slot_id": sid,
                    "slide_num": slide_num,
                    "part": part,
                    "kind": "ppt_text_leaves",
                    "txbody_path": list(tx_path),
                    "p_path": list(p_path),
                    "leaf_paths": cur_group["leaf_paths"],
                    "run_paths": cur_group["run_paths"],
                    "text": cur_group["text"],
                    "char_count": len(cur_group["text"]),
                    "run_style": cur_group["run_style"],
                    "context": {**context_base, "para_idx": p_idx, "align": p_align, "valign": tx_valign},
                })
            cur_group = None

        for r_idx, ch in ox.iter_element_children(p_el):
            ln = ox.local_name(ch.tag)
            if ln in ("pPr", "endParaRPr"):
                continue
            if ln == "fld":
                flush()
                continue
            if ln != "r":
                flush()
                continue
            r_key = _norm_arpr_key(ch)
            r_path = ox.child_path(p_path, r_idx)
            for s_idx, sub in ox.iter_element_children(ch):
                sln = ox.local_name(sub.tag)
                if sln == "t":
                    txt = sub.text or ""
                    leaf_p = list(ox.child_path(r_path, s_idx))
                    if cur_group is not None and cur_group["r_key"] == r_key:
                        cur_group["leaf_paths"].append(leaf_p)
                        cur_group["run_paths"].append(list(r_path))
                        cur_group["text"] += txt
                    else:
                        flush()
                        cur_group = {
                            "r_key": r_key,
                            "run_style": _arpr_summary(ch),
                            "leaf_paths": [leaf_p],
                            "run_paths": [list(r_path)],
                            "text": txt,
                        }
                elif sln in ("br", "tab"):
                    flush()
        flush()


def _extract_table_info(
    tbl_el: ET.Element,
    tbl_path: Tuple[int, ...],
    slide_num: int,
    part: str,
    tbl_idx_num: int,
) -> Dict[str, Any]:
    rows_out: List[List[str]] = []
    for _, tr in ox.iter_element_children(tbl_el):
        if ox.local_name(tr.tag) != "tr":
            continue
        rvals: List[str] = []
        for _, tc in ox.iter_element_children(tr):
            if ox.local_name(tc.tag) != "tc":
                continue
            txt = "".join(el.text or "" for el in tc.iter() if ox.local_name(el.tag) == "t")
            rvals.append(txt.strip())
        rows_out.append(rvals)
    return {
        "table_id": f"S{slide_num:02d}_TBL{tbl_idx_num}",
        "tbl_path": list(tbl_path),
        "part": part,
        "rows": len(rows_out),
        "cols": max((len(r) for r in rows_out), default=0),
        "sample_rows": rows_out,
    }


def _read_chart_summary(chart_bytes: bytes, chart_part: str) -> Dict[str, Any]:
    croot, _ = ox.parse_raw_xml(chart_bytes)
    series_list: List[Dict[str, Any]] = []
    for el in croot.iter():
        if ox.local_name(el.tag) == "ser":
            ser_name = ""
            cats: List[str] = []
            vals: List[str] = []
            for _, ch in ox.iter_element_children(el):
                cln = ox.local_name(ch.tag)
                if cln == "tx":
                    ser_name = "".join(v.text or "" for v in ch.iter() if ox.local_name(v.tag) == "v")
                elif cln == "cat":
                    cats = [v.text or "" for v in ch.iter() if ox.local_name(v.tag) == "v"]
                elif cln == "val":
                    vals = [v.text or "" for v in ch.iter() if ox.local_name(v.tag) == "v"]
            series_list.append({"name": ser_name, "categories": cats, "values": vals})
    return {"part": chart_part, "series": series_list}


def _ordered_slide_parts(zf: zipfile.ZipFile) -> List[Tuple[int, str, str]]:
    """Return [(slide_num, rId, slide_part_path), ...] following ppt/presentation.xml p:sldIdLst."""
    pres_root, _ = ox.parse_raw_xml(zf.read("ppt/presentation.xml"))
    pres_scope = ox.build_rel_scope_map(pres_root)
    pres_rel_pfx = ox.find_rel_prefix(pres_root)
    rels_root, _ = ox.parse_raw_xml(zf.read("ppt/_rels/presentation.xml.rels"))
    rel_lookup: Dict[str, str] = {}
    for _, r in ox.iter_element_children(rels_root):
        rid = r.attrib.get("Id", "")
        tgt = r.attrib.get("Target", "")
        if rid and tgt:
            norm = posixpath.normpath(posixpath.join("ppt", tgt)).lstrip("/")
            rel_lookup[rid] = norm

    out: List[Tuple[int, str, str]] = []
    for _, ch in ox.iter_element_children(pres_root):
        if ox.local_name(ch.tag) == "sldIdLst":
            for idx, (_, sid_el) in enumerate(ox.iter_element_children(ch), 1):
                rid = ox.rel_id(sid_el, rel_pfx=pres_rel_pfx, scope_map=pres_scope)
                if not rid or rid not in rel_lookup:
                    raise ValueError(f"Unresolved slide relationship on p:sldId #{idx}: '{rid}'")
                out.append((idx, rid, rel_lookup[rid]))
    return out


def inspect_pptx(pptx_path: Path) -> Dict[str, Any]:
    raw_bytes = pptx_path.read_bytes()
    return inspect_pptx_bytes(raw_bytes, pptx_path)


def inspect_pptx_bytes(raw_bytes: bytes, pptx_path: Path) -> Dict[str, Any]:
    sha = hashlib.sha256(raw_bytes).hexdigest()
    slides_catalog: List[Dict[str, Any]] = []

    with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
        names_set = set(zf.namelist())
        for req in ("[Content_Types].xml", "ppt/presentation.xml", "ppt/_rels/presentation.xml.rels"):
            if req not in names_set:
                raise ValueError(f"Invalid .pptx template missing '{req}' in {pptx_path}")
        ct_bytes = zf.read("[Content_Types].xml")
        ox.validate_xml_bytes(ct_bytes)
        ct_root, _ = ox.parse_raw_xml(ct_bytes)
        ox.validate_opc_content_types(ct_root, pptx_path)
        pres_root, _ = ox.parse_raw_xml(zf.read("ppt/presentation.xml"))
        sld_sz: Dict[str, str] = {}
        for _, ch in ox.iter_element_children(pres_root):
            if ox.local_name(ch.tag) == "sldSz":
                sld_sz = dict(ch.attrib)

        ordered = _ordered_slide_parts(zf)

        for snum, _rid, spart in ordered:
            sroot, _ = ox.parse_raw_xml(zf.read(spart))
            rels_part = posixpath.join(posixpath.dirname(spart), "_rels", posixpath.basename(spart) + ".rels")
            layout_name = ""
            rel_charts: Dict[str, str] = {}
            rel_types: List[str] = []
            if rels_part in names_set:
                rroot, _ = ox.parse_raw_xml(zf.read(rels_part))
                for _, rel in ox.iter_element_children(rroot):
                    rtype = rel.attrib.get("Type", "").split("/")[-1]
                    tgt = rel.attrib.get("Target", "")
                    tmode = rel.attrib.get("TargetMode", "")
                    rel_types.append(rtype)
                    if rtype == "slideLayout" and tmode != "External":
                        lpart = posixpath.normpath(posixpath.join(posixpath.dirname(spart), tgt)).lstrip("/")
                        layout_name = posixpath.basename(lpart)
                    elif rtype == "chart" and tmode != "External":
                        cpart = posixpath.normpath(posixpath.join(posixpath.dirname(spart), tgt)).lstrip("/")
                        rel_charts[rel.attrib.get("Id", "")] = cpart

            c_sld_idx, c_sld = next(
                ((i, el) for i, el in ox.iter_element_children(sroot) if ox.local_name(el.tag) == "cSld"),
                (-1, None),
            )
            if c_sld is None:
                continue
            sp_tree_idx, sp_tree = next(
                ((i, el) for i, el in ox.iter_element_children(c_sld) if ox.local_name(el.tag) == "spTree"),
                (-1, None),
            )
            if sp_tree is None:
                continue

            slots: List[Dict[str, Any]] = []
            tables: List[Dict[str, Any]] = []
            charts: List[Dict[str, Any]] = []
            counter = [0]
            tbl_counter = [0]

            def walk_tree(node: ET.Element, node_path: Tuple[int, ...], grp_trail: List[str]) -> None:
                for idx, ch in ox.iter_element_children(node):
                    ln = ox.local_name(ch.tag)
                    cpath = ox.child_path(node_path, idx)
                    if ln == "grpSp":
                        gname = ""
                        for _, gsub in ox.iter_element_children(ch):
                            if ox.local_name(gsub.tag) == "nvGrpSpPr":
                                for _, cnv in ox.iter_element_children(gsub):
                                    if ox.local_name(cnv.tag) == "cNvPr":
                                        gname = cnv.attrib.get("name", "")
                        walk_tree(ch, cpath, [*grp_trail, gname or f"grp{idx}"])
                    elif ln == "sp":
                        geom = _sp_geometry(ch)
                        for sub_idx, sub in ox.iter_element_children(ch):
                            if ox.local_name(sub.tag) == "txBody":
                                _extract_txbody_slots(
                                    sub,
                                    ox.child_path(cpath, sub_idx),
                                    snum,
                                    spart,
                                    {"grp_path": grp_trail, **geom},
                                    slots,
                                    counter,
                                )
                    elif ln == "graphicFrame":
                        for tbl_el in ch.iter():
                            if ox.local_name(tbl_el.tag) == "tbl":
                                def find_sub_path(cur: ET.Element, cur_p: Tuple[int, ...], target: ET.Element) -> Optional[Tuple[int, ...]]:
                                    for si, sel in ox.iter_element_children(cur):
                                        sp = ox.child_path(cur_p, si)
                                        if sel is target:
                                            return sp
                                        found = find_sub_path(sel, sp, target)
                                        if found is not None:
                                            return found
                                    return None
                                tp = find_sub_path(ch, cpath, tbl_el)
                                if tp is not None:
                                    tbl_counter[0] += 1
                                    tables.append(_extract_table_info(tbl_el, tp, snum, spart, tbl_counter[0]))
                        for c_el in ch.iter():
                            if ox.local_name(c_el.tag) == "chart":
                                slide_scope = ox.build_rel_scope_map(sroot)
                                crid = ox.rel_id(c_el, scope_map=slide_scope)
                                cpart = rel_charts.get(crid, "")
                                if cpart and cpart in names_set:
                                    csum = _read_chart_summary(zf.read(cpart), cpart)
                                    csum["chart_rid"] = crid
                                    charts.append(csum)

            walk_tree(sp_tree, (c_sld_idx, sp_tree_idx), [])
            slides_catalog.append({
                "slide_num": snum,
                "part": spart,
                "layout": layout_name,
                "rel_types": sorted(set(rel_types)),
                "slot_count": len(slots),
                "slots": slots,
                "tables": tables,
                "charts": charts,
            })

    return {
        "kind": "pptx",
        "template_path": str(pptx_path),
        "template_sha256": sha,
        "slide_size_emu": sld_sz,
        "slide_count": len(slides_catalog),
        "slides": slides_catalog,
    }


def _visual_len(text: str) -> float:
    """Estimate visual width in CJK em units (ASCII/digit ~0.55em, CJK/wide ~1.0em)."""
    w = 0.0
    for ch in text:
        w += 0.55 if ord(ch) < 128 else 1.0
    return w


def _insert_norm_autofit(body_pr: ET.Element) -> None:
    """
    Insert <a:normAutofit/> into <a:bodyPr> using DrawingML prefix and valid CT_TextBodyProperties child order:
    prstTxWarp -> (noAutofit | normAutofit | spAutoFit) -> scene3d -> extLst.
    """
    bp_pfx = ox.get_prefix(body_pr, "")
    autofit_tag = f"{bp_pfx}:normAutofit" if isinstance(body_pr.tag, str) and ":" in body_pr.tag else "normAutofit"
    for s in list(body_pr):
        sln = ox.local_name(s.tag)
        if sln in ("normAutofit", "spAutoFit"):
            return
        if sln == "noAutofit":
            body_pr.remove(s)
    insert_idx = 0
    for idx, ch in ox.iter_element_children(body_pr):
        cln = ox.local_name(ch.tag)
        if cln == "prstTxWarp":
            insert_idx = idx + 1
            break
        if cln in ("scene3d", "sp3d", "flatTx", "extLst"):
            insert_idx = idx
            break
    body_pr.insert(insert_idx, ET.Element(autofit_tag))


def _apply_gentle_scale_if_needed(
    tx_el: ET.Element,
    run_els: List[ET.Element],
    orig_text: str,
    new_text: str,
) -> None:
    """Scale run font sz gently when new visual width exceeds original template width."""
    v_orig = max(1.0, _visual_len(orig_text.strip()))
    longest_line = max((ln.strip() for ln in new_text.split("\n")), key=_visual_len, default=new_text.strip())
    v_new = max(1.0, _visual_len(longest_line))
    if v_new <= v_orig * 1.05:
        return
    ratio = max(0.55, (v_orig * 1.02) / v_new)
    for r_el in run_els:
        for _, ch in ox.iter_element_children(r_el):
            if ox.local_name(ch.tag) == "rPr" and "sz" in ch.attrib:
                orig_sz = int(ch.attrib["sz"])
                ch.attrib["sz"] = str(min(orig_sz, max(900, int(orig_sz * ratio))))
    for _, ch in ox.iter_element_children(tx_el):
        if ox.local_name(ch.tag) == "bodyPr":
            _insert_norm_autofit(ch)
            break


def _bind_slide_slot_edits(
    sroot: ET.Element,
    slot_edits: List[Tuple[Dict[str, Any], str]],
) -> List[Dict[str, Any]]:
    """
    Phase 1 of slide mutation: resolve EVERY target Element reference upfront on the unmodified
    DOM so later multi-line <a:p> insertions never shift paragraph indices for other slots!
    """
    bound: List[Dict[str, Any]] = []
    for slot, value in slot_edits:
        leaf_paths = slot["leaf_paths"]
        if not leaf_paths:
            raise ValueError(f"Slot {slot['slot_id']} has no leaf paths")
        tx_el = ox.resolve_path(sroot, slot["txbody_path"])
        orig_p = ox.resolve_path(sroot, slot["p_path"])
        first_t = ox.resolve_path(sroot, leaf_paths[0])
        extra_ts = [ox.resolve_path(sroot, ep) for ep in leaf_paths[1:]]
        run_els = [ox.resolve_path(sroot, rp) for rp in slot.get("run_paths", [])]
        r_rel_idx = slot["run_paths"][0][len(slot["p_path"])]
        t_rel_idx = leaf_paths[0][len(slot["run_paths"][0])]
        bound.append({
            "slot": slot,
            "value": value,
            "tx_el": tx_el,
            "orig_p": orig_p,
            "first_t": first_t,
            "extra_ts": extra_ts,
            "run_els": run_els,
            "r_rel_idx": r_rel_idx,
            "t_rel_idx": t_rel_idx,
        })
    return bound


def _apply_bound_slide_edits(bound_edits: List[Dict[str, Any]]) -> None:
    """Phase 2 of slide mutation: mutate bound objects directly without path re-resolution."""
    for item in bound_edits:
        value = item["value"]
        lines = value.split("\n")
        first_t = item["first_t"]
        first_t.text = lines[0]
        if lines[0] != lines[0].strip():
            first_t.attrib["xml:space"] = "preserve"
        for extra_t in item["extra_ts"]:
            extra_t.text = ""

        if len(lines) > 1:
            _apply_gentle_scale_if_needed(item["tx_el"], item["run_els"], item["slot"].get("text", ""), value)
            tx_el = item["tx_el"]
            orig_p = item["orig_p"]
            r_rel_idx = item["r_rel_idx"]
            t_rel_idx = item["t_rel_idx"]
            insert_pos = list(tx_el).index(orig_p) + 1
            for offset, ln_txt in enumerate(lines[1:]):
                new_p = ox.clone_el(orig_p)
                target_r = list(new_p)[r_rel_idx]
                target_t = list(target_r)[t_rel_idx]
                target_t.text = ln_txt
                if ln_txt != ln_txt.strip():
                    target_t.attrib["xml:space"] = "preserve"
                for t_el in new_p.iter():
                    if t_el is not target_t and ox.local_name(t_el.tag) == "t":
                        t_el.text = ""
                tx_el.insert(insert_pos + offset, new_p)
        else:
            _apply_gentle_scale_if_needed(item["tx_el"], item["run_els"], item["slot"].get("text", ""), value)


def _excel_col_letter(col_num: int) -> str:
    """Convert 1-based column index to Excel column letters (1 -> A, 2 -> B, 27 -> AA)."""
    out = ""
    n = col_num
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out = chr(65 + rem) + out
    return out


def _detect_sheet_name(croot: ET.Element) -> str:
    for el in croot.iter():
        if ox.local_name(el.tag) == "f" and el.text and "!" in el.text:
            return el.text.split("!", 1)[0].strip("'")
    return "Sheet1"


def _replace_cache_pts(cache_el: ET.Element, c_pfx: str, values: List[str]) -> None:
    """Rebuild ptCount and pt elements while keeping formatCode/extLst in OOXML schema order."""
    ext_lsts = [ch for _, ch in ox.iter_element_children(cache_el) if ox.local_name(ch.tag) == "extLst"]
    for sub in list(cache_el):
        if ox.local_name(sub.tag) in ("ptCount", "pt", "extLst"):
            cache_el.remove(sub)
    pc = ET.SubElement(cache_el, f"{c_pfx}:ptCount")
    pc.attrib["val"] = str(len(values))
    for i, v in enumerate(values):
        pt = ET.SubElement(cache_el, f"{c_pfx}:pt")
        pt.attrib["idx"] = str(i)
        vel = ET.SubElement(pt, f"{c_pfx}:v")
        vel.text = str(v)
    for ext in ext_lsts:
        cache_el.append(ext)


def _update_chart_xml_and_collect_table(
    chart_bytes: bytes,
    chart_spec: Dict[str, Any],
) -> Tuple[bytes, str, List[Dict[str, Any]]]:
    """
    Update chart series caches AND <c:f> cell ranges cleanly, keeping shared category
    formulas consistent across all series in the chart, then return:
    (validated_chart_xml_bytes, sheet_name, series_rows_for_xlsx).
    """
    croot, cdecl = ox.parse_raw_xml(chart_bytes)
    sheet_name = _detect_sheet_name(croot)
    quoted_sheet = f"'{sheet_name}'" if re.search(r"[^A-Za-z0-9_]", sheet_name) else sheet_name
    ser_els = [el for el in croot.iter() if ox.local_name(el.tag) == "ser"]
    updates = chart_spec.get("series", [])

    # Record original <c:cat><c:f> text per series before mutation
    orig_cat_formulas: List[str] = []
    for ser in ser_els:
        cf = ""
        for _, ch in ox.iter_element_children(ser):
            if ox.local_name(ch.tag) == "cat":
                f_el = next((sub for sub in ch.iter() if ox.local_name(sub.tag) == "f"), None)
                cf = (f_el.text or "").strip() if f_el is not None else ""
        orig_cat_formulas.append(cf)

    shared_cat_updates: Dict[str, Tuple[List[str], str]] = {}

    def _write_cat_to_ser(ser: ET.Element, cats: List[str], cat_ref: str) -> None:
        c_pfx = ox.get_prefix(ser, "c")
        for _, ch in ox.iter_element_children(ser):
            if ox.local_name(ch.tag) == "cat":
                for sub in ch.iter():
                    sln = ox.local_name(sub.tag)
                    if sln == "f":
                        sub.text = cat_ref
                    elif sln in ("strCache", "numCache"):
                        _replace_cache_pts(sub, c_pfx, cats)

    for idx, s_upd in enumerate(updates):
        if idx >= len(ser_els):
            break
        ser = ser_els[idx]
        c_pfx = ox.get_prefix(ser, "c")
        col_let = _excel_col_letter(idx + 2)  # B, C, D...

        if "name" in s_upd:
            sname = str(s_upd["name"])
            for _, ch in ox.iter_element_children(ser):
                if ox.local_name(ch.tag) == "tx":
                    for sub in ch.iter():
                        sln = ox.local_name(sub.tag)
                        if sln == "f":
                            sub.text = f"{quoted_sheet}!${col_let}$1"
                        elif sln == "v":
                            sub.text = sname

        if "categories" in s_upd:
            cats = [str(x) for x in s_upd["categories"]]
            last_row = max(2, 1 + len(cats))
            cat_ref = f"{quoted_sheet}!$A$2" if len(cats) == 1 else f"{quoted_sheet}!$A$2:$A${last_row}"
            orig_cf = orig_cat_formulas[idx]
            if orig_cf:
                if orig_cf in shared_cat_updates and shared_cat_updates[orig_cf][0] != cats:
                    raise ValueError(f"Conflicting categories for series sharing formula '{orig_cf}'")
                shared_cat_updates[orig_cf] = (cats, cat_ref)
            _write_cat_to_ser(ser, cats, cat_ref)

        if "values" in s_upd:
            vals = [str(x) for x in s_upd["values"]]
            last_row = max(2, 1 + len(vals))
            val_ref = (
                f"{quoted_sheet}!${col_let}$2"
                if len(vals) == 1
                else f"{quoted_sheet}!${col_let}$2:${col_let}${last_row}"
            )
            for _, ch in ox.iter_element_children(ser):
                if ox.local_name(ch.tag) == "val":
                    for sub in ch.iter():
                        sln = ox.local_name(sub.tag)
                        if sln == "f":
                            sub.text = val_ref
                        elif sln == "numCache":
                            _replace_cache_pts(sub, c_pfx, vals)

    # Propagate updated shared category ranges/caches to series sharing the same <c:cat> formula
    for idx, ser in enumerate(ser_els):
        if idx < len(updates) and "categories" in updates[idx]:
            continue
        orig_cf = orig_cat_formulas[idx]
        if orig_cf and orig_cf in shared_cat_updates:
            cats, cat_ref = shared_cat_updates[orig_cf]
            _write_cat_to_ser(ser, cats, cat_ref)

    # Collect final series state across ALL ser elements in chart so .xlsx stays 100% synced
    final_series: List[Dict[str, Any]] = []
    for ser in ser_els:
        sname = ""
        cats: List[str] = []
        vals: List[str] = []
        for _, ch in ox.iter_element_children(ser):
            cln = ox.local_name(ch.tag)
            if cln == "tx":
                sname = "".join(v.text or "" for v in ch.iter() if ox.local_name(v.tag) == "v")
            elif cln == "cat":
                cats = [v.text or "" for v in ch.iter() if ox.local_name(v.tag) == "v"]
            elif cln == "val":
                vals = [v.text or "" for v in ch.iter() if ox.local_name(v.tag) == "v"]
        final_series.append({"name": sname, "categories": cats, "values": vals})

    out = ox.serialize_raw_xml(croot, cdecl)
    ox.validate_xml_bytes(out)
    return out, sheet_name, final_series


def _parse_cell_ref(ref: str) -> Optional[Tuple[int, int]]:
    m = re.fullmatch(r"([A-Z]+)(\d+)", ref.strip().upper())
    if not m:
        return None
    col = 0
    for ch in m.group(1):
        col = col * 26 + (ord(ch) - 64)
    return int(m.group(2)), col


def _parse_range_bounds(ref: str) -> Optional[Tuple[int, int, int, int]]:
    parts = ref.replace("$", "").split(":")
    p1 = _parse_cell_ref(parts[0])
    if not p1:
        return None
    p2 = _parse_cell_ref(parts[1]) if len(parts) > 1 else p1
    if not p2:
        return None
    return min(p1[0], p2[0]), min(p1[1], p2[1]), max(p1[0], p2[0]), max(p1[1], p2[1])


def _resolve_xlsx_worksheet_and_tables(
    zin: zipfile.ZipFile,
    xnames: set[str],
    sheet_name: str,
) -> Tuple[str, List[str]]:
    """
    Resolve worksheet XML part path for `sheet_name` via xl/workbook.xml + xl/_rels/workbook.xml.rels,
    and discover ONLY table parts linked by that worksheet. Raises ValueError if unresolvable.
    """
    if "xl/workbook.xml" not in xnames or "xl/_rels/workbook.xml.rels" not in xnames:
        raise ValueError("Embedded workbook missing xl/workbook.xml or workbook.xml.rels")
    wb_root, _ = ox.parse_raw_xml(zin.read("xl/workbook.xml"))
    wb_scope = ox.build_rel_scope_map(wb_root)
    wb_rels_root, _ = ox.parse_raw_xml(zin.read("xl/_rels/workbook.xml.rels"))
    wb_rel_map = {
        r.attrib.get("Id", ""): posixpath.normpath(posixpath.join("xl", r.attrib.get("Target", ""))).lstrip("/")
        for _, r in ox.iter_element_children(wb_rels_root)
        if ox.local_name(r.tag) == "Relationship" and r.attrib.get("TargetMode") != "External"
    }
    target_rid: Optional[str] = None
    for el in wb_root.iter():
        if ox.local_name(el.tag) == "sheet" and el.attrib.get("name") == sheet_name:
            target_rid = ox.rel_id(el, scope_map=wb_scope)
            break
    if not target_rid or target_rid not in wb_rel_map:
        raise ValueError(f"Cannot locate worksheet '{sheet_name}' in embedded workbook")
    ws_part = wb_rel_map[target_rid]
    if ws_part not in xnames:
        raise ValueError(f"Resolved worksheet '{ws_part}' missing from embedded workbook")

    # Discover table parts referenced ONLY by ws_part
    ws_root, _ = ox.parse_raw_xml(zin.read(ws_part))
    ws_scope = ox.build_rel_scope_map(ws_root)
    ws_rels_part = posixpath.join(posixpath.dirname(ws_part), "_rels", posixpath.basename(ws_part) + ".rels")
    tbl_parts: List[str] = []
    if ws_rels_part in xnames:
        ws_rr, _ = ox.parse_raw_xml(zin.read(ws_rels_part))
        ws_rm = {
            r.attrib.get("Id", ""): posixpath.normpath(posixpath.join(posixpath.dirname(ws_part), r.attrib.get("Target", ""))).lstrip("/")
            for _, r in ox.iter_element_children(ws_rr)
            if ox.local_name(r.tag) == "Relationship" and r.attrib.get("TargetMode") != "External"
        }
        for el in ws_root.iter():
            if ox.local_name(el.tag) == "tablePart":
                trid = ox.rel_id(el, scope_map=ws_scope)
                if trid and trid in ws_rm and ws_rm[trid] in xnames:
                    tbl_parts.append(ws_rm[trid])
    return ws_part, tbl_parts


def _sync_chart_xlsx(xlsx_bytes: bytes, final_series: List[Dict[str, Any]], sheet_name: str = "Sheet1") -> bytes:
    """
    Synchronize embedded Excel workbook (`xl/workbook.xml` -> resolved worksheet, `sharedStrings.xml`,
    and worksheet-linked `table*.xml`) in place so external cells (e.g. A30) and renamed sheets work cleanly.
    """
    if not final_series:
        return xlsx_bytes

    cats = final_series[0].get("categories", [])
    n_cats = max([len(cats)] + [len(s.get("values", [])) for s in final_series] + [1])
    n_cols = 1 + len(final_series)
    last_col = _excel_col_letter(n_cols)
    last_row = 1 + n_cats
    dim_ref = f"A1:{last_col}{last_row}"

    def _is_number(val: str) -> bool:
        try:
            float(val)
            return True
        except ValueError:
            return False

    buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(xlsx_bytes), "r") as zin:
        xnames = set(zin.namelist())
        ws_part, tbl_parts = _resolve_xlsx_worksheet_and_tables(zin, xnames, sheet_name)

        # Load existing sharedStrings preserving indices of unrelated cells
        sst_strings: List[str] = []
        sst_index: Dict[str, int] = {}
        has_sst = "xl/sharedStrings.xml" in xnames
        if has_sst:
            sst_root, sst_decl = ox.parse_raw_xml(zin.read("xl/sharedStrings.xml"))
            for _, si in ox.iter_element_children(sst_root):
                if ox.local_name(si.tag) == "si":
                    txt = "".join(t.text or "" for t in si.iter() if ox.local_name(t.tag) == "t")
                    if txt not in sst_index:
                        sst_index[txt] = len(sst_strings)
                    sst_strings.append(txt)
        else:
            sst_root, sst_decl = None, ""

        orig_sst_len = len(sst_strings)

        def intern_str(txt: str) -> int:
            if txt not in sst_index:
                sst_index[txt] = len(sst_strings)
                sst_strings.append(txt)
            return sst_index[txt]

        # Select ONLY the Excel table overlapping chart data bounds (1..last_row, 1..n_cols)
        matching_tbl_parts: List[str] = []
        old_tbl_bounds: Optional[Tuple[int, int, int, int]] = None
        for tp in tbl_parts:
            tr_el, _ = ox.parse_raw_xml(zin.read(tp))
            b = _parse_range_bounds(tr_el.attrib.get("ref", ""))
            if b is not None:
                r1, c1, r2, c2 = b
                if r1 <= last_row and r2 >= 1 and c1 <= n_cols and c2 >= 1:
                    matching_tbl_parts.append(tp)
                    old_tbl_bounds = b
        if len(matching_tbl_parts) > 1:
            raise ValueError(f"Ambiguous overlapping Excel tables on {ws_part}: {matching_tbl_parts}")

        sroot, sdecl = ox.parse_raw_xml(zin.read(ws_part))
        spfx = ox.get_prefix(sroot, "")
        qtag = (lambda n: f"{spfx}:{n}") if isinstance(sroot.tag, str) and ":" in sroot.tag else (lambda n: n)

        sheet_data = next((ch for _, ch in ox.iter_element_children(sroot) if ox.local_name(ch.tag) == "sheetData"), None)
        if sheet_data is None:
            raise ValueError(f"Missing sheetData in {ws_part}")

        existing_rows: Dict[int, ET.Element] = {}
        existing_cells: Dict[Tuple[int, int], ET.Element] = {}
        old_cell_styles: Dict[str, str] = {}
        max_seen_row, max_seen_col = last_row, n_cols

        for _, row_el in ox.iter_element_children(sheet_data):
            if ox.local_name(row_el.tag) != "row":
                continue
            r_attr = row_el.attrib.get("r", "")
            r_num = int(r_attr) if r_attr.isdigit() else None
            if r_num is not None:
                existing_rows[r_num] = row_el
            for _, c_el in ox.iter_element_children(row_el):
                if ox.local_name(c_el.tag) != "c":
                    continue
                cref = c_el.attrib.get("r", "")
                if cref and "s" in c_el.attrib:
                    old_cell_styles[cref] = c_el.attrib["s"]
                rc = _parse_cell_ref(cref)
                if rc:
                    existing_cells[rc] = c_el
                    max_seen_row = max(max_seen_row, rc[0])
                    max_seen_col = max(max_seen_col, rc[1])

        # Clear only old chart-table cells that fell outside new chart table region
        if old_tbl_bounds is not None:
            r_min, c_min, r_max, c_max = old_tbl_bounds
            for (rr, cc), c_el in list(existing_cells.items()):
                if r_min <= rr <= r_max and c_min <= cc <= c_max and (rr > last_row or cc > n_cols):
                    parent_row = existing_rows.get(rr)
                    if parent_row is not None and c_el in list(parent_row):
                        parent_row.remove(c_el)
                    existing_cells.pop((rr, cc), None)

        def _set_cell_val(row_el: ET.Element, row_num: int, col_num: int, raw_val: str, force_str: bool = False) -> None:
            ref = f"{_excel_col_letter(col_num)}{row_num}"
            c_el = existing_cells.get((row_num, col_num))
            if c_el is None:
                c_el = ET.Element(qtag("c"), {"r": ref})
                style_s = old_cell_styles.get(ref) or old_cell_styles.get(ref[0] + "2" if len(ref) > 1 else "")
                if style_s:
                    c_el.attrib["s"] = style_s
                # Insert in column order inside row_el
                ins_idx = len(list(row_el))
                for idx_c, ch_c in enumerate(list(row_el)):
                    if ox.is_element(ch_c) and ox.local_name(ch_c.tag) == "c":
                        rc = _parse_cell_ref(ch_c.attrib.get("r", ""))
                        if rc and rc[1] > col_num:
                            ins_idx = idx_c
                            break
                row_el.insert(ins_idx, c_el)
                existing_cells[(row_num, col_num)] = c_el

            for ch in list(c_el):
                c_el.remove(ch)
            c_el.attrib.pop("t", None)

            if not force_str and raw_val != "" and _is_number(raw_val):
                v_el = ET.SubElement(c_el, qtag("v"))
                v_el.text = raw_val
            elif has_sst:
                c_el.attrib["t"] = "s"
                v_el = ET.SubElement(c_el, qtag("v"))
                v_el.text = str(intern_str(raw_val))
            else:
                c_el.attrib["t"] = "inlineStr"
                is_el = ET.SubElement(c_el, qtag("is"))
                t_el = ET.SubElement(is_el, qtag("t"))
                t_el.text = raw_val

        def _get_or_insert_row(row_num: int) -> ET.Element:
            if row_num in existing_rows:
                return existing_rows[row_num]
            new_row = ET.Element(qtag("row"), {"r": str(row_num), "spans": f"1:{n_cols}"})
            ins_idx = len(list(sheet_data))
            for idx_r, ch_r in enumerate(list(sheet_data)):
                if ox.is_element(ch_r) and ox.local_name(ch_r.tag) == "row":
                    rr_s = ch_r.attrib.get("r", "")
                    if rr_s.isdigit() and int(rr_s) > row_num:
                        ins_idx = idx_r
                        break
            sheet_data.insert(ins_idx, new_row)
            existing_rows[row_num] = new_row
            return new_row

        # Row 1: header row
        r1 = _get_or_insert_row(1)
        _set_cell_val(r1, 1, 1, " ", force_str=True)
        header_names: List[str] = [" "]
        seen_headers: set[str] = set()
        for s_idx, ser in enumerate(final_series):
            hdr = ser["name"] or f"Series {s_idx + 1}"
            _set_cell_val(r1, 1, s_idx + 2, hdr, force_str=True)
            uniq_hdr = hdr
            suffix = 2
            while uniq_hdr in seen_headers:
                uniq_hdr = f"{hdr}_{suffix}"
                suffix += 1
            seen_headers.add(uniq_hdr)
            header_names.append(uniq_hdr)

        # Rows 2..last_row: data rows
        for cat_i in range(n_cats):
            row_num = 2 + cat_i
            r_el = _get_or_insert_row(row_num)
            cat_val = cats[cat_i] if cat_i < len(cats) else ""
            _set_cell_val(r_el, row_num, 1, cat_val, force_str=not _is_number(cat_val))
            for s_idx, ser in enumerate(final_series):
                svals = ser.get("values", [])
                v_txt = svals[cat_i] if cat_i < len(svals) else ""
                if v_txt != "":
                    _set_cell_val(r_el, row_num, s_idx + 2, v_txt, force_str=False)

        # Remove completely emptied rows if old chart table shrank
        for rr, r_el in list(existing_rows.items()):
            if rr > last_row and not any(ox.local_name(ch.tag) == "c" for _, ch in ox.iter_element_children(r_el)):
                if r_el in list(sheet_data):
                    sheet_data.remove(r_el)

        # Update dimension covering union of chart and any preserved external cells (e.g. A30)
        union_dim = f"A1:{_excel_col_letter(max_seen_col)}{max_seen_row}"
        for _, ch in ox.iter_element_children(sroot):
            if ox.local_name(ch.tag) == "dimension":
                ch.attrib["ref"] = union_dim
                break

        modified_xl: Dict[str, bytes] = {}
        sheet_bytes = ox.serialize_raw_xml(sroot, sdecl)
        ox.validate_xml_bytes(sheet_bytes)
        modified_xl[ws_part] = sheet_bytes

        if has_sst and sst_root is not None:
            sst_pfx = ox.get_prefix(sst_root, "")
            sst_q = (lambda n: f"{sst_pfx}:{n}") if isinstance(sst_root.tag, str) and ":" in sst_root.tag else (lambda n: n)
            for txt in sst_strings[orig_sst_len:]:
                si = ET.SubElement(sst_root, sst_q("si"))
                t_el = ET.SubElement(si, sst_q("t"))
                t_el.text = txt
                if txt != txt.strip():
                    t_el.attrib["xml:space"] = "preserve"
            # Compute total t="s" cell occurrences across all worksheets for accurate sst/@count
            total_s_refs = sum(
                1
                for c_el in sroot.iter()
                if ox.local_name(c_el.tag) == "c" and c_el.attrib.get("t") == "s"
            )
            for other_ws in xnames:
                if other_ws != ws_part and other_ws.startswith("xl/worksheets/") and other_ws.endswith(".xml"):
                    oroot, _ = ox.parse_raw_xml(zin.read(other_ws))
                    total_s_refs += sum(
                        1
                        for c_el in oroot.iter()
                        if ox.local_name(c_el.tag) == "c" and c_el.attrib.get("t") == "s"
                    )
            sst_root.attrib["count"] = str(total_s_refs)
            sst_root.attrib["uniqueCount"] = str(len(sst_strings))
            sst_bytes = ox.serialize_raw_xml(sst_root, sst_decl)
            ox.validate_xml_bytes(sst_bytes)
            modified_xl["xl/sharedStrings.xml"] = sst_bytes

        for tbl_part in matching_tbl_parts:
            troot, tdecl = ox.parse_raw_xml(zin.read(tbl_part))
            tpfx = ox.get_prefix(troot, "")
            tq = (lambda n: f"{tpfx}:{n}") if isinstance(troot.tag, str) and ":" in troot.tag else (lambda n: n)
            troot.attrib["ref"] = dim_ref
            tcols = next((ch for _, ch in ox.iter_element_children(troot) if ox.local_name(ch.tag) == "tableColumns"), None)
            if tcols is not None:
                for old_c in list(tcols):
                    tcols.remove(old_c)
                tcols.attrib["count"] = str(n_cols)
                for cid, hname in enumerate(header_names, 1):
                    tc = ET.SubElement(tcols, tq("tableColumn"))
                    tc.attrib["id"] = str(cid)
                    tc.attrib["name"] = hname
            tbytes = ox.serialize_raw_xml(troot, tdecl)
            ox.validate_xml_bytes(tbytes)
            modified_xl[tbl_part] = tbytes

        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                payload = modified_xl.get(item.filename, zin.read(item.filename))
                zi = zipfile.ZipInfo(item.filename, date_time=item.date_time)
                zi.compress_type = item.compress_type
                zi.external_attr = item.external_attr
                zout.writestr(zi, payload)

    return buf.getvalue()


def _remap_unmapped_slide_hlinks(sroot: ET.Element, dropped_rids: set[str]) -> None:
    """Clear dangling relationship IDs on a:hlinkClick and a:hlinkHover pointing to unselected slides."""
    if not dropped_rids:
        return
    s_scope = ox.build_rel_scope_map(sroot)
    for el in sroot.iter():
        if ox.local_name(el.tag) in ("hlinkClick", "hlinkHover"):
            rid_key = ox.rel_id_key(el, scope_map=s_scope)
            if rid_key and el.attrib.get(rid_key) in dropped_rids:
                del el.attrib[rid_key]
                el.attrib["action"] = "ppaction://noaction"


def _find_notes_tx_and_sample_style(
    nroot: ET.Element,
) -> Tuple[Optional[ET.Element], str, Optional[ET.Element], Optional[ET.Element]]:
    """Locate presenter notes txBody element, DrawingML prefix, and cloned sample pPr/rPr."""
    target_tx: Optional[ET.Element] = None
    fallback_tx: Optional[ET.Element] = None
    for el in nroot.iter():
        if ox.local_name(el.tag) == "sp":
            tx = next((ch for _, ch in ox.iter_element_children(el) if ox.local_name(ch.tag) == "txBody"), None)
            if tx is None:
                continue
            if fallback_tx is None:
                fallback_tx = tx
            if any(ox.local_name(ph.tag) == "ph" and ph.attrib.get("type", "") == "body" for ph in el.iter()):
                target_tx = tx
                break
    tx_el = target_tx if target_tx is not None else fallback_tx
    if tx_el is None:
        return None, "a", None, None
    drawingml_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    sample_p = next((ch for _, ch in ox.iter_element_children(tx_el) if ox.local_name(ch.tag) == "p"), None)
    a_pfx = ox.ensure_ns_prefix(nroot, tx_el, drawingml_ns, preferred_prefix="a")
    tx_ns = ox.collect_active_ns_path(nroot, tx_el) or {}
    sample_ppr = None
    sample_rpr = None
    if sample_p is not None:
        sample_p_ns = ox.collect_active_ns_path(nroot, sample_p) or {}
        for _, ch in ox.iter_element_children(sample_p):
            ln = ox.local_name(ch.tag)
            if ln == "pPr" and sample_ppr is None:
                sample_ppr = ox.clone_el(ch)
                ox.preserve_inherited_ns(sample_ppr, sample_p_ns, tx_ns)
            elif ln == "r" and sample_rpr is None:
                sample_r_ns = ox.collect_active_ns_path(nroot, ch) or {}
                for _, sub in ox.iter_element_children(ch):
                    if ox.local_name(sub.tag) == "rPr":
                        sample_rpr = ox.clone_el(sub)
                        ox.preserve_inherited_ns(sample_rpr, sample_r_ns, tx_ns)
                        break
    return tx_el, a_pfx, sample_ppr, sample_rpr


def _append_notes_para(
    tx_el: ET.Element,
    a_pfx: str,
    text: str,
    sample_ppr: Optional[ET.Element],
    sample_rpr: Optional[ET.Element],
) -> None:
    p_el = ET.SubElement(tx_el, f"{a_pfx}:p")
    if sample_ppr is not None:
        p_el.append(ox.clone_el(sample_ppr))
    r_el = ET.SubElement(p_el, f"{a_pfx}:r")
    if sample_rpr is not None:
        r_el.append(ox.clone_el(sample_rpr))
    t_el = ET.SubElement(r_el, f"{a_pfx}:t")
    t_el.text = text
    if text != text.strip():
        t_el.attrib["xml:space"] = "preserve"


def _update_or_build_notes_slide(orig_bytes: Optional[bytes], notes_text: str) -> bytes:
    """Write presenter notes into an existing notesSlide XML or build a minimal valid notesSlide XML."""
    lines = notes_text.splitlines() or [""]
    if orig_bytes is not None:
        nroot, ndecl = ox.parse_raw_xml(orig_bytes)
        tx_el, a_pfx, sample_ppr, sample_rpr = _find_notes_tx_and_sample_style(nroot)
        if tx_el is not None:
            for ch in list(tx_el):
                if ox.local_name(ch.tag) == "p":
                    tx_el.remove(ch)
            for ln in lines:
                _append_notes_para(tx_el, a_pfx, ln, sample_ppr, sample_rpr)
            out = ox.serialize_raw_xml(nroot, ndecl)
            ox.validate_xml_bytes(out)
            return out

    p_xml_lines = []
    for ln in lines:
        esc = (
            ln.replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
            .replace('"', "&quot;")
        )
        sp_attr = ' xml:space="preserve"' if ln != ln.strip() else ""
        p_xml_lines.append(f'<a:p><a:r><a:rPr lang="zh-CN" sz="1200"/><a:t{sp_attr}>{esc}</a:t></a:r></a:p>')
    raw = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:cSld><p:spTree>'
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>'
        '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
        '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>'
        + "".join(p_xml_lines)
        + "</p:txBody></p:sp>"
        "</p:spTree></p:cSld>"
        "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>"
    ).encode("utf-8")
    ox.validate_xml_bytes(raw)
    return raw


def _append_notes_citations_preserve_runs(orig_bytes: bytes, cite_tokens: List[str]) -> bytes:
    """Append missing citation tokens as a new notes paragraph while leaving all existing paragraphs & split runs intact."""
    if not cite_tokens:
        return orig_bytes
    nroot, ndecl = ox.parse_raw_xml(orig_bytes)
    tx_el, a_pfx, sample_ppr, sample_rpr = _find_notes_tx_and_sample_style(nroot)
    if tx_el is None:
        return _update_or_build_notes_slide(None, "事实依据：" + " ".join(cite_tokens))
    para_texts = [
        "".join((t.text or "") for t in p_el.iter() if ox.local_name(t.tag) == "t")
        for _, p_el in ox.iter_element_children(tx_el)
        if ox.local_name(p_el.tag) == "p"
    ]
    existing_text = "\n".join(para_texts)
    missing_cs = [c for c in cite_tokens if c not in existing_text]
    if not missing_cs:
        return orig_bytes
    _append_notes_para(tx_el, a_pfx, "事实依据：" + " ".join(missing_cs), sample_ppr, sample_rpr)
    out = ox.serialize_raw_xml(nroot, ndecl)
    ox.validate_xml_bytes(out)
    return out


def _require_scalar_text(val: Any, field_name: str) -> str:
    if val is None:
        return ""
    if isinstance(val, (dict, list, tuple)):
        raise ValueError(f"{field_name} must be scalar text, got {type(val).__name__}")
    return str(val)


def _replace_pptx_table_cell_text(sroot: ET.Element, tc_el: ET.Element, text: str) -> None:
    """Replace an <a:tc> cell's text while preserving tcPr, bodyPr, pPr, and rPr styling."""
    drawingml_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    tx_el = next((ch for _, ch in ox.iter_element_children(tc_el) if ox.local_name(ch.tag) == "txBody"), None)
    if tx_el is None:
        a_pfx = ox.ensure_ns_prefix(sroot, tc_el, drawingml_ns, preferred_prefix="a")
        tx_el = ET.Element(f"{a_pfx}:txBody")
        ET.SubElement(tx_el, f"{a_pfx}:bodyPr")
        ET.SubElement(tx_el, f"{a_pfx}:lstStyle")
        ET.SubElement(tx_el, f"{a_pfx}:p")
        tc_el.insert(0, tx_el)
    else:
        a_pfx = ox.ensure_ns_prefix(sroot, tx_el, drawingml_ns, preferred_prefix="a")

    tx_ns = ox.collect_active_ns_path(sroot, tx_el) or {}
    sample_p = next((ch for _, ch in ox.iter_element_children(tx_el) if ox.local_name(ch.tag) == "p"), None)
    sample_ppr = None
    sample_rpr = None
    if sample_p is not None:
        sample_p_ns = ox.collect_active_ns_path(sroot, sample_p) or {}
        end_para_rpr = None
        for _, ch in ox.iter_element_children(sample_p):
            ln = ox.local_name(ch.tag)
            if ln == "pPr" and sample_ppr is None:
                sample_ppr = ox.clone_el(ch)
                ox.preserve_inherited_ns(sample_ppr, sample_p_ns, tx_ns)
            elif ln == "r" and sample_rpr is None:
                sample_r_ns = ox.collect_active_ns_path(sroot, ch) or {}
                for _, sub in ox.iter_element_children(ch):
                    if ox.local_name(sub.tag) == "rPr":
                        sample_rpr = ox.clone_el(sub)
                        ox.preserve_inherited_ns(sample_rpr, sample_r_ns, tx_ns)
                        break
            elif ln == "endParaRPr" and end_para_rpr is None:
                end_para_rpr = ch
        if sample_rpr is None and end_para_rpr is not None:
            rpr_from_end = ox.clone_el(end_para_rpr)
            rpr_from_end.tag = f"{a_pfx}:rPr"
            ox.preserve_inherited_ns(rpr_from_end, sample_p_ns, tx_ns)
            sample_rpr = rpr_from_end

    for ch in list(tx_el):
        if ox.local_name(ch.tag) == "p":
            tx_el.remove(ch)

    lines = text.split("\n")
    for ln in lines:
        p_el = ET.SubElement(tx_el, f"{a_pfx}:p")
        if sample_ppr is not None:
            p_el.append(ox.clone_el(sample_ppr))
        r_el = ET.SubElement(p_el, f"{a_pfx}:r")
        if sample_rpr is not None:
            r_el.append(ox.clone_el(sample_rpr))
        t_el = ET.SubElement(r_el, f"{a_pfx}:t")
        t_el.text = ln
        if ln != ln.strip():
            t_el.attrib["xml:space"] = "preserve"


def _apply_slide_table_updates(
    sroot: ET.Element,
    src_info: Dict[str, Any],
    table_updates: List[Dict[str, Any]],
    src_num: int,
) -> int:
    """Apply structured row-list and/or sparse cell updates onto native <a:tbl> elements."""
    if not table_updates:
        return 0
    tbl_specs = list(src_info.get("tables") or [])
    by_id = {str(t.get("table_id")): t for t in tbl_specs if t.get("table_id")}

    # Resolve all target <a:tbl> elements up front before any DOM mutations.
    resolved_targets: List[Tuple[ET.Element, Dict[str, Any]]] = []
    for tu_idx, tu in enumerate(table_updates):
        if not isinstance(tu, dict):
            raise ValueError(f"table_updates[{tu_idx}] on source_slide #{src_num} must be an object")
        tbl_el: Optional[ET.Element] = None
        if tu.get("table_id"):
            tid = str(tu["table_id"])
            if tid not in by_id:
                raise ValueError(f"Table '{tid}' does not belong to source_slide #{src_num}")
            tbl_el = ox.resolve_path(sroot, by_id[tid]["tbl_path"])
        elif isinstance(tu.get("tbl_path"), list):
            tbl_el = ox.resolve_path(sroot, tu["tbl_path"])
        elif tu.get("table_index") is not None:
            ti = int(tu["table_index"])
            if ti < 0 or ti >= len(tbl_specs):
                raise ValueError(f"table_index {ti} out of range on source_slide #{src_num}")
            tbl_el = ox.resolve_path(sroot, tbl_specs[ti]["tbl_path"])
        elif len(tbl_specs) == 1:
            tbl_el = ox.resolve_path(sroot, tbl_specs[0]["tbl_path"])
        else:
            raise ValueError(
                f"table_updates[{tu_idx}] on source_slide #{src_num} requires 'table_id', 'tbl_path', or 'table_index'"
            )
        if ox.local_name(tbl_el.tag) != "tbl":
            raise ValueError(f"Resolved element for table_updates[{tu_idx}] is not <a:tbl>")
        resolved_targets.append((tbl_el, tu))

    updated_count = 0
    for tbl_el, tu in resolved_targets:
        tr_list = [el for _, el in ox.iter_element_children(tbl_el) if ox.local_name(el.tag) == "tr"]
        if not tr_list:
            raise ValueError(f"Target table on source_slide #{src_num} has no <a:tr> rows")

        if "headers" in tu and tu["headers"] is not None:
            headers = tu["headers"]
            if not isinstance(headers, list):
                raise ValueError("table_updates[].headers must be a list")
            hdr_tcs = [c for _, c in ox.iter_element_children(tr_list[0]) if ox.local_name(c.tag) == "tc"]
            if len(headers) > len(hdr_tcs):
                raise ValueError(
                    f"table_updates[].headers has {len(headers)} columns, exceeding table capacity {len(hdr_tcs)}"
                )
            for c_i, hval in enumerate(headers):
                _replace_pptx_table_cell_text(sroot, hdr_tcs[c_i], _require_scalar_text(hval, "table_updates.headers"))

        if "rows" in tu and tu["rows"] is not None:
            rows_val = tu["rows"]
            if not isinstance(rows_val, list) or any(not isinstance(r, list) for r in rows_val):
                raise ValueError("table_updates[].rows must be a list of lists")
            keep_head = int(tu.get("keep_header_rows", 1))
            keep_tail = int(tu.get("keep_tail_rows", 0))
            if keep_head < 0 or keep_tail < 0 or keep_head + keep_tail > len(tr_list):
                raise ValueError(
                    f"Invalid keep_header_rows={keep_head}/keep_tail_rows={keep_tail} for table with {len(tr_list)} rows"
                )
            default_tmpl = min(keep_head, len(tr_list) - 1)
            tmpl_pos = int(tu.get("template_row_idx", default_tmpl))
            if tmpl_pos < 0 or tmpl_pos >= len(tr_list):
                raise ValueError(f"template_row_idx {tmpl_pos} out of range for table with {len(tr_list)} rows")

            sample_tr = ox.clone_el(tr_list[tmpl_pos])
            orig_total_h = sum(int(tr.attrib.get("h", "0") or "0") for tr in tr_list)
            head_h = sum(int(tr.attrib.get("h", "0") or "0") for tr in tr_list[:keep_head])
            tail_els = [ox.clone_el(el) for el in tr_list[len(tr_list) - keep_tail:]] if keep_tail > 0 else []
            tail_h = sum(int(tr.attrib.get("h", "0") or "0") for tr in tail_els)

            sample_h = int(sample_tr.attrib.get("h", "450000") or "450000")
            avail_h = max(0, orig_total_h - head_h - tail_h)
            if rows_val and avail_h > 0 and sample_h * len(rows_val) > avail_h:
                new_row_h = max(280000, avail_h // len(rows_val))
            else:
                new_row_h = sample_h

            for old_tr in tr_list[keep_head:]:
                tbl_el.remove(old_tr)

            for rvals in rows_val:
                new_tr = ox.clone_el(sample_tr)
                if new_row_h > 0:
                    new_tr.attrib["h"] = str(new_row_h)
                tcs = [c for _, c in ox.iter_element_children(new_tr) if ox.local_name(c.tag) == "tc"]
                if len(rvals) > len(tcs):
                    raise ValueError(
                        f"table_updates[].rows entry has {len(rvals)} cells, exceeding table capacity {len(tcs)}"
                    )
                for c_i, cell_el in enumerate(tcs):
                    val_str = _require_scalar_text(rvals[c_i], "table_updates.rows.cell") if c_i < len(rvals) else ""
                    _replace_pptx_table_cell_text(sroot, cell_el, val_str)
                tbl_el.append(new_tr)
            for tail_tr in tail_els:
                tbl_el.append(tail_tr)
            tr_list = [el for _, el in ox.iter_element_children(tbl_el) if ox.local_name(el.tag) == "tr"]

        if "cells" in tu and tu["cells"] is not None:
            cells_val = tu["cells"]
            if not isinstance(cells_val, list):
                raise ValueError("table_updates[].cells must be a list")
            for c_spec in cells_val:
                if not isinstance(c_spec, dict) or "row" not in c_spec or "col" not in c_spec:
                    raise ValueError("table_updates[].cells items must include integer 'row' and 'col'")
                r_idx = int(c_spec["row"])
                c_idx = int(c_spec["col"])
                if r_idx < 0 or r_idx >= len(tr_list):
                    raise ValueError(f"table_updates cell row={r_idx} out of range (0..{len(tr_list)-1})")
                tcs = [c for _, c in ox.iter_element_children(tr_list[r_idx]) if ox.local_name(c.tag) == "tc"]
                if c_idx < 0 or c_idx >= len(tcs):
                    raise ValueError(f"table_updates cell col={c_idx} out of range (0..{len(tcs)-1})")
                val_key = "text" if "text" in c_spec else "value"
                if val_key not in c_spec:
                    raise ValueError("table_updates[].cells items require 'text' or 'value'")
                _replace_pptx_table_cell_text(sroot, tcs[c_idx], _require_scalar_text(c_spec[val_key], f"table_updates.cells.{val_key}"))

        # Keep resized table optically vertically centered within its original template slot
        new_total_h = sum(int(tr.attrib.get("h", "0") or "0") for tr in tr_list)
        if new_total_h > 0:
            parent_map = {ch: par for par in sroot.iter() for ch in par}
            cur_el: Optional[ET.Element] = tbl_el
            while cur_el is not None and ox.local_name(cur_el.tag) != "graphicFrame":
                cur_el = parent_map.get(cur_el)
            if cur_el is not None:
                for _, gf_ch in ox.iter_element_children(cur_el):
                    if ox.local_name(gf_ch.tag) == "xfrm":
                        off_el = None
                        ext_el = None
                        for _, xf_ch in ox.iter_element_children(gf_ch):
                            if ox.local_name(xf_ch.tag) == "off":
                                off_el = xf_ch
                            elif ox.local_name(xf_ch.tag) == "ext":
                                ext_el = xf_ch
                        if ext_el is not None:
                            orig_cy = int(ext_el.attrib.get("cy", "0") or "0")
                            ext_el.attrib["cy"] = str(new_total_h)
                            if off_el is not None and orig_cy > new_total_h:
                                orig_y = int(off_el.attrib.get("y", "0") or "0")
                                off_el.attrib["y"] = str(orig_y + int((orig_cy - new_total_h) * 0.46))
                        break

        updated_count += 1
    return updated_count


def extract_pptx_slide_texts(pptx_bytes: bytes) -> List[Dict[str, Any]]:
    """Extract ordered per-slide visible text, chart texts, and notesSlide texts from rendered .pptx bytes."""
    slides_out: List[Dict[str, Any]] = []
    with zipfile.ZipFile(io.BytesIO(pptx_bytes), "r") as zf:
        names_set = set(zf.namelist())
        ordered = _ordered_slide_parts(zf)
        for idx, _rid, spart in ordered:
            sroot, _ = ox.parse_raw_xml(zf.read(spart))
            para_texts: List[str] = []
            for p_el in sroot.iter():
                if ox.local_name(p_el.tag) == "p":
                    ptxt = "".join(
                        t.text or ""
                        for t in p_el.iter()
                        if ox.local_name(t.tag) == "t"
                    ).strip()
                    if ptxt:
                        para_texts.append(ptxt)

            notes_chunks: List[str] = []
            chart_chunks: List[str] = []
            has_chart = False
            rels_part = posixpath.join(posixpath.dirname(spart), "_rels", posixpath.basename(spart) + ".rels")
            if rels_part in names_set:
                sr_root, _ = ox.parse_raw_xml(zf.read(rels_part))
                for _, rel in ox.iter_element_children(sr_root):
                    if ox.local_name(rel.tag) != "Relationship" or rel.attrib.get("TargetMode") == "External":
                        continue
                    rlast = rel.attrib.get("Type", "").split("/")[-1].lower()
                    tgt = rel.attrib.get("Target", "")
                    resolved = posixpath.normpath(posixpath.join(posixpath.dirname(spart), tgt)).lstrip("/")
                    if rlast == "notesslide" and resolved in names_set:
                        nroot, _ = ox.parse_raw_xml(zf.read(resolved))
                        for p_el in nroot.iter():
                            if ox.local_name(p_el.tag) == "p":
                                ntxt = "".join(t.text or "" for t in p_el.iter() if ox.local_name(t.tag) == "t").strip()
                                if ntxt:
                                    notes_chunks.append(ntxt)
                    elif rlast == "chart" and resolved in names_set:
                        has_chart = True
                        croot, _ = ox.parse_raw_xml(zf.read(resolved))
                        for el in croot.iter():
                            ln = ox.local_name(el.tag)
                            if ln == "p":
                                p_txt = "".join(
                                    t.text or ""
                                    for t in el.iter()
                                    if ox.local_name(t.tag) == "t"
                                ).strip()
                                if p_txt:
                                    chart_chunks.append(p_txt)
                            elif ln == "v" and (el.text or "").strip():
                                chart_chunks.append(el.text.strip())

            slides_out.append({
                "slide_num": idx,
                "texts": para_texts,
                "notes_text": "\n".join(notes_chunks),
                "chart_texts": chart_chunks,
                "has_chart": has_chart,
            })
    return slides_out


def extract_pptx_master_layout_texts(pptx_bytes: bytes) -> List[str]:
    """Extract all non-empty paragraph text from retained slideMasters and slideLayouts parts."""
    texts: List[str] = []
    with zipfile.ZipFile(io.BytesIO(pptx_bytes), "r") as zf:
        for name in sorted(zf.namelist()):
            if (name.startswith("ppt/slideMasters/") or name.startswith("ppt/slideLayouts/")) and name.endswith(".xml"):
                root, _ = ox.parse_raw_xml(zf.read(name))
                for p_el in root.iter():
                    if ox.local_name(p_el.tag) == "p":
                        ptxt = "".join(
                            t.text or ""
                            for t in p_el.iter()
                            if ox.local_name(t.tag) == "t"
                        ).strip()
                        if ptxt:
                            texts.append(ptxt)
    return texts


def apply_pptx_plan_bytes(template_path: Path, plan: Dict[str, Any]) -> Tuple[bytes, Dict[str, Any]]:
    """
    Apply plan JSON onto an in-memory clone of template_path without modifying the source template.
    Reads template_path once into memory to eliminate double-read TOCTOU.
    """
    raw_bytes = template_path.read_bytes()
    return apply_pptx_plan_raw(raw_bytes, template_path, plan)


def apply_pptx_plan_raw(
    raw_bytes: bytes,
    template_path: Path,
    plan: Dict[str, Any],
) -> Tuple[bytes, Dict[str, Any]]:
    """Apply plan JSON onto already-read .pptx bytes and validate XML/ZIP integrity in memory."""
    spec = inspect_pptx_bytes(raw_bytes, template_path)
    if plan.get("expected_template_sha256") and plan["expected_template_sha256"] != spec["template_sha256"]:
        raise ValueError("Template SHA-256 mismatch against plan")

    slide_by_num = {s["slide_num"]: s for s in spec["slides"]}
    global_strip_notes = bool(plan.get("strip_notes", False))

    if "slides" in plan:
        deck_items = plan["slides"]
    else:
        global_edits = plan.get("edits", {})
        global_tables = list(plan.get("table_updates") or [])
        deck_items = []
        for s in spec["slides"]:
            s_edits = {
                sl["slot_id"]: global_edits[sl["slot_id"]]
                for sl in s["slots"]
                if sl["slot_id"] in global_edits
            }
            s_table_ids = {t.get("table_id") for t in (s.get("tables") or []) if t.get("table_id")}
            s_tables = [
                tu for tu in global_tables
                if isinstance(tu, dict) and (
                    tu.get("source_slide") == s["slide_num"]
                    or (tu.get("table_id") and tu["table_id"] in s_table_ids)
                )
            ]
            d_item: Dict[str, Any] = {"source_slide": s["slide_num"], "edits": s_edits}
            if s_tables:
                d_item["table_updates"] = s_tables
            deck_items.append(d_item)

    if not deck_items:
        raise ValueError("Plan produces 0 slides")

    # Precompute source_slide_part -> output slide part map (first occurrence wins for internal links)
    src_part_to_out: Dict[str, str] = {}
    for out_idx, item in enumerate(deck_items, 1):
        src_num = int(item["source_slide"])
        if src_num not in slide_by_num:
            raise ValueError(f"Unknown source_slide #{src_num}")
        src_part_to_out.setdefault(slide_by_num[src_num]["part"], f"ppt/slides/slide{out_idx}.xml")

    buf = io.BytesIO()
    generated_files: Dict[str, bytes] = {}

    with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf_in:
        names_set = set(zf_in.namelist())
        pres_root, pres_decl = ox.parse_raw_xml(zf_in.read("ppt/presentation.xml"))
        pres_rels_root, pres_rels_decl = ox.parse_raw_xml(zf_in.read("ppt/_rels/presentation.xml.rels"))
        ct_root, ct_decl = ox.parse_raw_xml(zf_in.read("[Content_Types].xml"))

        pres_scope = ox.build_rel_scope_map(pres_root)
        pres_rel_pfx = ox.find_rel_prefix(pres_root)
        p_pfx = ox.get_prefix(pres_root, "p")
        new_slide_entries: List[Tuple[int, str, str]] = []
        extra_chart_cts: List[str] = []
        extra_notes_cts: List[str] = []
        slide_title_texts: List[str] = []
        tables_updated_total = 0
        old_part_to_old_rid: Dict[str, str] = {}
        old_rid_to_new_rid: Dict[str, str] = {}
        chart_clone_seq = 0

        used_rids = set()
        for rel in list(pres_rels_root):
            if ox.local_name(rel.tag) != "Relationship":
                continue
            if rel.attrib.get("Type") == SLIDE_REL_TYPE:
                old_tgt = posixpath.normpath(posixpath.join("ppt", rel.attrib.get("Target", ""))).lstrip("/")
                old_rid_val = rel.attrib.get("Id", "")
                if old_tgt and old_rid_val:
                    old_part_to_old_rid[old_tgt] = old_rid_val
                pres_rels_root.remove(rel)
            else:
                rid = rel.attrib.get("Id", "")
                if rid.startswith("rId") and rid[3:].isdigit():
                    used_rids.add(int(rid[3:]))
        next_rid_num = max(used_rids, default=0) + 1

        for out_idx, item in enumerate(deck_items, 1):
            src_num = int(item["source_slide"])
            src_info = slide_by_num[src_num]
            src_part = src_info["part"]
            src_slot_map = {sl["slot_id"]: sl for sl in src_info["slots"]}
            strip_notes = global_strip_notes or bool(item.get("strip_notes", False))

            sroot, sdecl = ox.parse_raw_xml(zf_in.read(src_part))
            edits_dict = item.get("edits") or {}

            slots_per_para: Dict[Tuple[int, ...], int] = {}
            for sl in src_info["slots"]:
                pp_t = tuple(sl["p_path"])
                slots_per_para[pp_t] = slots_per_para.get(pp_t, 0) + 1

            slot_edit_pairs: List[Tuple[Dict[str, Any], str]] = []
            for sid, val in edits_dict.items():
                if sid not in src_slot_map:
                    raise ValueError(f"Slot '{sid}' does not belong to source_slide #{src_num}")
                sl = src_slot_map[sid]
                val_s = str(val)
                if "\n" in val_s and slots_per_para.get(tuple(sl["p_path"]), 1) > 1:
                    raise ValueError(
                        f"Multi-line value not supported for slot '{sid}' inside multi-slot paragraph {sl['p_path']}"
                    )
                slot_edit_pairs.append((sl, val_s))

            if item.get("clear_untouched_slots"):
                touched = set(edits_dict.keys())
                for sl in src_info["slots"]:
                    if sl["slot_id"] not in touched:
                        slot_edit_pairs.append((sl, ""))

            bound_edits = _bind_slide_slot_edits(sroot, slot_edit_pairs)
            _apply_bound_slide_edits(bound_edits)
            tables_updated_total += _apply_slide_table_updates(
                sroot, src_info, list(item.get("table_updates") or []), src_num
            )

            out_part = f"ppt/slides/slide{out_idx}.xml"
            dropped_link_rids: set[str] = set()
            plan_notes = item.get("notes")
            cite_tokens = list(dict.fromkeys(
                f"[{str(c).strip().strip('[]')}]" for c in (item.get("citations") or []) if str(c).strip()
            ))
            if not strip_notes and cite_tokens and plan_notes is not None:
                base_ns = str(plan_notes).strip()
                missing_cs = [c for c in cite_tokens if c not in base_ns]
                if missing_cs:
                    sfx = "事实依据：" + " ".join(missing_cs)
                    plan_notes = f"{base_ns}\n{sfx}".strip() if base_ns else sfx
            has_plan_notes = (plan_notes is not None and str(plan_notes) != "") or (not strip_notes and bool(cite_tokens))

            src_rels_part = posixpath.join(posixpath.dirname(src_part), "_rels", posixpath.basename(src_part) + ".rels")
            sr_root: Optional[ET.Element] = None
            sr_decl = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            handled_notes = False
            chart_upds = list(item.get("chart_updates") or [])
            if src_rels_part in names_set:
                sr_root, sr_decl = ox.parse_raw_xml(zf_in.read(src_rels_part))
                chart_rels = [
                    rel for _, rel in ox.iter_element_children(sr_root)
                    if rel.attrib.get("Type", "").split("/")[-1].lower() == "chart"
                    and rel.attrib.get("TargetMode", "") != "External"
                ]
                matched_upd_ids: set[int] = set()

                for rel in list(sr_root):
                    if ox.local_name(rel.tag) != "Relationship":
                        continue
                    rtype = rel.attrib.get("Type", "")
                    rlast = rtype.split("/")[-1].lower()
                    tmode = rel.attrib.get("TargetMode", "")
                    if rlast in ("comments", "commentauthors"):
                        sr_root.remove(rel)
                        continue
                    if rlast == "notesslide":
                        if strip_notes or tmode == "External":
                            sr_root.remove(rel)
                            continue
                        orig_npart = posixpath.normpath(posixpath.join(posixpath.dirname(src_part), rel.attrib.get("Target", ""))).lstrip("/")
                        if orig_npart not in names_set:
                            sr_root.remove(rel)
                            continue
                        new_npart = f"ppt/notesSlides/notesSlide{out_idx}.xml"
                        n_bytes = zf_in.read(orig_npart)
                        if plan_notes is not None:
                            n_bytes = _update_or_build_notes_slide(n_bytes, str(plan_notes))
                        elif cite_tokens:
                            n_bytes = _append_notes_citations_preserve_runs(n_bytes, cite_tokens)
                        ox.validate_xml_bytes(n_bytes)
                        generated_files[new_npart] = n_bytes
                        orig_nrels = posixpath.join(posixpath.dirname(orig_npart), "_rels", posixpath.basename(orig_npart) + ".rels")
                        if orig_nrels in names_set:
                            nr_root, nr_decl = ox.parse_raw_xml(zf_in.read(orig_nrels))
                            for nrel in list(nr_root):
                                if ox.local_name(nrel.tag) != "Relationship":
                                    continue
                                nlast = nrel.attrib.get("Type", "").split("/")[-1].lower()
                                if nlast == "slide" and nrel.attrib.get("TargetMode", "") != "External":
                                    nrel.attrib["Target"] = f"../slides/slide{out_idx}.xml"
                                elif nlast in ("comments", "commentauthors"):
                                    nr_root.remove(nrel)
                            nr_out = ox.serialize_raw_xml(nr_root, nr_decl)
                            ox.validate_xml_bytes(nr_out)
                            generated_files[f"ppt/notesSlides/_rels/notesSlide{out_idx}.xml.rels"] = nr_out
                        else:
                            generated_files[f"ppt/notesSlides/_rels/notesSlide{out_idx}.xml.rels"] = (
                                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" '
                                f'Target="../slides/slide{out_idx}.xml"/></Relationships>'
                            ).encode("utf-8")
                        rel.attrib["Target"] = f"../notesSlides/notesSlide{out_idx}.xml"
                        extra_notes_cts.append(f"/{new_npart}")
                        handled_notes = True
                        continue

                    if rlast == "slide" and tmode != "External":
                        orig_stgt = posixpath.normpath(posixpath.join(posixpath.dirname(src_part), rel.attrib.get("Target", ""))).lstrip("/")
                        if orig_stgt in src_part_to_out:
                            rel.attrib["Target"] = posixpath.basename(src_part_to_out[orig_stgt])
                        else:
                            rid_val = rel.attrib.get("Id", "")
                            if rid_val:
                                dropped_link_rids.add(rid_val)
                            sr_root.remove(rel)
                        continue

                    if rlast == "chart" and tmode != "External":
                        orig_ctgt = posixpath.normpath(posixpath.join(posixpath.dirname(src_part), rel.attrib["Target"])).lstrip("/")
                        rel_rid = rel.attrib.get("Id", "")
                        while True:
                            chart_clone_seq += 1
                            new_cname = f"chart_clone_{chart_clone_seq}.xml"
                            new_cpart = f"ppt/charts/{new_cname}"
                            if new_cpart not in names_set and new_cpart not in generated_files:
                                break
                        c_bytes = zf_in.read(orig_ctgt)

                        matched_idx: Optional[int] = None
                        for ui, cu in enumerate(chart_upds):
                            if cu.get("chart_rid") == rel_rid or cu.get("part") == orig_ctgt:
                                matched_idx = ui
                                break
                        if matched_idx is None and len(chart_upds) == 1 and len(chart_rels) == 1:
                            if not chart_upds[0].get("chart_rid") and not chart_upds[0].get("part"):
                                matched_idx = 0

                        final_series: Optional[List[Dict[str, Any]]] = None
                        _sheet_name = "Sheet1"
                        if matched_idx is not None:
                            matched_upd_ids.add(matched_idx)
                            c_bytes, _sheet_name, final_series = _update_chart_xml_and_collect_table(
                                c_bytes, chart_upds[matched_idx]
                            )
                        ox.validate_xml_bytes(c_bytes)
                        generated_files[new_cpart] = c_bytes

                        orig_crels = posixpath.join(posixpath.dirname(orig_ctgt), "_rels", posixpath.basename(orig_ctgt) + ".rels")
                        if orig_crels in names_set:
                            cr_root, cr_decl = ox.parse_raw_xml(zf_in.read(orig_crels))
                            for crel in list(cr_root):
                                if ox.local_name(crel.tag) != "Relationship":
                                    continue
                                ctgt = crel.attrib.get("Target", "")
                                cmode = crel.attrib.get("TargetMode", "")
                                if cmode == "External" or not ctgt:
                                    continue
                                resolved_cdep = posixpath.normpath(posixpath.join(posixpath.dirname(orig_ctgt), ctgt)).lstrip("/")
                                if resolved_cdep.startswith("ppt/embeddings/") and resolved_cdep.lower().endswith(".xlsx") and resolved_cdep in names_set:
                                    if final_series is not None:
                                        x_seq = chart_clone_seq
                                        while True:
                                            new_xname = f"chart_data_{x_seq}.xlsx"
                                            new_xpart = f"ppt/embeddings/{new_xname}"
                                            if new_xpart not in names_set and new_xpart not in generated_files:
                                                break
                                            x_seq += 1
                                        generated_files[new_xpart] = _sync_chart_xlsx(
                                            zf_in.read(resolved_cdep),
                                            final_series,
                                            sheet_name=_sheet_name,
                                        )
                                        crel.attrib["Target"] = f"../embeddings/{new_xname}"
                            cr_out = ox.serialize_raw_xml(cr_root, cr_decl)
                            ox.validate_xml_bytes(cr_out)
                            generated_files[f"ppt/charts/_rels/{new_cname}.rels"] = cr_out

                        rel.attrib["Target"] = f"../charts/{new_cname}"
                        extra_chart_cts.append(f"/{new_cpart}")

                for ui in range(len(chart_upds)):
                    if ui not in matched_upd_ids:
                        raise ValueError(
                            f"Unmatched chart_update on source_slide #{src_num}: {chart_upds[ui]}"
                        )
            elif chart_upds:
                raise ValueError(f"Unmatched chart_update on source_slide #{src_num} without relationships: {chart_upds[0]}")

            if not strip_notes and not handled_notes and has_plan_notes:
                if sr_root is None:
                    sr_root, sr_decl = ox.parse_raw_xml(
                        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'
                    )
                s_used_rids = {
                    int(rel.attrib["Id"][3:])
                    for _, rel in ox.iter_element_children(sr_root)
                    if rel.attrib.get("Id", "").startswith("rId") and rel.attrib["Id"][3:].isdigit()
                }
                n_rid = f"rId{max(s_used_rids, default=0) + 1}"
                n_rel = ET.SubElement(sr_root, "Relationship")
                n_rel.attrib["Id"] = n_rid
                n_rel.attrib["Type"] = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"
                n_rel.attrib["Target"] = f"../notesSlides/notesSlide{out_idx}.xml"
                new_npart = f"ppt/notesSlides/notesSlide{out_idx}.xml"
                effective_notes = (
                    str(plan_notes)
                    if (plan_notes is not None and str(plan_notes) != "")
                    else ("事实依据：" + " ".join(cite_tokens))
                )
                generated_files[new_npart] = _update_or_build_notes_slide(None, effective_notes)
                nm_rel = (
                    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster" '
                    'Target="../notesMasters/notesMaster1.xml"/>'
                    if "ppt/notesMasters/notesMaster1.xml" in names_set else ""
                )
                generated_files[f"ppt/notesSlides/_rels/notesSlide{out_idx}.xml.rels"] = (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" '
                    f'Target="../slides/slide{out_idx}.xml"/>{nm_rel}</Relationships>'
                ).encode("utf-8")
                extra_notes_cts.append(f"/{new_npart}")

            if sr_root is not None:
                sr_out = ox.serialize_raw_xml(sr_root, sr_decl)
                ox.validate_xml_bytes(sr_out)
                generated_files[f"ppt/slides/_rels/slide{out_idx}.xml.rels"] = sr_out

            _remap_unmapped_slide_hlinks(sroot, dropped_link_rids)
            stitle = ""
            for sp_el in sroot.iter():
                if ox.local_name(sp_el.tag) == "sp":
                    is_title_ph = any(
                        ox.local_name(ph.tag) == "ph" and ph.attrib.get("type", "") in ("title", "ctrTitle")
                        for ph in sp_el.iter()
                    )
                    if is_title_ph:
                        stitle = " ".join(
                            (t.text or "").strip() for t in sp_el.iter()
                            if ox.local_name(t.tag) == "t" and (t.text or "").strip()
                        ).strip()
                        if stitle:
                            break
            if not stitle:
                stitle = next(
                    ((t.text or "").strip() for t in sroot.iter() if ox.local_name(t.tag) == "t" and (t.text or "").strip()),
                    f"幻灯片 {out_idx}",
                )
            slide_title_texts.append(" ".join(stitle.split())[:120])

            sout = ox.serialize_raw_xml(sroot, sdecl)
            ox.validate_xml_bytes(sout)
            generated_files[out_part] = sout

            rid_str = f"rId{next_rid_num}"
            next_rid_num += 1
            if src_part in old_part_to_old_rid:
                old_rid_to_new_rid.setdefault(old_part_to_old_rid[src_part], rid_str)
            new_slide_entries.append((out_idx, rid_str, f"slides/slide{out_idx}.xml"))
            rel_el = ET.SubElement(pres_rels_root, "Relationship")
            rel_el.attrib["Id"] = rid_str
            rel_el.attrib["Type"] = SLIDE_REL_TYPE
            rel_el.attrib["Target"] = f"slides/slide{out_idx}.xml"

        # Update <p:sldIdLst> using active REL_NS prefix, declaring xmlns on sldIdLst if only local to old sldIds
        sld_id_lst = next((ch for _, ch in ox.iter_element_children(pres_root) if ox.local_name(ch.tag) == "sldIdLst"), None)
        if sld_id_lst is None:
            raise ValueError("Missing p:sldIdLst in ppt/presentation.xml")
        sldlst_pfxs = pres_scope.get(id(sld_id_lst), [])
        local_sid_pfx: Optional[str] = None
        for old_sid in list(sld_id_lst):
            for k, v in old_sid.attrib.items():
                if v == ox.REL_NS and k.startswith("xmlns:"):
                    local_sid_pfx = k.split(":", 1)[1]
                    break
            sld_id_lst.remove(old_sid)
        sld_rel_pfx = sldlst_pfxs[0] if sldlst_pfxs else (local_sid_pfx or pres_rel_pfx)
        if sld_rel_pfx not in sldlst_pfxs:
            sld_id_lst.attrib[f"xmlns:{sld_rel_pfx}"] = ox.REL_NS
        for out_num, rid_str, _ in new_slide_entries:
            sid_el = ET.SubElement(sld_id_lst, f"{p_pfx}:sldId")
            sid_el.attrib["id"] = str(255 + out_num)
            sid_el.attrib[f"{sld_rel_pfx}:id"] = rid_str

        # Remap <p:custShowLst>/<p:custShow>/<p:sldLst>/<p:sld r:id="..."/>
        for _, cs_lst in ox.iter_element_children(pres_root):
            if ox.local_name(cs_lst.tag) == "custShowLst":
                for _, cs in ox.iter_element_children(cs_lst):
                    if ox.local_name(cs.tag) == "custShow":
                        s_lst = next((x for _, x in ox.iter_element_children(cs) if ox.local_name(x.tag) == "sldLst"), None)
                        if s_lst is not None:
                            for cs_sld in list(s_lst):
                                rk = ox.rel_id_key(cs_sld, rel_pfx=pres_rel_pfx, scope_map=pres_scope)
                                old_r = cs_sld.attrib.get(rk, "") if rk else ""
                                if rk and old_r in old_rid_to_new_rid:
                                    cs_sld.attrib[rk] = old_rid_to_new_rid[old_r]
                                else:
                                    s_lst.remove(cs_sld)

        pres_out = ox.serialize_raw_xml(pres_root, pres_decl)
        pres_rels_out = ox.serialize_raw_xml(pres_rels_root, pres_rels_decl)
        ox.validate_xml_bytes(pres_out)
        ox.validate_xml_bytes(pres_rels_out)
        generated_files["ppt/presentation.xml"] = pres_out
        generated_files["ppt/_rels/presentation.xml.rels"] = pres_rels_out

        # Reachability graph from presentation + kept slides/notes/layouts/masters/charts
        reachable: set[str] = {"ppt/presentation.xml"}
        queue: List[str] = ["ppt/presentation.xml"]

        def _read_part(pname: str) -> Optional[bytes]:
            if pname in generated_files:
                return generated_files[pname]
            if pname in names_set:
                return zf_in.read(pname)
            return None

        while queue:
            cur_p = queue.pop()
            cur_dir = posixpath.dirname(cur_p)
            cur_rp = posixpath.join(cur_dir, "_rels", posixpath.basename(cur_p) + ".rels")
            rbytes = _read_part(cur_rp)
            if not rbytes:
                continue
            rr, _ = ox.parse_raw_xml(rbytes)
            for _, rel in ox.iter_element_children(rr):
                if ox.local_name(rel.tag) != "Relationship":
                    continue
                if rel.attrib.get("TargetMode") == "External":
                    continue
                tgt = rel.attrib.get("Target", "")
                if not tgt:
                    continue
                norm_t = posixpath.normpath(posixpath.join(cur_dir, tgt.split("#")[0])).lstrip("/")
                if norm_t not in reachable and (norm_t in generated_files or norm_t in names_set):
                    reachable.add(norm_t)
                    if norm_t.endswith(".xml"):
                        queue.append(norm_t)

        # Determine unreachable slide/notes/chart/xlsx parts to prune from package
        pruned_parts: set[str] = set()
        for fn in names_set:
            if re.fullmatch(r"ppt/slides/slide\d+\.xml", fn) or re.fullmatch(r"ppt/slides/_rels/slide\d+\.xml\.rels", fn):
                pruned_parts.add(fn)
            elif re.fullmatch(r"ppt/notesSlides/notesSlide\d+\.xml", fn) or re.fullmatch(r"ppt/notesSlides/_rels/notesSlide\d+\.xml\.rels", fn):
                pruned_parts.add(fn)
            elif fn.startswith("ppt/charts/") and fn.endswith(".xml") and fn not in reachable:
                pruned_parts.add(fn)
                pruned_parts.add(posixpath.join(posixpath.dirname(fn), "_rels", posixpath.basename(fn) + ".rels"))
            elif fn.startswith("ppt/embeddings/") and fn.lower().endswith(".xlsx") and fn not in reachable:
                pruned_parts.add(fn)

        # Rebuild/deduplicate [Content_Types].xml Overrides cleanly by exact PartName
        existing_override_cts: Dict[str, str] = {}
        for ov in list(ct_root):
            if ox.local_name(ov.tag) == "Override":
                pn = ov.attrib.get("PartName", "")
                ct_val = ov.attrib.get("ContentType", "")
                if pn.lstrip("/") in pruned_parts or (
                    pn.lstrip("/").startswith("ppt/slides/slide")
                ) or (
                    pn.lstrip("/").startswith("ppt/notesSlides/notesSlide")
                ):
                    ct_root.remove(ov)
                    continue
                if pn in existing_override_cts:
                    ct_root.remove(ov)
                    continue
                existing_override_cts[pn] = ct_val

        ct_pfx = ox.get_prefix(ct_root, "")
        ov_tag = f"{ct_pfx}:Override" if ct_pfx else "Override"
        for out_num, _, _ in new_slide_entries:
            pn = f"/ppt/slides/slide{out_num}.xml"
            if pn not in existing_override_cts:
                ov = ET.SubElement(ct_root, ov_tag)
                ov.attrib["PartName"] = pn
                ov.attrib["ContentType"] = SLIDE_CT
                existing_override_cts[pn] = SLIDE_CT
        for n_pn in extra_notes_cts:
            if n_pn not in existing_override_cts:
                ov = ET.SubElement(ct_root, ov_tag)
                ov.attrib["PartName"] = n_pn
                ov.attrib["ContentType"] = NOTES_CT
                existing_override_cts[n_pn] = NOTES_CT
        for c_pn in extra_chart_cts:
            if c_pn not in existing_override_cts:
                ov = ET.SubElement(ct_root, ov_tag)
                ov.attrib["PartName"] = c_pn
                ov.attrib["ContentType"] = CHART_CT
                existing_override_cts[c_pn] = CHART_CT

        # Update docProps/app.xml Slides, Notes, and HeadingPairs/TitlesOfParts
        if "docProps/app.xml" in names_set:
            aroot, adecl = ox.parse_raw_xml(zf_in.read("docProps/app.xml"))
            old_slide_title_count: Optional[int] = None
            for _, ach in ox.iter_element_children(aroot):
                aln = ox.local_name(ach.tag)
                if aln == "Slides":
                    ach.text = str(len(new_slide_entries))
                elif aln == "Notes":
                    ach.text = str(len(extra_notes_cts))
                elif aln == "HeadingPairs":
                    vec = next((v for _, v in ox.iter_element_children(ach) if ox.local_name(v.tag) == "vector"), None)
                    if vec is not None:
                        vars_list = [v for _, v in ox.iter_element_children(vec) if ox.local_name(v.tag) == "variant"]
                        for vi in range(0, len(vars_list) - 1, 2):
                            lbl_el = next((x for x in vars_list[vi].iter() if ox.local_name(x.tag) == "lpstr"), None)
                            cnt_el = next((x for x in vars_list[vi + 1].iter() if ox.local_name(x.tag) == "i4"), None)
                            if lbl_el is not None and cnt_el is not None and (lbl_el.text or "").strip() in ("幻灯片标题", "Slide Titles"):
                                if (cnt_el.text or "").isdigit():
                                    old_slide_title_count = int(cnt_el.text)
                                cnt_el.text = str(len(new_slide_entries))
                elif aln == "TitlesOfParts" and old_slide_title_count is not None:
                    vec = next((v for _, v in ox.iter_element_children(ach) if ox.local_name(v.tag) == "vector"), None)
                    if vec is not None:
                        lpstrs = [v for _, v in ox.iter_element_children(vec) if ox.local_name(v.tag) == "lpstr"]
                        prefix_len = max(0, len(lpstrs) - old_slide_title_count)
                        for old_slide_lp in lpstrs[prefix_len:]:
                            vec.remove(old_slide_lp)
                        vt_pfx = ox.get_prefix(vec, "vt")
                        for title_txt in slide_title_texts:
                            nl = ET.SubElement(vec, f"{vt_pfx}:lpstr")
                            nl.text = title_txt
                        vec.attrib["size"] = str(prefix_len + len(slide_title_texts))
            aout = ox.serialize_raw_xml(aroot, adecl)
            ox.validate_xml_bytes(aout)
            generated_files["docProps/app.xml"] = aout

        ct_out = ox.serialize_raw_xml(ct_root, ct_decl)
        ox.validate_xml_bytes(ct_out)
        generated_files["[Content_Types].xml"] = ct_out

        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf_out:
            for item in zf_in.infolist():
                fn = item.filename
                if fn in generated_files or fn in pruned_parts:
                    continue
                zi = zipfile.ZipInfo(item.filename, date_time=item.date_time)
                zi.compress_type = item.compress_type
                zi.external_attr = item.external_attr
                zf_out.writestr(zi, zf_in.read(fn))

            for fn, payload in generated_files.items():
                zi = zipfile.ZipInfo(fn)
                zi.compress_type = zipfile.ZIP_DEFLATED
                zf_out.writestr(zi, payload)

    out_bytes = buf.getvalue()
    with zipfile.ZipFile(io.BytesIO(out_bytes), "r") as zf_chk:
        assert zf_chk.testzip() is None
        chk_names = set(zf_chk.namelist())
        for fn in generated_files:
            if fn.endswith(".xml") or fn.endswith(".rels"):
                ox.validate_xml_bytes(zf_chk.read(fn))
            elif fn.endswith(".xlsx"):
                with zipfile.ZipFile(io.BytesIO(zf_chk.read(fn)), "r") as xz:
                    assert xz.testzip() is None
                    for xfn in xz.namelist():
                        if xfn.endswith(".xml") or xfn.endswith(".rels"):
                            ox.validate_xml_bytes(xz.read(xfn))
        for out_num in range(1, len(deck_items) + 1):
            for base_dir, rp in [
                ("ppt/slides", f"ppt/slides/_rels/slide{out_num}.xml.rels"),
                ("ppt/notesSlides", f"ppt/notesSlides/_rels/notesSlide{out_num}.xml.rels"),
            ]:
                if rp in chk_names:
                    rr, _ = ox.parse_raw_xml(zf_chk.read(rp))
                    for _, rel in ox.iter_element_children(rr):
                        if rel.attrib.get("TargetMode") == "External":
                            continue
                        tgt = rel.attrib.get("Target", "")
                        if not tgt:
                            continue
                        resolved = posixpath.normpath(posixpath.join(base_dir, tgt)).lstrip("/")
                        if resolved not in chk_names:
                            raise ValueError(f"Broken rel target in {rp}: {tgt} -> {resolved}")

    return out_bytes, {
        "slide_count": len(deck_items),
        "tables_updated": tables_updated_total,
        "generated_parts": sorted(generated_files.keys()),
    }


def apply_pptx_plan(template_path: Path, plan: Dict[str, Any], out_path: Path) -> Dict[str, Any]:
    """
    Apply plan JSON onto a clone of template_path without modifying the source template.
    Uses atomic exclusive file write without overwriting existing files or symlinks.
    """
    out_bytes, res = apply_pptx_plan_bytes(template_path, plan)
    ox.write_atomic_bytes(template_path, out_path, out_bytes, allow_overwrite=False)
    return {
        "output": str(out_path),
        **res,
    }


def main() -> int:
    ap = argparse.ArgumentParser(description="Pure-Python PPT (.pptx) template inspector and applier")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p_ins = sub.add_parser("inspect", help="Inspect .pptx template slides and slots")
    p_ins.add_argument("--template", required=True)
    p_ins.add_argument("--out-json", default="")

    p_app = sub.add_parser("apply", help="Clone and fill .pptx template according to JSON plan")
    p_app.add_argument("--template", required=True)
    p_app.add_argument("--plan", required=True)
    p_app.add_argument("--output", required=True)

    args = ap.parse_args()
    tpl_p = Path(args.template).expanduser().resolve()
    if args.cmd == "inspect":
        res = inspect_pptx(tpl_p)
        txt = json.dumps(res, ensure_ascii=False, indent=2)
        if args.out_json:
            ox.write_atomic_bytes(tpl_p, Path(args.out_json).expanduser(), txt.encode("utf-8"), allow_overwrite=False)
        else:
            print(txt)
        return 0

    plan = json.loads(Path(args.plan).read_text(encoding="utf-8"))
    res = apply_pptx_plan(tpl_p, plan, Path(args.output).expanduser())
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
