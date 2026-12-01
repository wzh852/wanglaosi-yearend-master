#!/usr/bin/env python3
"""
Pure-Python Word (.docx) template recognizer and applier.
Zero third-party dependencies. Never modifies the source template file.

Capabilities:
  - inspect: scans body paragraphs, tables (respecting gridSpan), headers/footers,
    sections (w:sectPr), borders (w:pBdr), split-format runs, document-level complex
    field depth, and fillable empty label-adjacent table cells.
  - apply: clones original .docx ZIP atomically via temp file, performs Expat XML edits
    for targeted slots, optional row cloning, optional safe sample paragraph cloning/deletion
    (protecting sectPr, pBdr, media, complex fields, and unmatched bookmarks),
    and verifies every modified XML part before replacing out_path.
"""

from __future__ import annotations

import argparse
import hashlib
import io
import json
import os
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


def _norm_rpr_key(r_el: ET.Element) -> str:
    """Normalize run formatting signature, ignoring Word rsid and proofing noise."""
    for _, ch in ox.iter_element_children(r_el):
        if ox.local_name(ch.tag) == "rPr":
            parts: List[str] = []
            for _, sub in ox.iter_element_children(ch):
                ln = ox.local_name(sub.tag)
                if ln in ("lang", "noProof"):
                    continue
                attrs = sorted((k, v) for k, v in sub.attrib.items() if "rsid" not in k.lower())
                parts.append(f"{ln}:{attrs}")
            return "|".join(parts)
    return ""


def _p_style_info(p_el: ET.Element) -> Dict[str, Any]:
    style = ""
    has_p_bdr = False
    has_sect_pr = False
    jc = ""
    bdr_color = ""
    for _, ch in ox.iter_element_children(p_el):
        if ox.local_name(ch.tag) == "pPr":
            for _, sub in ox.iter_element_children(ch):
                ln = ox.local_name(sub.tag)
                if ln == "pStyle":
                    style = ox.attr_local(sub, "val")
                elif ln == "pBdr":
                    has_p_bdr = True
                    for _, b in ox.iter_element_children(sub):
                        col = ox.attr_local(b, "color")
                        if col:
                            bdr_color = col
                elif ln == "sectPr":
                    has_sect_pr = True
                elif ln == "jc":
                    jc = ox.attr_local(sub, "val")
    return {
        "style": style,
        "align": jc,
        "has_pBdr": has_p_bdr,
        "pBdr_color": bdr_color,
        "has_sectPr": has_sect_pr,
    }


def _collect_run_style_summary(r_el: ET.Element) -> Dict[str, Any]:
    info: Dict[str, Any] = {}
    for _, ch in ox.iter_element_children(r_el):
        if ox.local_name(ch.tag) == "rPr":
            for _, sub in ox.iter_element_children(ch):
                ln = ox.local_name(sub.tag)
                if ln == "rFonts":
                    for key in ("eastAsia", "ascii"):
                        val = ox.attr_local(sub, key)
                        if val:
                            info[key] = val
                elif ln == "sz":
                    val = ox.attr_local(sub, "val", "0")
                    try:
                        info["sz_pt"] = round(int(val) / 2.0, 1)
                    except ValueError:
                        pass
                elif ln == "color":
                    col = ox.attr_local(sub, "val")
                    if col:
                        info["color"] = col
                elif ln == "b":
                    val = ox.attr_local(sub, "val", "1")
                    if val not in ("0", "false"):
                        info["bold"] = True
    return info


def _extract_paragraph_slots(
    p_el: ET.Element,
    part: str,
    p_path: Tuple[int, ...],
    context: Dict[str, Any],
    slots: List[Dict[str, Any]],
    counter: List[int],
    fld_state: List[int],
    allow_empty_fill: bool = False,
) -> None:
    """
    Extract editable plain-text slots from a paragraph, splitting at run formatting,
    part-wide complex field boundaries (begin..end), tabs, line breaks, hyperlinks, and AlternateContent.
    """
    cur_group: Optional[Dict[str, Any]] = None

    def flush_group() -> None:
        nonlocal cur_group
        if cur_group and (cur_group["text"] or cur_group["has_space"]):
            counter[0] += 1
            sid = f"D{counter[0]:04d}"
            slots.append({
                "slot_id": sid,
                "part": part,
                "kind": "text_leaves",
                "p_path": list(p_path),
                "leaf_paths": cur_group["leaf_paths"],
                "text": cur_group["text"],
                "run_style": cur_group["run_style"],
                "context": context,
            })
        cur_group = None

    for c_idx, ch in ox.iter_element_children(p_el):
        ln = ox.local_name(ch.tag)
        if ln == "pPr":
            continue
        if ln in ("hyperlink", "bookmarkStart", "bookmarkEnd", "AlternateContent", "smartTag", "ins", "del", "moveTo", "moveFrom", "sdt", "sdtContent"):
            flush_group()
            for sub in ch.iter():
                if ox.local_name(sub.tag) == "fldChar":
                    ftype = ox.attr_local(sub, "fldCharType")
                    if ftype == "begin":
                        fld_state[0] += 1
                    elif ftype == "end":
                        fld_state[0] = max(0, fld_state[0] - 1)
            continue
        if ln != "r":
            flush_group()
            for sub in ch.iter():
                if ox.local_name(sub.tag) == "fldChar":
                    ftype = ox.attr_local(sub, "fldCharType")
                    if ftype == "begin":
                        fld_state[0] += 1
                    elif ftype == "end":
                        fld_state[0] = max(0, fld_state[0] - 1)
            continue

        r_style_key = _norm_rpr_key(ch)
        r_path = ox.child_path(p_path, c_idx)
        for r_sub_idx, sub in ox.iter_element_children(ch):
            sln = ox.local_name(sub.tag)
            if sln == "rPr":
                continue
            if sln == "fldChar":
                ftype = ox.attr_local(sub, "fldCharType")
                if ftype == "begin":
                    flush_group()
                    fld_state[0] += 1
                elif ftype == "end":
                    fld_state[0] = max(0, fld_state[0] - 1)
                    flush_group()
                continue
            if sln in ("instrText", "delInstrText"):
                flush_group()
                continue
            if fld_state[0] > 0:
                continue
            if sln in ("br", "tab", "cr", "drawing", "pict", "AlternateContent", "sym", "object"):
                flush_group()
                continue
            if sln == "t":
                txt = sub.text or ""
                leaf_p = list(ox.child_path(r_path, r_sub_idx))
                if cur_group is not None and cur_group["r_style_key"] == r_style_key:
                    cur_group["leaf_paths"].append(leaf_p)
                    cur_group["text"] += txt
                    cur_group["has_space"] = cur_group["has_space"] or bool(txt)
                else:
                    flush_group()
                    cur_group = {
                        "r_style_key": r_style_key,
                        "run_style": _collect_run_style_summary(ch),
                        "leaf_paths": [leaf_p],
                        "text": txt,
                        "has_space": bool(txt),
                    }

    flush_group()

    # Empty styled paragraph inside fillable form table cell (e.g., PKU Thesis cover)
    if allow_empty_fill and fld_state[0] == 0 and not any(s["p_path"] == list(p_path) for s in slots):
        p_text = "".join(
            sub.text or ""
            for _, r in ox.iter_element_children(p_el) if ox.local_name(r.tag) == "r"
            for _, sub in ox.iter_element_children(r) if ox.local_name(sub.tag) == "t"
        )
        if not p_text.strip() and not any(ox.local_name(ch.tag) in ("drawing", "pict") for _, ch in ox.iter_element_children(p_el)):
            counter[0] += 1
            sid = f"D{counter[0]:04d}"
            slots.append({
                "slot_id": sid,
                "part": part,
                "kind": "empty_para_fill",
                "p_path": list(p_path),
                "leaf_paths": [],
                "text": "",
                "run_style": {},
                "context": context,
            })


def inspect_docx(docx_path: Path, include_headers: bool = True) -> Dict[str, Any]:
    raw_bytes = docx_path.read_bytes()
    return inspect_docx_bytes(raw_bytes, docx_path, include_headers=include_headers)


def inspect_docx_bytes(
    raw_bytes: bytes,
    docx_path: Path,
    include_headers: bool = True,
) -> Dict[str, Any]:
    sha = hashlib.sha256(raw_bytes).hexdigest()
    slots: List[Dict[str, Any]] = []
    counter = [0]
    structure: List[Dict[str, Any]] = []
    sections: List[Dict[str, Any]] = []

    with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
        names_set = set(zf.namelist())
        for req in ("[Content_Types].xml", "word/document.xml"):
            if req not in names_set:
                raise ValueError(f"Invalid .docx template missing '{req}' in {docx_path}")
        ct_bytes = zf.read("[Content_Types].xml")
        ox.validate_xml_bytes(ct_bytes)
        ct_root, _ = ox.parse_raw_xml(ct_bytes)
        ox.validate_opc_content_types(ct_root, docx_path)
        doc_root, _ = ox.parse_raw_xml(zf.read("word/document.xml"))
        rels_map: Dict[str, str] = {}
        if "word/_rels/document.xml.rels" in zf.namelist():
            rroot, _ = ox.parse_raw_xml(zf.read("word/_rels/document.xml.rels"))
            for _, rel in ox.iter_element_children(rroot):
                rid = rel.attrib.get("Id", "")
                if rid:
                    rels_map[rid] = rel.attrib.get("Target", "")

        doc_rel_pfx = ox.find_rel_prefix(doc_root)
        body_idx, body_el = next(
            ((idx, ch) for idx, ch in ox.iter_element_children(doc_root) if ox.local_name(ch.tag) == "body"),
            (-1, None),
        )
        if body_el is None:
            raise ValueError(f"Missing word/document.xml <w:body> in {docx_path}")
        body_path = (body_idx,)
        doc_fld_state = [0]

        for b_idx, ch in ox.iter_element_children(body_el):
            ln = ox.local_name(ch.tag)
            b_path = ox.child_path(body_path, b_idx)
            if ln == "p":
                pinfo = _p_style_info(ch)
                if pinfo["has_sectPr"]:
                    for _, sub in ox.iter_element_children(ch):
                        if ox.local_name(sub.tag) == "pPr":
                            for _, sp in ox.iter_element_children(sub):
                                if ox.local_name(sp.tag) == "sectPr":
                                    refs = [
                                        {
                                            "kind": ox.local_name(rf.tag),
                                            "type": ox.attr_local(rf, "type"),
                                            "target": rels_map.get(ox.rel_id(rf, doc_rel_pfx), ""),
                                        }
                                        for _, rf in ox.iter_element_children(sp)
                                        if ox.local_name(rf.tag).endswith("Reference")
                                    ]
                                    sections.append({"owner": "paragraph", "p_path": list(b_path), "refs": refs})
                before_cnt = len(slots)
                _extract_paragraph_slots(
                    ch,
                    "word/document.xml",
                    b_path,
                    {"block_type": "paragraph", "body_index": b_idx, **pinfo},
                    slots,
                    counter,
                    doc_fld_state,
                    allow_empty_fill=False,
                )
                p_slots = [s["slot_id"] for s in slots[before_cnt:]]
                p_text = " | ".join(s["text"] for s in slots[before_cnt:])
                structure.append({
                    "kind": "paragraph",
                    "body_index": b_idx,
                    "p_path": list(b_path),
                    "text_preview": p_text[:120],
                    "slot_ids": p_slots,
                    **pinfo,
                })
            elif ln == "tbl":
                rows_summary: List[Dict[str, Any]] = []
                for r_idx, tr in ox.iter_element_children(ch):
                    if ox.local_name(tr.tag) != "tr":
                        continue
                    tr_path = ox.child_path(b_path, r_idx)
                    row_texts: List[str] = []
                    col_cursor = 1
                    row_cells_meta: List[Dict[str, Any]] = []
                    for tc_idx, tc in ox.iter_element_children(tr):
                        if ox.local_name(tc.tag) != "tc":
                            continue
                        tc_path = ox.child_path(tr_path, tc_idx)
                        grid_span = 1
                        for _, sub in ox.iter_element_children(tc):
                            if ox.local_name(sub.tag) == "tcPr":
                                for _, gs in ox.iter_element_children(sub):
                                    if ox.local_name(gs.tag) == "gridSpan":
                                        try:
                                            grid_span = int(ox.attr_local(gs, "val", "1"))
                                        except ValueError:
                                            grid_span = 1
                        cell_txt = "".join(
                            t.text or ""
                            for _, sub_p in ox.iter_element_children(tc) if ox.local_name(sub_p.tag) == "p"
                            for _, r in ox.iter_element_children(sub_p) if ox.local_name(r.tag) == "r"
                            for _, t in ox.iter_element_children(r) if ox.local_name(t.tag) == "t"
                        )
                        row_texts.append(cell_txt.strip())
                        row_cells_meta.append({
                            "tc_idx": tc_idx,
                            "tc_path": list(tc_path),
                            "col_start": col_cursor,
                            "grid_span": grid_span,
                            "text": cell_txt.strip(),
                        })
                        col_cursor += grid_span

                    row_has_label = any(bool(t) for t in row_texts)
                    row_slot_ids: List[str] = []
                    for cm in row_cells_meta:
                        tc_el = ox.resolve_path(doc_root, cm["tc_path"])
                        label_hint = " / ".join(t[:24] for t in row_texts if t)
                        p_children = [(pi, pe) for pi, pe in ox.iter_element_children(tc_el) if ox.local_name(pe.tag) == "p"]
                        for p_pos, (p_idx, p_el) in enumerate(p_children):
                            is_last_empty = row_has_label and not cm["text"] and p_pos == len(p_children) - 1
                            before_c = len(slots)
                            _extract_paragraph_slots(
                                p_el,
                                "word/document.xml",
                                ox.child_path(tuple(cm["tc_path"]), p_idx),
                                {
                                    "block_type": "table_cell",
                                    "table_index": b_idx,
                                    "row_idx": r_idx,
                                    "col_start": cm["col_start"],
                                    "grid_span": cm["grid_span"],
                                    "row_labels": label_hint,
                                },
                                slots,
                                counter,
                                doc_fld_state,
                                allow_empty_fill=is_last_empty,
                            )
                            row_slot_ids.extend(s["slot_id"] for s in slots[before_c:])
                    rows_summary.append({
                        "tr_idx": r_idx,
                        "tr_path": list(tr_path),
                        "cells_preview": [t[:40] for t in row_texts],
                        "slot_ids": row_slot_ids,
                    })
                structure.append({
                    "kind": "table",
                    "body_index": b_idx,
                    "tbl_path": list(b_path),
                    "row_count": len(rows_summary),
                    "rows": rows_summary,
                })
            elif ln == "sectPr":
                refs = [
                    {
                        "kind": ox.local_name(rf.tag),
                        "type": ox.attr_local(rf, "type"),
                        "target": rels_map.get(ox.rel_id(rf, doc_rel_pfx), ""),
                    }
                    for _, rf in ox.iter_element_children(ch)
                    if ox.local_name(rf.tag).endswith("Reference")
                ]
                sections.append({"owner": "body", "refs": refs})
            else:
                # Keep document-level complex field state synced across block wrappers (w:sdt, customXml, w:ins, etc.)
                for el in ch.iter():
                    if ox.local_name(el.tag) == "fldChar":
                        ft = ox.attr_local(el, "fldCharType")
                        if ft == "begin":
                            doc_fld_state[0] += 1
                        elif ft == "end":
                            doc_fld_state[0] = max(0, doc_fld_state[0] - 1)

        if include_headers:
            for pname in sorted(zf.namelist()):
                if not re.fullmatch(r"word/(header|footer)\d+\.xml", pname):
                    continue
                hf_fld_state = [0]
                hroot, _ = ox.parse_raw_xml(zf.read(pname))
                for h_idx, ch in ox.iter_element_children(hroot):
                    if ox.local_name(ch.tag) == "p":
                        _extract_paragraph_slots(
                            ch,
                            pname,
                            (h_idx,),
                            {"block_type": "header_footer", "part": pname},
                            slots,
                            counter,
                            hf_fld_state,
                            allow_empty_fill=False,
                        )
                    elif ox.local_name(ch.tag) == "tbl":
                        for r_idx, tr in ox.iter_element_children(ch):
                            if ox.local_name(tr.tag) != "tr":
                                continue
                            for tc_idx, tc in ox.iter_element_children(tr):
                                if ox.local_name(tc.tag) != "tc":
                                    continue
                                for p_idx, p_el in ox.iter_element_children(tc):
                                    if ox.local_name(p_el.tag) == "p":
                                        _extract_paragraph_slots(
                                            p_el,
                                            pname,
                                            (h_idx, r_idx, tc_idx, p_idx),
                                            {"block_type": "header_footer_table", "part": pname},
                                            slots,
                                            counter,
                                            hf_fld_state,
                                        )

    return {
        "kind": "docx",
        "template_path": str(docx_path),
        "template_sha256": sha,
        "sections": sections,
        "structure": structure,
        "slot_count": len(slots),
        "slots": slots,
    }


def _set_paragraph_slot_value(root: ET.Element, slot: Dict[str, Any], value: str) -> None:
    if slot["kind"] == "text_leaves":
        leaf_paths = slot["leaf_paths"]
        if not leaf_paths:
            raise ValueError(f"Slot {slot['slot_id']} has no leaf paths")
        first_t = ox.resolve_path(root, leaf_paths[0])
        first_t.text = value
        if value != value.strip() or ("\t" in value):
            first_t.attrib["xml:space"] = "preserve"
        for extra_p in leaf_paths[1:]:
            extra_t = ox.resolve_path(root, extra_p)
            extra_t.text = ""
        return

    if slot["kind"] == "empty_para_fill":
        p_el = ox.resolve_path(root, slot["p_path"])
        w_pfx = ox.get_prefix(p_el, "w")
        p_rpr = None
        for _, ch in ox.iter_element_children(p_el):
            if ox.local_name(ch.tag) == "pPr":
                for _, sub in ox.iter_element_children(ch):
                    if ox.local_name(sub.tag) == "rPr":
                        p_rpr = ox.clone_el(sub)
                        break
        new_r = ET.Element(f"{w_pfx}:r")
        if p_rpr is not None:
            new_r.append(p_rpr)
        new_t = ET.SubElement(new_r, f"{w_pfx}:t")
        new_t.text = value
        if value != value.strip():
            new_t.attrib["xml:space"] = "preserve"
        p_el.append(new_r)
        return

    raise ValueError(f"Unsupported slot kind: {slot['kind']}")


def _replace_cell_text_preserving_style(tc_el: ET.Element, value: str) -> None:
    """Replace first text run inside a table cell's first paragraph, clearing extra text runs."""
    p_list = [ch for _, ch in ox.iter_element_children(tc_el) if ox.local_name(ch.tag) == "p"]
    if not p_list:
        return
    p0 = p_list[0]
    w_pfx = ox.get_prefix(p0, "w")
    t_nodes = [
        sub
        for _, r in ox.iter_element_children(p0) if ox.local_name(r.tag) == "r"
        for _, sub in ox.iter_element_children(r) if ox.local_name(sub.tag) == "t"
    ]
    if t_nodes:
        t_nodes[0].text = value
        if value != value.strip():
            t_nodes[0].attrib["xml:space"] = "preserve"
        for extra in t_nodes[1:]:
            extra.text = ""
    else:
        p_rpr = None
        for _, ch in ox.iter_element_children(p0):
            if ox.local_name(ch.tag) == "pPr":
                for _, sub in ox.iter_element_children(ch):
                    if ox.local_name(sub.tag) == "rPr":
                        p_rpr = ox.clone_el(sub)
                        break
        new_r = ET.Element(f"{w_pfx}:r")
        if p_rpr is not None:
            new_r.append(p_rpr)
        new_t = ET.SubElement(new_r, f"{w_pfx}:t")
        new_t.text = value
        if value != value.strip():
            new_t.attrib["xml:space"] = "preserve"
        p0.append(new_r)
    for extra_p in p_list[1:]:
        for _, r in ox.iter_element_children(extra_p):
            if ox.local_name(r.tag) == "r":
                for _, sub in ox.iter_element_children(r):
                    if ox.local_name(sub.tag) == "t":
                        sub.text = ""


def _set_paragraph_runs_simple(p_el: ET.Element, value: str) -> None:
    """Set plain text on a freshly cloned paragraph, preserving first run rPr or pPr/rPr."""
    w_pfx = ox.get_prefix(p_el, "w")
    t_nodes = [
        sub
        for _, r in ox.iter_element_children(p_el) if ox.local_name(r.tag) == "r"
        for _, sub in ox.iter_element_children(r) if ox.local_name(sub.tag) == "t"
    ]
    if t_nodes:
        t_nodes[0].text = value
        if value != value.strip():
            t_nodes[0].attrib["xml:space"] = "preserve"
        for extra in t_nodes[1:]:
            extra.text = ""
    else:
        new_r = ET.Element(f"{w_pfx}:r")
        new_t = ET.SubElement(new_r, f"{w_pfx}:t")
        new_t.text = value
        if value != value.strip():
            new_t.attrib["xml:space"] = "preserve"
        p_el.append(new_r)


def _para_structural_flags(p_el: ET.Element) -> Dict[str, Any]:
    """Detect fields and bookmark boundaries inside a paragraph before structural cloning/deleting."""
    has_field = False
    bm_starts: List[Tuple[str, str]] = []
    bm_ends: List[str] = []
    for el in p_el.iter():
        ln = ox.local_name(el.tag)
        if ln in ("fldChar", "instrText", "delInstrText", "fldSimple"):
            has_field = True
        elif ln == "bookmarkStart":
            bm_starts.append((ox.attr_local(el, "id"), ox.attr_local(el, "name")))
        elif ln == "bookmarkEnd":
            bm_ends.append(ox.attr_local(el, "id"))
    start_ids = {bid for bid, _ in bm_starts if bid}
    end_ids = {bid for bid in bm_ends if bid}
    named_ref_bms = [name for _, name in bm_starts if name and name != "_GoBack"]
    return {
        "has_field": has_field,
        "unmatched_bookmark": start_ids != end_ids,
        "has_named_bookmark": bool(named_ref_bms),
    }


def _compute_body_field_unsafe(body_el: ET.Element) -> set[int]:
    """
    Scan ALL body elements (p, tbl, sdt, customXml, ins, etc.) in exact document order
    to find all body indices that contain field markers OR fall inside a cross-paragraph
    complex field span (begin .. end).
    """
    unsafe: set[int] = set()
    fld_depth = 0
    for b_idx, ch in ox.iter_element_children(body_el):
        if ox.local_name(ch.tag) == "sectPr":
            continue
        entered_in_field = fld_depth > 0
        saw_field_node = False
        for el in ch.iter():
            ln = ox.local_name(el.tag)
            if ln in ("fldChar", "instrText", "delInstrText", "fldSimple"):
                saw_field_node = True
                if ln == "fldChar":
                    ft = ox.attr_local(el, "fldCharType")
                    if ft == "begin":
                        fld_depth += 1
                    elif ft == "end":
                        fld_depth = max(0, fld_depth - 1)
        if entered_in_field or saw_field_node or fld_depth > 0:
            unsafe.add(b_idx)
    return unsafe


def _reassign_para_ids(el: ET.Element, used_para_ids: set[str], counter: List[int]) -> None:
    """Assign fresh unique 8-hex-digit <0x80000000 paraId attributes on cloned paragraphs."""
    for node in el.iter():
        for ak in list(node.attrib.keys()):
            if ox.local_name(ak) == "paraId":
                while True:
                    counter[0] += 1
                    cand = f"{(0x10000000 + counter[0]) & 0x7FFFFFFF:08X}"
                    if cand not in used_para_ids:
                        used_para_ids.add(cand)
                        node.attrib[ak] = cand
                        break


def _strip_bookmarks_and_sectpr(el: ET.Element) -> None:
    """Remove inline sectPr and any bookmarkStart/bookmarkEnd from a cloned paragraph."""
    for parent in list(el.iter()):
        for ch in list(parent):
            ln = ox.local_name(ch.tag)
            if ln in ("bookmarkStart", "bookmarkEnd"):
                parent.remove(ch)
            elif ln == "pPr":
                for sp in list(ch):
                    if ox.local_name(sp.tag) == "sectPr":
                        ch.remove(sp)


_DOCX_SKIP_SUBTREES = frozenset({"del", "delText", "instrText", "delInstrText", "moveFrom", "moveFromRangeStart"})


def _tr_is_deleted(tr_el: ET.Element) -> bool:
    for _, ch in ox.iter_element_children(tr_el):
        if ox.local_name(ch.tag) == "trPr":
            for _, sub in ox.iter_element_children(ch):
                if ox.local_name(sub.tag) == "del":
                    return True
    return False


def _collect_active_word_text(node: ET.Element, out: List[str]) -> None:
    """Recursively collect active visible <w:t> text, skipping deleted rows/revisions and field codes."""
    ln = ox.local_name(node.tag)
    if ln in _DOCX_SKIP_SUBTREES:
        return
    if ln == "tr" and _tr_is_deleted(node):
        return
    if ln in ("br", "cr"):
        out.append("\n")
        return
    if ln == "tab":
        out.append("\t")
        return
    if ln == "t" and node.text:
        out.append(node.text)
        return
    for ch in node:
        _collect_active_word_text(ch, out)


def _walk_docx_active_paragraphs(node: ET.Element, chunks: List[str]) -> None:
    """Top-down traversal avoiding deleted table rows and nested <w:p> inside <w:del>."""
    ln = ox.local_name(node.tag)
    if ln in _DOCX_SKIP_SUBTREES:
        return
    if ln == "tr" and _tr_is_deleted(node):
        return
    if ln == "p":
        parts: List[str] = []
        _collect_active_word_text(node, parts)
        ptxt = "".join(parts)
        if ptxt:
            chunks.append(ptxt)
        return
    for ch in node:
        _walk_docx_active_paragraphs(ch, chunks)


def extract_docx_visible_text(docx_bytes: bytes) -> str:
    """Extract active visible Word text across document.xml, headers, footers, footnotes, and endnotes."""
    chunks: List[str] = []
    with zipfile.ZipFile(io.BytesIO(docx_bytes), "r") as zf:
        names = set(zf.namelist())
        part_names = ["word/document.xml"] + sorted(
            n for n in names
            if (
                n.startswith("word/header")
                or n.startswith("word/footer")
                or n in ("word/footnotes.xml", "word/endnotes.xml")
            )
            and n.endswith(".xml")
        )
        for pname in part_names:
            if pname not in names:
                continue
            root, _ = ox.parse_raw_xml(zf.read(pname))
            _walk_docx_active_paragraphs(root, chunks)
    return "\n".join(chunks)


def _require_scalar_text(val: Any, label: str) -> str:
    if val is None or isinstance(val, (dict, list)):
        raise ValueError(f"{label} must be a non-null scalar value, not {type(val).__name__}")
    return str(val)


def _parse_toc_replacements(raw_toc: Any) -> List[Tuple[str, str]]:
    toc_reps: List[Tuple[str, str]] = []
    if raw_toc is None:
        return toc_reps
    if isinstance(raw_toc, dict):
        for k, v in raw_toc.items():
            old_s = _require_scalar_text(k, "toc_text_replacements.key")
            new_s = _require_scalar_text(v, "toc_text_replacements.value")
            if not old_s:
                raise ValueError("toc_text_replacements keys must be non-empty")
            toc_reps.append((old_s, new_s))
        return toc_reps
    if isinstance(raw_toc, list):
        for pair in raw_toc:
            if not isinstance(pair, (list, tuple)) or len(pair) != 2:
                raise ValueError("toc_text_replacements list items must be 2-element [old, new] pairs")
            old_s = _require_scalar_text(pair[0], "toc_text_replacements.key")
            new_s = _require_scalar_text(pair[1], "toc_text_replacements.value")
            if not old_s:
                raise ValueError("toc_text_replacements keys must be non-empty")
            toc_reps.append((old_s, new_s))
        return toc_reps
    raise ValueError("toc_text_replacements must be an object or a list of [old, new] pairs")


def apply_docx_plan_bytes(template_path: Path, plan: Dict[str, Any]) -> Tuple[bytes, Dict[str, Any]]:
    """
    Apply plan JSON onto an in-memory clone of template_path without modifying the original template.
    Reads template_path once into memory to eliminate double-read TOCTOU.
    """
    raw_bytes = template_path.read_bytes()
    return apply_docx_plan_raw(raw_bytes, template_path, plan)


def apply_docx_plan_raw(
    raw_bytes: bytes,
    template_path: Path,
    plan: Dict[str, Any],
) -> Tuple[bytes, Dict[str, Any]]:
    """Apply plan JSON onto already-read template bytes and validate XML/ZIP integrity in memory."""
    spec = inspect_docx_bytes(raw_bytes, template_path)
    if "expected_template_sha256" in plan:
        if not isinstance(plan["expected_template_sha256"], str):
            raise ValueError("expected_template_sha256 must be a string")
        if plan["expected_template_sha256"] and plan["expected_template_sha256"] != spec["template_sha256"]:
            raise ValueError("Template SHA-256 mismatch against plan")

    if "edits" in plan and plan["edits"] is None:
        raise ValueError("edits must be a list")
    edits_raw = plan.get("edits", [])
    if not isinstance(edits_raw, list):
        raise ValueError("edits must be a list")
    if "table_updates" in plan and plan["table_updates"] is None:
        raise ValueError("table_updates must be a list")
    table_updates_raw = plan.get("table_updates", [])
    if not isinstance(table_updates_raw, list):
        raise ValueError("table_updates must be a list")
    for tu in table_updates_raw:
        if not isinstance(tu, dict):
            raise ValueError("table_updates items must be objects")
        for idx_field in ("template_row_idx", "keep_header_rows", "keep_tail_rows"):
            if idx_field in tu and (type(tu[idx_field]) is not int or tu[idx_field] < 0):
                raise ValueError(f"table_updates.{idx_field} must be a non-negative integer")
        if "rows" in tu and tu["rows"] is None:
            raise ValueError("table_updates[].rows must be a list of lists")
        rows_val = tu.get("rows", [])
        if not isinstance(rows_val, list) or any(not isinstance(r, list) for r in rows_val):
            raise ValueError("table_updates[].rows must be a list of lists")
        for r in rows_val:
            for cell in r:
                _require_scalar_text(cell, "table_updates[].rows.cell")
    if "append_before_body_index" in plan:
        app_raw = plan["append_before_body_index"]
        if not isinstance(app_raw, dict):
            raise ValueError("append_before_body_index must be an object")
        if "items" in app_raw and app_raw["items"] is None:
            raise ValueError("append_before_body_index.items must be a list")
        if not isinstance(app_raw.get("items", []), list):
            raise ValueError("append_before_body_index.items must be a list")
        if "anchor_body_index" not in app_raw or type(app_raw["anchor_body_index"]) is not int or app_raw["anchor_body_index"] < 0:
            raise ValueError("append_before_body_index.anchor_body_index must be a non-negative integer")
        for it in app_raw.get("items", []):
            if not isinstance(it, dict):
                raise ValueError("append_before_body_index items must be objects")
            if "clone_body_index" not in it or type(it["clone_body_index"]) is not int or it["clone_body_index"] < 0:
                raise ValueError("append_before_body_index.items[].clone_body_index must be a non-negative integer")
            if "runs" in it:
                if not isinstance(it["runs"], list):
                    raise ValueError("append_before_body_index.items[].runs must be a list")
                for rv in it["runs"]:
                    _require_scalar_text(rv, "append_before_body_index.items[].runs")
            else:
                val_key = "text" if "text" in it else "value"
                if val_key not in it:
                    raise ValueError("append_before_body_index items require 'text', 'value', or 'runs'")
                _require_scalar_text(it[val_key], f"append_before_body_index.{val_key}")
    if "delete_body_indices" in plan:
        del_raw_check = plan["delete_body_indices"]
        if not isinstance(del_raw_check, list) or any(type(x) is not int or x < 0 for x in del_raw_check):
            raise ValueError("delete_body_indices must be a list of valid non-negative integers")
    if "toc_text_replacements" in plan and plan["toc_text_replacements"] is None:
        raise ValueError("toc_text_replacements must not be null")
    toc_reps = _parse_toc_replacements(plan.get("toc_text_replacements"))

    slot_map = {s["slot_id"]: s for s in spec["slots"]}
    edits_by_part: Dict[str, List[Tuple[Dict[str, Any], str]]] = {}
    for ed in edits_raw:
        if not isinstance(ed, dict):
            raise ValueError("edits items must be objects")
        sid = ed["slot_id"]
        val = _require_scalar_text(ed["value"], f"edits[{sid}].value")
        if sid not in slot_map:
            raise ValueError(f"Unknown slot_id '{sid}' for {template_path.name}")
        if "\n" in val:
            raise ValueError(f"Multi-line value not supported directly in single-line slot '{sid}'")
        sl = slot_map[sid]
        edits_by_part.setdefault(sl["part"], []).append((sl, val))

    modified_parts: Dict[str, bytes] = {}
    buf = io.BytesIO()

    with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf_in:
        doc_bytes = zf_in.read("word/document.xml")
        doc_root, doc_decl = ox.parse_raw_xml(doc_bytes)
        need_save_doc = False

        # 1. Apply slot edits in document.xml and headers/footers
        for part, pairs in edits_by_part.items():
            if part == "word/document.xml":
                for sl, val in pairs:
                    _set_paragraph_slot_value(doc_root, sl, val)
                need_save_doc = True
            else:
                proot, pdecl = ox.parse_raw_xml(zf_in.read(part))
                for sl, val in pairs:
                    _set_paragraph_slot_value(proot, sl, val)
                pout = ox.serialize_raw_xml(proot, pdecl)
                ox.validate_xml_bytes(pout)
                modified_parts[part] = pout

        used_para_ids = {
            av
            for node in doc_root.iter()
            for ak, av in node.attrib.items()
            if ox.local_name(ak) == "paraId" and av
        }
        para_id_counter = [0x4000]

        # 2. Apply structured table row clones/updates cleanly
        for tu in plan.get("table_updates", []):
            tbl_el = ox.resolve_path(doc_root, tu["tbl_path"])
            tr_positions = [(i, el) for i, el in ox.iter_element_children(tbl_el) if ox.local_name(el.tag) == "tr"]
            tmpl_pos = int(tu.get("template_row_idx", 1))
            keep_head = int(tu.get("keep_header_rows", 1))
            keep_tail = int(tu.get("keep_tail_rows", 0))
            if tmpl_pos >= len(tr_positions):
                raise ValueError(f"template_row_idx {tmpl_pos} out of range for table")
            sample_tr = ox.clone_el(tr_positions[tmpl_pos][1])

            tail_els = [ox.clone_el(el) for _, el in tr_positions[len(tr_positions) - keep_tail:]] if keep_tail > 0 else []
            for _, old_tr in tr_positions[keep_head:]:
                tbl_el.remove(old_tr)

            for rvals in tu.get("rows", []):
                new_tr = ox.clone_el(sample_tr)
                _reassign_para_ids(new_tr, used_para_ids, para_id_counter)
                tcs = [c for _, c in ox.iter_element_children(new_tr) if ox.local_name(c.tag) == "tc"]
                for idx_c, val in enumerate(rvals):
                    if idx_c < len(tcs):
                        _replace_cell_text_preserving_style(tcs[idx_c], _require_scalar_text(val, "table_updates.cell"))
                tbl_el.append(new_tr)
            for tail_tr in tail_els:
                tbl_el.append(tail_tr)
            need_save_doc = True

        # 3. Structural append/delete on body (using body element indices before mutation)
        body_el = next(ch for _, ch in ox.iter_element_children(doc_root) if ox.local_name(ch.tag) == "body")
        body_children_snapshot = list(body_el)
        unsafe_field_indices = _compute_body_field_unsafe(body_el)

        append_spec = plan.get("append_before_body_index")
        if append_spec:
            raw_anchor = append_spec["anchor_body_index"]
            if type(raw_anchor) is not int or not (0 <= raw_anchor < len(body_children_snapshot)):
                raise ValueError(f"anchor_body_index must be a valid non-negative index, got {raw_anchor!r}")
            anchor_el = body_children_snapshot[raw_anchor]
            for item in append_spec.get("items", []):
                src_idx = item["clone_body_index"]
                if type(src_idx) is not int or not (0 <= src_idx < len(body_children_snapshot)):
                    raise ValueError(f"clone_body_index must be a valid non-negative index, got {src_idx!r}")
                src_flags = _para_structural_flags(body_children_snapshot[src_idx])
                if src_flags["has_field"] or src_idx in unsafe_field_indices:
                    raise ValueError(f"Refusing to clone structural paragraph #{src_idx} inside/containing field")
                tmpl_el = ox.clone_el(body_children_snapshot[src_idx])
                _strip_bookmarks_and_sectpr(tmpl_el)
                _reassign_para_ids(tmpl_el, used_para_ids, para_id_counter)
                if "runs" in item:
                    r_nodes = [r for _, r in ox.iter_element_children(tmpl_el) if ox.local_name(r.tag) == "r"]
                    for r_idx_i, rtxt in enumerate(item["runs"]):
                        if r_idx_i < len(r_nodes):
                            tnodes = [s for _, s in ox.iter_element_children(r_nodes[r_idx_i]) if ox.local_name(s.tag) == "t"]
                            if tnodes:
                                tnodes[0].text = _require_scalar_text(rtxt, "append_before_body_index.runs")
                                for ex in tnodes[1:]:
                                    ex.text = ""
                else:
                    val_key = "text" if "text" in item else "value"
                    _set_paragraph_runs_simple(tmpl_el, _require_scalar_text(item[val_key], f"append_before_body_index.{val_key}"))
                cur_pos = list(body_el).index(anchor_el)
                body_el.insert(cur_pos, tmpl_el)
            need_save_doc = True

        del_indices_raw = plan.get("delete_body_indices", [])
        if not isinstance(del_indices_raw, list) or any(
            type(x) is not int or not (0 <= x < len(body_children_snapshot))
            for x in del_indices_raw
        ):
            raise ValueError("delete_body_indices must be a list of valid non-negative integers")
        for del_idx in sorted(del_indices_raw, reverse=True):
            target_el = body_children_snapshot[del_idx]
            if ox.local_name(target_el.tag) != "p":
                raise ValueError(f"Refusing to delete non-paragraph body element #{del_idx}")
            pinfo = _p_style_info(target_el)
            sflags = _para_structural_flags(target_el)
            has_media = any(ox.local_name(el.tag) in ("drawing", "pict") for el in target_el.iter())
            if (
                pinfo["has_sectPr"]
                or pinfo["has_pBdr"]
                or has_media
                or sflags["has_field"]
                or (del_idx in unsafe_field_indices)
                or sflags["unmatched_bookmark"]
                or sflags["has_named_bookmark"]
            ):
                raise ValueError(
                    f"Refusing to delete structural/referenced paragraph #{del_idx} "
                    f"(sectPr/pBdr/media/field/bookmark)"
                )
            if target_el in list(body_el):
                body_el.remove(target_el)
            need_save_doc = True

        if toc_reps:
            fld_depth = 0
            for el in doc_root.iter():
                ln = ox.local_name(el.tag)
                if ln == "fldChar":
                    ft = ox.attr_local(el, "fldCharType")
                    if ft == "begin":
                        fld_depth += 1
                    elif ft == "end":
                        fld_depth = max(0, fld_depth - 1)
                elif ln == "t" and fld_depth > 0 and el.text:
                    txt = el.text
                    for old_s, new_s in toc_reps:
                        if old_s in txt:
                            txt = txt.replace(old_s, new_s)
                    if txt != el.text:
                        el.text = txt
                        need_save_doc = True

        if need_save_doc:
            doc_out = ox.serialize_raw_xml(doc_root, doc_decl)
            ox.validate_xml_bytes(doc_out)
            modified_parts["word/document.xml"] = doc_out

        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf_out:
            for item in zf_in.infolist():
                payload = modified_parts.get(item.filename, zf_in.read(item.filename))
                zi = zipfile.ZipInfo(item.filename, date_time=item.date_time)
                zi.compress_type = item.compress_type
                zi.external_attr = item.external_attr
                zf_out.writestr(zi, payload)

    out_bytes = buf.getvalue()
    with zipfile.ZipFile(io.BytesIO(out_bytes), "r") as zf_chk:
        assert zf_chk.testzip() is None
        for pname in modified_parts:
            ox.validate_xml_bytes(zf_chk.read(pname))

    return out_bytes, {
        "applied_edits": len(plan.get("edits", [])),
        "modified_parts": sorted(modified_parts.keys()),
    }


def apply_docx_plan(template_path: Path, plan: Dict[str, Any], out_path: Path) -> Dict[str, Any]:
    """
    Apply plan JSON onto a clone of template_path without modifying the original template.
    Uses atomic exclusive file write without overwriting existing files or symlinks.
    """
    out_bytes, res = apply_docx_plan_bytes(template_path, plan)
    ox.write_atomic_bytes(template_path, out_path, out_bytes, allow_overwrite=False)
    return {
        "output": str(out_path),
        **res,
    }


def _iter_active_para_t_segments(p_el: ET.Element) -> List[List[ET.Element]]:
    """
    Collect active visible <w:t> elements grouped by inline breaks (<w:br/>, <w:cr/>, <w:tab/>),
    skipping deleted nodes and complex/simple field instruction regions.
    """
    segments: List[List[ET.Element]] = [[]]
    in_instr = False

    def _walk(node: ET.Element) -> None:
        nonlocal in_instr
        ln = ox.local_name(node.tag)
        if ln in _DOCX_SKIP_SUBTREES:
            return
        if ln == "tr" and _tr_is_deleted(node):
            return
        if ln in ("br", "cr", "tab", "drawing", "pict", "object"):
            if segments[-1]:
                segments.append([])
            return
        if ln == "fldChar":
            ft = ox.attr_local(node, "fldCharType")
            if ft == "begin":
                in_instr = True
            elif ft in ("separate", "end"):
                in_instr = False
            if segments[-1]:
                segments.append([])
            return
        if ln == "t" and not in_instr:
            segments[-1].append(node)
            return
        for ch in node:
            _walk(ch)

    _walk(p_el)
    return [seg for seg in segments if seg]


def _is_section_heading_para(p_el: ET.Element) -> bool:
    for _, ch in ox.iter_element_children(p_el):
        if ox.local_name(ch.tag) == "pPr":
            for _, sub in ox.iter_element_children(ch):
                sln = ox.local_name(sub.tag)
                if sln == "pStyle":
                    sv = str(ox.attr_local(sub, "val") or "").lower()
                    if any(k in sv for k in ("heading1", "heading2", "heading 1", "heading 2", "标题1", "标题2", "title")) or sv in ("1", "2"):
                        return True
                elif sln == "outlineLvl":
                    ov = str(ox.attr_local(sub, "val") or "")
                    if ov in ("0", "1"):
                        return True
    return False


def _iter_active_paragraphs(node: ET.Element):
    """Yield active <w:p> elements recursively, skipping deleted rows and OOXML skip subtrees."""
    ln = ox.local_name(node.tag)
    if ln in _DOCX_SKIP_SUBTREES:
        return
    if ln == "tr" and _tr_is_deleted(node):
        return
    if ln == "p":
        yield node
        return
    for _, ch in ox.iter_element_children(node):
        yield from _iter_active_paragraphs(ch)


def migrate_docx_citations_to_traceability_appendix(docx_bytes: bytes) -> bytes:
    """
    Strip inline [F-xxx] fact citations from cloned template .docx main reading flow
    and append a per-section '事实依据索引 · FACT TRACEABILITY' index at the end of body.
    Uses the exact same active-paragraph traversal and citation matcher as extract_docx_citation_ids().
    Never touches any source template file.
    """
    import export_formats as exporter  # noqa: E402

    modified_parts: Dict[str, bytes] = {}
    sec_labels: List[str] = ["文档正文"]
    sec_buckets: List[List[str]] = [[]]
    cur_sec_idx = 0

    def _add_ids(idx: int, ids: List[str]) -> None:
        b = sec_buckets[idx]
        for fid in ids:
            if fid not in b:
                b.append(fid)

    def _apply_span_deletions(t_els: List[ET.Element], del_spans: List[Tuple[int, int]]) -> str:
        """Delete exact [s, e) spans across active <w:t> runs, keeping every run's formatting & boundary spaces intact."""
        pos = 0
        out_parts: List[str] = []
        for t in t_els:
            txt = t.text or ""
            r_start = pos
            r_end = pos + len(txt)
            pos = r_end
            if not txt:
                continue
            kept_chunks: List[str] = []
            cur = r_start
            for ds, de in del_spans:
                if de <= cur:
                    continue
                if ds >= r_end:
                    break
                if ds > cur:
                    kept_chunks.append(txt[cur - r_start : ds - r_start])
                cur = max(cur, de)
            if cur < r_end:
                kept_chunks.append(txt[cur - r_start :])
            new_txt = "".join(kept_chunks)
            if new_txt != txt:
                t.text = new_txt
                if new_txt.startswith((" ", "\t")) or new_txt.endswith((" ", "\t")):
                    t.attrib["xml:space"] = "preserve"
            out_parts.append(new_txt)
        return "".join(out_parts)

    def _clean_para(p_el: ET.Element, target_idx: int) -> Tuple[bool, str]:
        t_segs = _iter_active_para_t_segments(p_el)
        if not t_segs:
            return False, ""
        any_changed = False
        cleaned_segs: List[str] = []
        for t_els in t_segs:
            raw_txt = "".join(t.text or "" for t in t_els)
            if "[F-" not in raw_txt:
                cleaned_segs.append(raw_txt)
                continue
            del_spans, ids_all = exporter.find_citation_del_spans_and_ids(raw_txt)
            if not ids_all:
                cleaned_segs.append(raw_txt)
                continue
            _add_ids(target_idx, ids_all)
            cleaned_all = _apply_span_deletions(t_els, del_spans)
            cleaned_segs.append(cleaned_all)
            any_changed = True
        return any_changed, " ".join(s.strip() for s in cleaned_segs if s.strip())

    buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(docx_bytes), "r") as zf_in:
        names = set(zf_in.namelist())

        if "word/document.xml" in names:
            doc_root, doc_decl = ox.parse_raw_xml(zf_in.read("word/document.xml"))
            w_ns_uri = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            w_pfx = ox.get_prefix(doc_root, "w")
            need_w_xmlns = f"xmlns:{w_pfx}" not in doc_root.attrib
            body_el = None
            for _, ch in ox.iter_element_children(doc_root):
                if ox.local_name(ch.tag) == "body":
                    body_el = ch
                    break
            target_container = body_el if body_el is not None else doc_root
            doc_changed = False

            for node in _iter_active_paragraphs(target_container):
                if _is_section_heading_para(node):
                    t_segs_h = _iter_active_para_t_segments(node)
                    clean_h_parts = [
                        exporter.strip_fact_citations_for_reading("".join(t.text or "" for t in seg))[0].strip()
                        for seg in t_segs_h
                    ]
                    clean_h = " ".join(p for p in clean_h_parts if p).strip()
                    if clean_h:
                        if sec_buckets[cur_sec_idx]:
                            cur_sec_idx = len(sec_labels)
                            sec_labels.append(clean_h)
                            sec_buckets.append([])
                        elif cur_sec_idx == 0 and sec_labels[0] == "文档正文":
                            sec_labels[0] = clean_h
                        else:
                            cur_sec_idx = len(sec_labels)
                            sec_labels.append(clean_h)
                            sec_buckets.append([])
                changed, _ = _clean_para(node, cur_sec_idx)
                if changed:
                    doc_changed = True

            extra_parts = sorted(
                n for n in names
                if (n.startswith("word/header") or n.startswith("word/footer") or n in ("word/footnotes.xml", "word/endnotes.xml"))
                and n.endswith(".xml")
            )
            if extra_parts:
                aux_idx = len(sec_labels)
                sec_labels.append("页眉页脚与附注")
                sec_buckets.append([])
                for ep in extra_parts:
                    eroot, edecl = ox.parse_raw_xml(zf_in.read(ep))
                    ep_changed = False
                    for el in _iter_active_paragraphs(eroot):
                        ch_ok, _ = _clean_para(el, aux_idx)
                        if ch_ok:
                            ep_changed = True
                    if ep_changed:
                        e_bytes = ox.serialize_raw_xml(eroot, edecl)
                        ox.validate_xml_bytes(e_bytes)
                        modified_parts[ep] = e_bytes

            nonempty_secs = [(sec_labels[i], sec_buckets[i]) for i in range(len(sec_labels)) if sec_buckets[i]]
            if nonempty_secs:
                # Insert compact appendix right before trailing w:sectPr in w:body
                insert_pos = len(list(target_container))
                for idx_c, child in enumerate(list(target_container)):
                    if ox.local_name(child.tag) == "sectPr":
                        insert_pos = idx_c
                        break

                def _make_app_para(txt: str, *, bold: bool = False, sz: str = "16", color: str = "64748B", before: str = "0", after: str = "40") -> ET.Element:
                    p = ET.Element(f"{w_pfx}:p")
                    if need_w_xmlns:
                        p.attrib[f"xmlns:{w_pfx}"] = w_ns_uri
                    ppr = ET.SubElement(p, f"{w_pfx}:pPr")
                    sp = ET.SubElement(ppr, f"{w_pfx}:spacing")
                    sp.set(f"{w_pfx}:before", before)
                    sp.set(f"{w_pfx}:after", after)
                    r = ET.SubElement(p, f"{w_pfx}:r")
                    rpr = ET.SubElement(r, f"{w_pfx}:rPr")
                    if bold:
                        ET.SubElement(rpr, f"{w_pfx}:b")
                    col = ET.SubElement(rpr, f"{w_pfx}:color")
                    col.set(f"{w_pfx}:val", color)
                    s1 = ET.SubElement(rpr, f"{w_pfx}:sz")
                    s1.set(f"{w_pfx}:val", sz)
                    s2 = ET.SubElement(rpr, f"{w_pfx}:szCs")
                    s2.set(f"{w_pfx}:val", sz)
                    t = ET.SubElement(r, f"{w_pfx}:t")
                    t.attrib["xml:space"] = "preserve"
                    t.text = txt
                    return p

                app_nodes: List[ET.Element] = [
                    _make_app_para("事实依据索引 · FACT TRACEABILITY", bold=True, sz="17", color="475569", before="220", after="60")
                ]
                for lbl, ids in nonempty_secs:
                    app_nodes.append(_make_app_para(f"{lbl}：{' · '.join(f'[{fid}]' for fid in ids)}"))
                for offset, node in enumerate(app_nodes):
                    target_container.insert(insert_pos + offset, node)
                doc_changed = True

            if doc_changed:
                d_bytes = ox.serialize_raw_xml(doc_root, doc_decl)
                ox.validate_xml_bytes(d_bytes)
                modified_parts["word/document.xml"] = d_bytes

        if not modified_parts:
            return docx_bytes

        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf_out:
            for item in zf_in.infolist():
                payload = modified_parts.get(item.filename, zf_in.read(item.filename))
                zi = zipfile.ZipInfo(item.filename, date_time=item.date_time)
                zi.compress_type = item.compress_type
                zi.external_attr = item.external_attr
                zf_out.writestr(zi, payload)

    out_bytes = buf.getvalue()
    with zipfile.ZipFile(io.BytesIO(out_bytes), "r") as zf_chk:
        assert zf_chk.testzip() is None
        for pname in modified_parts:
            ox.validate_xml_bytes(zf_chk.read(pname))
    return out_bytes


def extract_docx_citation_ids(docx_bytes: bytes) -> set[str]:
    """
    Extract [F-xxx] fact IDs from active Word XML parts using the exact same
    segment-aware recognition (respecting <w:br/>, <w:cr/>, <w:tab/>, field codes,
    and inline protections) as migrate_docx_citations_to_traceability_appendix().
    """
    import export_formats as exporter  # noqa: E402

    found: set[str] = set()
    with zipfile.ZipFile(io.BytesIO(docx_bytes), "r") as zf:
        names = set(zf.namelist())
        part_names = ["word/document.xml"] + sorted(
            n for n in names
            if (
                n.startswith("word/header")
                or n.startswith("word/footer")
                or n in ("word/footnotes.xml", "word/endnotes.xml")
            )
            and n.endswith(".xml")
        )
        for pname in part_names:
            if pname not in names:
                continue
            root, _ = ox.parse_raw_xml(zf.read(pname))
            for p_el in _iter_active_paragraphs(root):
                for seg in _iter_active_para_t_segments(p_el):
                    seg_txt = "".join(t.text or "" for t in seg)
                    if "[F-" in seg_txt:
                        _, ids = exporter.find_citation_del_spans_and_ids(seg_txt)
                        found.update(ids)
    return found


def main() -> int:
    ap = argparse.ArgumentParser(description="Pure-Python Word (.docx) template inspector and applier")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p_ins = sub.add_parser("inspect", help="Inspect .docx template slots and structure")
    p_ins.add_argument("--template", required=True)
    p_ins.add_argument("--out-json", default="")

    p_app = sub.add_parser("apply", help="Apply JSON edits/clones to a copy of the template")
    p_app.add_argument("--template", required=True)
    p_app.add_argument("--plan", required=True)
    p_app.add_argument("--output", required=True)

    args = ap.parse_args()
    tpl_p = Path(args.template).expanduser().resolve()
    if args.cmd == "inspect":
        res = inspect_docx(tpl_p)
        txt = json.dumps(res, ensure_ascii=False, indent=2)
        if args.out_json:
            ox.write_atomic_bytes(tpl_p, Path(args.out_json).expanduser(), txt.encode("utf-8"), allow_overwrite=False)
        else:
            print(txt)
        return 0

    plan = json.loads(Path(args.plan).read_text(encoding="utf-8"))
    res = apply_docx_plan(tpl_p, plan, Path(args.output).expanduser())
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
