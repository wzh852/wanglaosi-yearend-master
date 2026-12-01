#!/usr/bin/env python3
"""
Pure-Python deterministic multi-format exporter for wanglaosi-yearend-writer (MIT).

Parses audited Markdown manuscripts once into clean structural reading data
(stripping inline [F-xxx] citations from main reading flow while preserving them
in a per-section Fact Traceability index at the end) and renders:
- .docx (native editable ECMA-376 OpenXML via sibling word_editorial.py)
- .html (standalone escaped print-friendly HTML aligned with the chosen theme)
- .txt (clean readable UTF-8 plain text + Fact Traceability index)
- .pdf (best-effort via local headless Chrome/Edge/cupsfilter inside tmp_dir)

Uses deterministic ZIP timestamps so identical audited content produces identical SHA-256 hashes.
"""

from __future__ import annotations

import html
import os
import re
import secrets
import shutil
import subprocess
import sys
import uuid
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import word_editorial as we  # noqa: E402

DOCX_FLAGSHIP_THEMES: Tuple[str, ...] = (
    "swiss_monograph",
    "consulting_flagship",
    "oriental_editorial",
)
DEFAULT_DOCX_THEME = "swiss_monograph"
DOCX_RENDER_VERSION = "editorial_v3.1"

_XML_CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
_VALID_FM_KEYS = {
    "title": "title",
    "subtitle": "subtitle",
    "reporter": "reporter",
    "author": "reporter",
    "period": "period",
    "date": "period",
    "doc_type": "doc_type",
}
_CITE_BRACKET_RE = re.compile(r"\[(?:F-\d{3,})(?:\s*[,，、;；]\s*F-\d{3,})*\]")
_FACT_ID_ONLY_RE = re.compile(r"F-\d{3,}")
_CN_PUNC_BEFORE = set("，。；：、）】！？")


def pick_random_docx_theme() -> str:
    """Pick one flagship Word theme uniformly at random using stdlib secrets."""
    return secrets.choice(DOCX_FLAGSHIP_THEMES)


def _sanitize_xml_ctrl(text: str) -> str:
    """Keep strictly valid XML 1.0 characters (drops C0 controls, surrogates, U+FFFE/U+FFFF)."""
    if not text:
        return ""
    out: List[str] = []
    for ch in text:
        cp = ord(ch)
        if cp in (0x9, 0xA, 0xD) or (0x20 <= cp <= 0xD7FF) or (0xE000 <= cp <= 0xFFFD) or (0x10000 <= cp <= 0x10FFFF):
            out.append(ch)
    return "".join(out)


def _strip_fact_citations_from_plain_segment(seg: str, ids_out: List[str]) -> str:
    """Strip exact [F-xxx] or [F-001, F-002] brackets from a plain non-code/non-link segment."""
    parts: List[str] = []
    pos = 0
    for m in _CITE_BRACKET_RE.finditer(seg):
        found = _FACT_ID_ONLY_RE.findall(m.group(0))
        ids_out.extend(found)
        before = seg[pos : m.start()]
        after_ch = seg[m.end() : m.end() + 1]
        # Trim whitespace right before removed bracket if followed by Chinese punctuation or end-of-segment
        if not after_ch or after_ch in _CN_PUNC_BEFORE:
            before = before.rstrip(" \t")
        elif before.endswith((" ", "\t")):
            # Keep single space if joining ASCII word boundary, else drop trailing space
            b_char = before.rstrip(" \t")[-1:] if before.rstrip(" \t") else ""
            if b_char.isascii() and b_char.isalnum() and after_ch.isascii() and after_ch.isalnum():
                before = before.rstrip(" \t") + " "
            else:
                before = before.rstrip(" \t")
        parts.append(before)
        pos = m.end()
    parts.append(seg[pos:])
    res = "".join(parts)
    # Collapse accidental double spaces created around removed inline citations
    res = re.sub(r" {2,}", " ", res)
    return res


def _iter_protected_inline_segments_with_spans(raw: str) -> List[Tuple[int, int, Optional[str], bool]]:
    """
    Split text into (start, end, replacement_or_none, is_protected) handling:
    - multi-backtick inline code spans (``...``)
    - escaped brackets (\\[ and \\]) and backslash escapes
    - Markdown links with nested brackets / inline backticks / balanced parens ([... [...]](...))
    """
    segs: List[Tuple[int, int, Optional[str], bool]] = []
    n = len(raw)
    plain_start = 0
    i = 0

    def _flush_plain(end_idx: int) -> None:
        if end_idx > plain_start:
            segs.append((plain_start, end_idx, None, False))

    while i < n:
        ch = raw[i]
        if ch == "\\" and i + 1 < n:
            nxt = raw[i + 1]
            if nxt in ("[", "]"):
                _flush_plain(i)
                segs.append((i, i + 2, nxt, True))
                i += 2
                plain_start = i
                continue
            if nxt in ("`", "\\"):
                _flush_plain(i)
                segs.append((i, i + 2, raw[i : i + 2], True))
                i += 2
                plain_start = i
                continue
            i += 2
            continue
        if ch == "`":
            k = 1
            while i + k < n and raw[i + k] == "`":
                k += 1
            j = i + k
            close_end = -1
            while j < n:
                if raw[j] == "`":
                    r = 1
                    while j + r < n and raw[j + r] == "`":
                        r += 1
                    if r == k:
                        close_end = j + r
                        break
                    j += r
                else:
                    j += 1
            if close_end != -1:
                _flush_plain(i)
                segs.append((i, close_end, raw[i:close_end], True))
                i = close_end
                plain_start = i
                continue
            i += k
            continue
        if ch == "[":
            depth = 1
            j = i + 1
            close_br = -1
            while j < n:
                cj = raw[j]
                if cj == "\\" and j + 1 < n:
                    j += 2
                    continue
                if cj == "`":
                    k = 1
                    while j + k < n and raw[j + k] == "`":
                        k += 1
                    m_end = -1
                    p = j + k
                    while p < n:
                        if raw[p] == "`":
                            r = 1
                            while p + r < n and raw[p + r] == "`":
                                r += 1
                            if r == k:
                                m_end = p + r
                                break
                            p += r
                        else:
                            p += 1
                    j = m_end if m_end != -1 else (j + k)
                    continue
                if cj == "[":
                    depth += 1
                elif cj == "]":
                    depth -= 1
                    if depth == 0:
                        close_br = j
                        break
                j += 1
            if close_br != -1 and close_br + 1 < n and raw[close_br + 1] == "(":
                p_depth = 1
                q = close_br + 2
                close_par = -1
                while q < n:
                    cq = raw[q]
                    if cq == "\\" and q + 1 < n:
                        q += 2
                        continue
                    if cq == "(":
                        p_depth += 1
                    elif cq == ")":
                        p_depth -= 1
                        if p_depth == 0:
                            close_par = q
                            break
                    q += 1
                if close_par != -1:
                    _flush_plain(i)
                    segs.append((i, close_par + 1, raw[i : close_par + 1], True))
                    i = close_par + 1
                    plain_start = i
                    continue
        i += 1

    _flush_plain(n)
    return segs


def find_citation_del_spans_and_ids(raw_txt: str) -> Tuple[List[Tuple[int, int]], List[str]]:
    """
    Single source of truth for locating [F-xxx] character deletion spans and fact IDs
    across plain inline prose (skipping code, escapes, and nested links).
    """
    del_spans: List[Tuple[int, int]] = []
    found_ids: List[str] = []
    raw_matches: List[Tuple[int, int]] = []

    for g_start, g_end, _, is_prot in _iter_protected_inline_segments_with_spans(raw_txt):
        if is_prot:
            continue
        for m in _CITE_BRACKET_RE.finditer(raw_txt, g_start, g_end):
            fids = _FACT_ID_ONLY_RE.findall(m.group(0))
            if not fids:
                continue
            for fid in fids:
                if fid not in found_ids:
                    found_ids.append(fid)
            raw_matches.append((m.start(), m.end()))

    if not raw_matches:
        return [], []

    for s0, e0 in raw_matches:
        s, e = s0, e0
        prev_stripped = raw_txt[:s].rstrip(" \t")
        ws_left = s - len(prev_stripped)
        after_str = raw_txt[e:]
        ws_right = len(after_str) - len(after_str.lstrip(" \t"))
        after_ch = after_str.lstrip(" \t")[:1]

        if not prev_stripped:
            s = 0
            e += ws_right
        elif not after_ch or after_ch in "，。；：、）】！？.,;:!?":
            s -= ws_left
        else:
            s -= ws_left
            if ws_right == 0 and ws_left > 0:
                s += 1
            elif ws_right > 1:
                e += ws_right - 1
        del_spans.append((s, e))

    del_spans.sort()
    merged: List[Tuple[int, int]] = []
    for s, e in del_spans:
        if merged and s <= merged[-1][1]:
            merged[-1] = (merged[-1][0], max(merged[-1][1], e))
        else:
            merged.append((s, e))
    return merged, found_ids


def strip_fact_citations_for_reading(text: str) -> Tuple[str, List[str]]:
    """
    Remove exact [F-xxx] citation brackets from prose while preserving:
    - single or multi-backtick inline code (`...`, ``...``)
    - escaped brackets (\\[F-001\\])
    - Markdown links including nested brackets / inline code ([text [tag]](url))
    - ordinary brackets like [预算] or [F-001 说明] or bare F-001
    """
    raw = _sanitize_xml_ctrl(text)
    collected: List[str] = []
    out: List[str] = []
    for g_start, g_end, repl, is_prot in _iter_protected_inline_segments_with_spans(raw):
        if is_prot:
            out.append(repl if repl is not None else raw[g_start:g_end])
        else:
            out.append(_strip_fact_citations_from_plain_segment(raw[g_start:g_end], collected))
    return "".join(out).strip(), collected


def _split_escaped_pipes(line: str) -> List[str]:
    """Split a line on unescaped '|' while unescaping '\\|' to '|'."""
    parts: List[str] = []
    cur: List[str] = []
    i = 0
    while i < len(line):
        if line[i] == "\\" and i + 1 < len(line) and line[i + 1] == "|":
            cur.append("|")
            i += 2
        elif line[i] == "|":
            parts.append("".join(cur).strip())
            cur = []
            i += 1
        else:
            cur.append(line[i])
            i += 1
    parts.append("".join(cur).strip())
    return parts


def _split_table_row_escaped(rline: str) -> List[str]:
    """Split a Markdown table row respecting escaped pipes (\\|)."""
    s = rline.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|") and not s.endswith(r"\|"):
        s = s[:-1]
    cells: List[str] = []
    cur: List[str] = []
    i = 0
    while i < len(s):
        if s[i] == "\\" and i + 1 < len(s) and s[i + 1] == "|":
            cur.append("|")
            i += 2
        elif s[i] == "|":
            cells.append("".join(cur).strip())
            cur = []
            i += 1
        else:
            cur.append(s[i])
            i += 1
    cells.append("".join(cur).strip())
    return cells


def _try_parse_frontmatter(lines: List[str]) -> Tuple[Dict[str, str], int]:
    """Parse minimal closed YAML-like frontmatter only when all lines are valid supported key:value pairs."""
    if len(lines) < 3 or lines[0].strip() != "---":
        return {}, 0
    end_fm = -1
    for k in range(1, len(lines)):
        if lines[k].strip() == "---":
            end_fm = k
            break
    if end_fm == -1:
        return {}, 0
    meta: Dict[str, str] = {}
    for fm_line in lines[1:end_fm]:
        s = fm_line.strip()
        if not s:
            continue
        if ":" not in s:
            return {}, 0
        raw_k, raw_v = s.split(":", 1)
        norm_k = _VALID_FM_KEYS.get(raw_k.strip().lower())
        if not norm_k:
            return {}, 0
        meta[norm_k] = raw_v.strip().strip('"').strip("'")
    if not meta:
        return {}, 0
    return meta, end_fm + 1


def parse_editorial_document(md_text: str, fallback_title: str = "年度工作总结") -> Dict[str, Any]:
    """
    Parse audited Markdown into structured reading blocks, sanitized metadata,
    and per-section ordered Fact Traceability index.
    """
    raw = _sanitize_xml_ctrl((md_text or "").replace("\r\n", "\n").replace("\r", "\n"))
    lines = raw.split("\n")
    raw_meta, idx = _try_parse_frontmatter(lines)

    meta: Dict[str, str] = {}
    sec_labels: Dict[str, str] = {}
    sec_buckets: Dict[str, List[str]] = {}
    sec_order: List[str] = []

    def _new_section_key(label: str) -> str:
        clean_lbl = re.sub(r"^[一二三四五六七八九十]+、\s*", "", label.strip()) or "正文"
        key = f"__sec_{len(sec_order)}__"
        sec_labels[key] = clean_lbl
        sec_buckets[key] = []
        sec_order.append(key)
        return key

    # Clean frontmatter metadata first (only rendered fields record citations)
    meta_cites: List[str] = []
    for k in ("title", "subtitle", "reporter", "period", "doc_type"):
        if raw_meta.get(k):
            cval, cids = strip_fact_citations_for_reading(raw_meta[k])
            meta[k] = cval
            meta_cites.extend(cids)

    current_sec_key = ""
    blocks: List[Dict[str, Any]] = []

    def _record(text: str, target_sec: Optional[str] = None) -> str:
        nonlocal current_sec_key
        cleaned, ids = strip_fact_citations_for_reading(text)
        if ids:
            sk = target_sec or current_sec_key
            if not sk:
                sk = _new_section_key(meta.get("title") or fallback_title or "概览")
                current_sec_key = sk
            bucket = sec_buckets[sk]
            for fid in ids:
                if fid not in bucket:
                    bucket.append(fid)
        return cleaned

    n = len(lines)
    while idx < n:
        ln = lines[idx]
        stripped = ln.strip()
        if not stripped:
            idx += 1
            continue

        # Indented code block (4+ leading spaces or tab; evaluated BEFORE HR/bullet/fence rules)
        # Allow nested list continuations only immediately following an existing bullet/ordered block.
        if (ln.startswith("    ") or ln.startswith("\t")) and not (
            blocks and blocks[-1]["type"] in ("bullet", "ordered") and re.match(r"^[ \t]*(?:[-*+]|\d+[.)])\s+", ln)
        ):
            ind_lines: List[str] = []
            while idx < n:
                cur_ln = lines[idx]
                if cur_ln.startswith("    "):
                    ind_lines.append(cur_ln[4:])
                    idx += 1
                elif cur_ln.startswith("\t"):
                    ind_lines.append(cur_ln[1:])
                    idx += 1
                elif not cur_ln.strip():
                    nxt_nonblank = idx + 1
                    while nxt_nonblank < n and not lines[nxt_nonblank].strip():
                        nxt_nonblank += 1
                    if nxt_nonblank < n and (lines[nxt_nonblank].startswith("    ") or lines[nxt_nonblank].startswith("\t")):
                        ind_lines.append("")
                        idx += 1
                    else:
                        break
                else:
                    break
            blocks.append({"type": "code_block", "lang": "", "code": "\n".join(ind_lines).rstrip("\n")})
            continue

        if re.match(r"^[-*_]{3,}$", stripped):
            idx += 1
            continue

        # Fenced code block (literal preservation, CommonMark 0-3 leading spaces only)
        mfence = re.match(r"^ {0,3}(`{3,}|~{3,})(.*)$", ln)
        if mfence and not (mfence.group(1).startswith("`") and "`" in mfence.group(2)):
            fence_char = mfence.group(1)[0]
            fence_len = len(mfence.group(1))
            lang = mfence.group(2).strip()
            close_re = re.compile(rf"^ {{0,3}}{re.escape(fence_char)}{{{fence_len},}}[ \t]*$")
            idx += 1
            code_lines: List[str] = []
            while idx < n:
                if close_re.match(lines[idx]):
                    idx += 1
                    break
                code_lines.append(lines[idx])
                idx += 1
            blocks.append({"type": "code_block", "lang": lang, "code": "\n".join(code_lines)})
            continue

        # :::kpi block (strictly require closing ::: and valid value | label [| note] with escaped \| support)
        if stripped == ":::kpi":
            end_k = -1
            for k in range(idx + 1, n):
                if lines[k].strip() == ":::":
                    end_k = k
                    break
            if end_k != -1:
                raw_k_lines = [lines[k].strip() for k in range(idx + 1, end_k) if lines[k].strip()]
                parsed_kpis: List[Dict[str, str]] = []
                valid_kpi = len(raw_k_lines) > 0
                for kl in raw_k_lines:
                    kl_clean = re.sub(r"^[-*+]\s+", "", kl)
                    parts = _split_escaped_pipes(kl_clean)
                    if len(parts) not in (2, 3) or not parts[0] or not parts[1]:
                        valid_kpi = False
                        break
                    parsed_kpis.append({
                        "value": _record(parts[0]),
                        "label": _record(parts[1]),
                        "note": _record(parts[2]) if len(parts) == 3 else "",
                    })
                if valid_kpi and parsed_kpis:
                    blocks.append({"type": "kpi", "items": parsed_kpis})
                    idx = end_k + 1
                    continue
            # Malformed or unclosed :::kpi -> fall through to normal paragraph line
            blocks.append({"type": "paragraph", "text": _record(stripped)})
            idx += 1
            continue

        # Headings (1..4)
        mh = re.match(r"^(#{1,4})\s+(.+)$", stripped)
        if mh:
            lvl = min(len(mh.group(1)), 4)
            raw_h = mh.group(2).strip()
            clean_h_preview, _ = strip_fact_citations_for_reading(raw_h)
            if lvl == 1 and not meta.get("title"):
                meta["title"] = clean_h_preview
            if lvl <= 2:
                current_sec_key = _new_section_key(clean_h_preview)
            clean_h = _record(raw_h, target_sec=current_sec_key or None)
            blocks.append({"type": "heading", "level": lvl, "text": clean_h})
            idx += 1
            continue

        # Tables (header + |---|---| separator)
        if "|" in stripped and idx + 1 < n and re.match(r"^\|?\s*[:\-]+(?:\s*\|\s*[:\-]+)+\s*\|?$", lines[idx + 1].strip()):
            raw_headers = _split_table_row_escaped(stripped)
            idx += 2
            raw_rows: List[List[str]] = []
            while idx < n and "|" in lines[idx].strip() and lines[idx].strip():
                raw_rows.append(_split_table_row_escaped(lines[idx]))
                idx += 1
            ncols = max([len(raw_headers)] + [len(r) for r in raw_rows] + [1])
            headers = [_record(c) for c in raw_headers] + [""] * (ncols - len(raw_headers))
            rows = [[_record(c) for c in r] + [""] * (ncols - len(r)) for r in raw_rows]
            blocks.append({"type": "table", "headers": headers, "rows": rows})
            continue

        # Blockquote
        if stripped.startswith(">"):
            q_lines = []
            while idx < n and lines[idx].strip().startswith(">"):
                q_lines.append(lines[idx].strip().lstrip(">").strip())
                idx += 1
            blocks.append({"type": "quote", "text": _record(" ".join(q_lines))})
            continue

        # Bullet / Ordered lists
        mb = re.match(r"^[-*+]\s+(.+)$", stripped)
        if mb:
            blocks.append({"type": "bullet", "text": _record(mb.group(1).strip())})
            idx += 1
            continue
        mo = re.match(r"^(\d+)[.)]\s+(.+)$", stripped)
        if mo:
            blocks.append({"type": "ordered", "num": mo.group(1), "text": _record(mo.group(2).strip())})
            idx += 1
            continue

        # Paragraph
        p_lines = [stripped]
        idx += 1
        while idx < n:
            nxt = lines[idx].strip()
            if (
                not nxt
                or nxt == ":::kpi"
                or re.match(r"^(`{3,}|~{3,})", nxt)
                or re.match(r"^#{1,4}\s+", nxt)
                or re.match(r"^[-*+]\s+", nxt)
                or re.match(r"^\d+[.)]\s+", nxt)
                or nxt.startswith(">")
                or re.match(r"^[-*_]{3,}$", nxt)
                or ("|" in nxt and idx + 1 < n and re.match(r"^\|?\s*[:\-]+", lines[idx + 1].strip()))
            ):
                break
            p_lines.append(nxt)
            idx += 1
        blocks.append({"type": "paragraph", "text": _record(" ".join(p_lines))})

    if not meta.get("title"):
        meta["title"] = strip_fact_citations_for_reading(fallback_title or "年度工作总结")[0] or "年度工作总结"

    if meta_cites:
        meta_key = "__meta__"
        sec_labels[meta_key] = meta["title"]
        sec_buckets[meta_key] = []
        sec_order.insert(0, meta_key)
        for fid in meta_cites:
            if fid not in sec_buckets[meta_key]:
                sec_buckets[meta_key].append(fid)

    fact_index = [(sec_labels[sk], sec_buckets[sk]) for sk in sec_order if sec_buckets.get(sk)]
    return {"meta": meta, "blocks": blocks, "fact_index": fact_index}


def parse_markdown_blocks(md_text: str) -> List[Dict[str, Any]]:
    """Backward-compatible helper returning structural blocks."""
    return parse_editorial_document(md_text)["blocks"]


def render_docx_bytes(
    md_text: str,
    title: str = "年度工作总结",
    *,
    theme: str = DEFAULT_DOCX_THEME,
) -> bytes:
    """Build a valid, editable ECMA-376 .docx file directly in memory."""
    doc = parse_editorial_document(md_text, fallback_title=title)
    return we.render_editorial_docx_from_parsed(doc, theme_id=theme)


def extract_prose_fact_citations(md_text: str) -> set[str]:
    """Return unique [F-xxx] fact IDs appearing in audited Markdown prose/headings/tables/KPIs (ignoring code & links)."""
    doc = parse_editorial_document(md_text)
    ids: set[str] = set()
    for _, sec_ids in doc.get("fact_index", []):
        ids.update(sec_ids)
    return ids


def _scan_inline_bold_and_code(text: str) -> List[Tuple[str, str]]:
    """Tokenize multi-backtick `code` spans and **bold** safely without touching ** inside code."""
    tokens: List[Tuple[str, str]] = []
    n = len(text)
    i = 0
    plain_start = 0

    def _flush_plain(end_idx: int) -> None:
        if end_idx > plain_start:
            tokens.append((text[plain_start:end_idx], "text"))

    while i < n:
        if text[i] == "`":
            k = 1
            while i + k < n and text[i + k] == "`":
                k += 1
            j = i + k
            close_start = -1
            close_end = -1
            while j < n:
                if text[j] == "`":
                    r = 1
                    while j + r < n and text[j + r] == "`":
                        r += 1
                    if r == k:
                        close_start = j
                        close_end = j + r
                        break
                    j += r
                else:
                    j += 1
            if close_end != -1:
                _flush_plain(i)
                code_inner = text[i + k : close_start]
                if len(code_inner) >= 2 and code_inner.startswith(" ") and code_inner.endswith(" ") and code_inner.strip():
                    code_inner = code_inner[1:-1]
                tokens.append((code_inner, "code"))
                i = close_end
                plain_start = i
                continue
            i += k
            continue
        if text[i : i + 2] == "**":
            close_b = text.find("**", i + 2)
            if close_b != -1 and close_b > i + 2 and "`" not in text[i + 2 : close_b]:
                _flush_plain(i)
                tokens.append((text[i + 2 : close_b], "bold"))
                i = close_b + 2
                plain_start = i
                continue
        i += 1
    _flush_plain(n)
    return tokens


def _inline_html(text: str) -> str:
    """Render **bold** and multi-backtick `code` spans safely into HTML."""
    out: List[str] = []
    for seg, kind in _scan_inline_bold_and_code(text):
        if kind == "bold":
            out.append(f"<strong>{html.escape(seg)}</strong>")
        elif kind == "code":
            out.append(f"<code>{html.escape(seg)}</code>")
        else:
            out.append(html.escape(seg))
    return "".join(out)


def _inline_plain_txt(text: str) -> str:
    """Strip **bold** markers in prose while keeping ** literals inside backtick code spans untouched."""
    out: List[str] = []
    for seg, kind in _scan_inline_bold_and_code(text):
        if kind == "code":
            # Preserve literal backtick wrapping when stripping only prose bold markers
            ticks = "`" if "`" not in seg else "``"
            pad = " " if "`" in seg else ""
            out.append(f"{ticks}{pad}{seg}{pad}{ticks}")
        else:
            out.append(seg)
    return "".join(out)


def render_html_bytes(
    md_text: str,
    title: str = "年度工作总结",
    *,
    theme: str = DEFAULT_DOCX_THEME,
) -> bytes:
    """Render standalone escaped print-friendly HTML sharing the exact reading parse & theme palette."""
    if theme not in we.THEMES:
        raise ValueError(f"Unknown theme '{theme}'; allowed: {sorted(we.THEMES.keys())}")
    spec = we.THEMES[theme]
    doc = parse_editorial_document(md_text, fallback_title=title)
    meta = doc["meta"]
    blocks = doc["blocks"]
    fact_index = doc["fact_index"]
    doc_title = meta.get("title") or title

    body_parts: List[str] = []
    # Masthead
    meta_bits = []
    for lbl, mk in (("汇报人", "reporter"), ("汇报周期", "period"), ("文档类型", "doc_type")):
        if meta.get(mk):
            meta_bits.append(f"<span><strong>{lbl}：</strong>{html.escape(meta[mk])}</span>")
    sub_html = f'<p class="subtitle">{html.escape(meta["subtitle"])}</p>' if meta.get("subtitle") else ""
    meta_html = f'<div class="meta-bar">{" · ".join(meta_bits)}</div>' if meta_bits else ""
    body_parts.append(
        f'<header class="masthead">'
        f'<div class="kicker">{html.escape(spec.kicker)}</div>'
        f'<h1>{html.escape(doc_title)}</h1>'
        f'{sub_html}{meta_html}</header>'
    )

    in_ul = False
    in_ol = False
    skipped_first_h1 = False

    def _close_lists() -> None:
        nonlocal in_ul, in_ol
        if in_ul:
            body_parts.append("</ul>")
            in_ul = False
        if in_ol:
            body_parts.append("</ol>")
            in_ol = False

    for blk in blocks:
        bt = blk["type"]
        if bt != "bullet" and in_ul:
            body_parts.append("</ul>")
            in_ul = False
        if bt != "ordered" and in_ol:
            body_parts.append("</ol>")
            in_ol = False

        if bt == "heading":
            lvl = blk["level"]
            if lvl == 1 and not skipped_first_h1 and blk["text"].strip() == doc_title.strip():
                skipped_first_h1 = True
                continue
            tag_lvl = min(max(lvl, 2), 4)
            body_parts.append(f"<h{tag_lvl}>{_inline_html(blk['text'])}</h{tag_lvl}>")
        elif bt == "kpi":
            cards = []
            for it in blk["items"]:
                note_h = f'<div class="kpi-note">{_inline_html(it["note"])}</div>' if it.get("note") else ""
                cards.append(
                    f'<div class="kpi-card"><div class="kpi-val">{_inline_html(it["value"])}</div>'
                    f'<div class="kpi-lbl">{_inline_html(it["label"])}</div>{note_h}</div>'
                )
            body_parts.append(f'<div class="kpi-grid">{"".join(cards)}</div>')
        elif bt == "code_block":
            body_parts.append(f'<pre><code>{html.escape(blk["code"])}</code></pre>')
        elif bt == "bullet":
            if not in_ul:
                body_parts.append("<ul>")
                in_ul = True
            body_parts.append(f"<li>{_inline_html(blk['text'])}</li>")
        elif bt == "ordered":
            if not in_ol:
                body_parts.append("<ol>")
                in_ol = True
            body_parts.append(f"<li>{_inline_html(blk['text'])}</li>")
        elif bt == "quote":
            body_parts.append(f"<blockquote>{_inline_html(blk['text'])}</blockquote>")
        elif bt == "table":
            ths = "".join(f"<th>{_inline_html(h)}</th>" for h in blk["headers"])
            trs = "".join(f"<tr>{''.join(f'<td>{_inline_html(c)}</td>' for c in r)}</tr>" for r in blk["rows"])
            body_parts.append(f"<table><thead><tr>{ths}</tr></thead><tbody>{trs}</tbody></table>")
        else:
            body_parts.append(f"<p>{_inline_html(blk['text'])}</p>")
    _close_lists()

    if fact_index:
        idx_lines = "".join(
            f'<div class="fact-row"><strong>{html.escape(sec)}：</strong>'
            + " · ".join(f"[{html.escape(fid)}]" for fid in ids)
            + "</div>"
            for sec, ids in fact_index
        )
        body_parts.append(f'<section class="fact-appendix"><h4>事实依据索引 · FACT TRACEABILITY</h4>{idx_lines}</section>')

    font_stack = (
        '"Songti SC", "SimSun", "Noto Serif CJK SC", Georgia, serif'
        if spec.archetype == "oriental_editorial"
        else '-apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", "Noto Sans CJK SC", sans-serif'
    )
    page = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{html.escape(doc_title)}</title>
<style>
  body {{ font-family: {font_stack}; color: #{spec.text_main}; line-height: 1.72; max-width: 820px; margin: 40px auto; padding: 0 28px; background: #fff; font-size: 14.5px; }}
  .masthead {{ border-top: 3px solid #{spec.primary}; border-bottom: 1px solid #{spec.line_subtle}; padding: 16px 0 14px; margin-bottom: 22px; }}
  .kicker {{ font-size: 11px; font-weight: 700; letter-spacing: 0.1em; color: #{spec.accent}; margin-bottom: 6px; }}
  .masthead h1 {{ margin: 0 0 6px; font-size: 26px; color: #{spec.primary}; line-height: 1.25; }}
  .subtitle {{ margin: 0 0 8px; color: #{spec.text_muted}; font-size: 14px; }}
  .meta-bar {{ font-size: 12.5px; color: #{spec.text_light}; }}
  h2 {{ color: #{spec.primary}; margin-top: 26px; padding-bottom: 6px; border-bottom: 2px solid #{spec.line_subtle}; font-size: 18px; }}
  h3 {{ color: #{spec.primary}; margin-top: 18px; padding-left: 10px; border-left: 3px solid #{spec.accent}; font-size: 15.5px; }}
  h4 {{ color: #{spec.text_muted}; margin-top: 14px; font-size: 14px; }}
  code {{ font-family: Menlo, Consolas, monospace; background: #{spec.bg_code}; color: #{spec.primary}; padding: 1px 5px; border-radius: 3px; font-size: 0.9em; }}
  pre {{ background: #{spec.bg_code}; border: 1px solid #{spec.line_subtle}; border-left: 3px solid #{spec.accent}; padding: 12px 14px; overflow-x: auto; border-radius: 4px; }}
  pre code {{ background: transparent; padding: 0; }}
  blockquote {{ border-left: 3px solid #{spec.accent}; padding: 10px 16px; margin: 14px 0; color: #{spec.text_main}; background: #{spec.bg_card}; }}
  .kpi-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(150px, 1fr)); gap: 12px; margin: 16px 0 22px; }}
  .kpi-card {{ background: #{spec.bg_card}; border-top: 2.5px solid #{spec.accent}; border-bottom: 1px solid #{spec.line_subtle}; padding: 12px 14px; }}
  .kpi-val {{ font-size: 22px; font-weight: 700; color: #{spec.primary}; }}
  .kpi-lbl {{ font-size: 13px; font-weight: 600; color: #{spec.text_main}; margin-top: 4px; }}
  .kpi-note {{ font-size: 11.5px; color: #{spec.text_light}; margin-top: 2px; }}
  table {{ border-collapse: collapse; width: 100%; margin: 16px 0; font-size: 13.5px; }}
  th, td {{ border-top: 1px solid #{spec.line_subtle}; border-bottom: 1px solid #{spec.line_subtle}; padding: 9px 10px; text-align: left; }}
  thead th {{ background: #{spec.bg_th}; border-top: 2px solid #{spec.line_strong}; border-bottom: 1.5px solid #{spec.line_strong}; color: #{spec.primary}; font-weight: 600; }}
  tbody tr:nth-child(even) {{ background: #{spec.bg_zebra}; }}
  .fact-appendix {{ margin-top: 28px; padding-top: 12px; border-top: 1px solid #{spec.line_subtle}; font-size: 12px; color: #{spec.text_light}; }}
  .fact-appendix h4 {{ margin: 0 0 6px; font-size: 12px; letter-spacing: 0.06em; color: #{spec.text_muted}; }}
  .fact-row {{ margin: 2px 0; }}
  @media print {{ body {{ margin: 16px auto; }} }}
</style>
</head>
<body>
{''.join(body_parts)}
</body>
</html>
"""
    return page.encode("utf-8")


def render_txt_bytes(md_text: str) -> bytes:
    """Render clean UTF-8 plain text with inline [F-xxx] moved to Fact Traceability appendix."""
    doc = parse_editorial_document(md_text)
    meta = doc["meta"]
    blocks = doc["blocks"]
    fact_index = doc["fact_index"]

    out: List[str] = []
    if meta.get("title"):
        out.append(meta["title"])
        out.append("=" * min(len(meta["title"]) * 2, 48))
    if meta.get("subtitle"):
        out.append(meta["subtitle"])
    meta_line = " | ".join(
        f"{lbl}: {meta[k]}" for lbl, k in (("汇报人", "reporter"), ("汇报周期", "period"), ("文档类型", "doc_type")) if meta.get(k)
    )
    if meta_line:
        out.append(meta_line)

    skipped_first_h1 = False
    for blk in blocks:
        bt = blk["type"]
        if bt == "heading":
            clean = _inline_plain_txt(blk["text"])
            if blk["level"] == 1 and not skipped_first_h1 and clean == meta.get("title"):
                skipped_first_h1 = True
                continue
            prefix = "" if blk["level"] == 1 else ("#" * blk["level"] + " ")
            out.append(f"\n{prefix}{clean}")
            if blk["level"] == 1:
                out.append("=" * min(len(clean) * 2, 48))
        elif bt == "kpi":
            out.append("")
            for it in blk["items"]:
                note_s = f" ({it['note']})" if it.get("note") else ""
                out.append(f"  * {it['value']} | {it['label']}{note_s}")
        elif bt == "code_block":
            out.append("```" + blk.get("lang", ""))
            out.append(blk["code"])
            out.append("```")
        elif bt == "bullet":
            out.append(f"  - {_inline_plain_txt(blk['text'])}")
        elif bt == "ordered":
            out.append(f"  {blk['num']}. {_inline_plain_txt(blk['text'])}")
        elif bt == "quote":
            out.append(f"  | {_inline_plain_txt(blk['text'])}")
        elif bt == "table":
            out.append(" | ".join(blk["headers"]))
            out.append("-" * 36)
            for row in blk["rows"]:
                out.append(" | ".join(row))
        else:
            out.append(_inline_plain_txt(blk["text"]))

    if fact_index:
        out.append("\n事实依据索引 · FACT TRACEABILITY")
        out.append("-" * 36)
        for sec, ids in fact_index:
            out.append(f"{sec}：{' · '.join(f'[{fid}]' for fid in ids)}")

    return ("\n".join(out).strip() + "\n").encode("utf-8")


def _find_headless_browser() -> Optional[str]:
    candidates = [
        shutil.which("google-chrome"),
        shutil.which("chromium"),
        shutil.which("chromium-browser"),
        shutil.which("msedge"),
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
        "/Applications/Chromium.app/Contents/MacOS/Chromium",
    ]
    if os.name == "nt":
        pf86 = os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")
        pf = os.environ.get("ProgramFiles", r"C:\Program Files")
        lad = os.environ.get("LOCALAPPDATA", "")
        candidates.extend([
            str(Path(pf86) / "Microsoft/Edge/Application/msedge.exe"),
            str(Path(pf) / "Microsoft/Edge/Application/msedge.exe"),
            str(Path(pf) / "Google/Chrome/Application/chrome.exe"),
            str(Path(lad) / "Google/Chrome/Application/chrome.exe") if lad else "",
        ])
    for c in candidates:
        if c and Path(c).exists():
            return c
    return None


def render_pdf_bytes(
    md_text: str,
    title: str,
    tmp_dir: Path,
    *,
    theme: str = DEFAULT_DOCX_THEME,
    html_bytes: Optional[bytes] = None,
) -> bytes:
    """Render PDF strictly inside tmp_dir via available local engine (no system tmp writes)."""
    browser = _find_headless_browser()
    cups = "/usr/sbin/cupsfilter" if Path("/usr/sbin/cupsfilter").exists() else shutil.which("cupsfilter")
    if not browser and not cups:
        raise RuntimeError("PDF_RENDERER_UNAVAILABLE: 未找到 Chrome/Edge 或 cupsfilter，请保留默认 .docx/.html 或安装 Chrome 后导出 PDF。")

    tmp_dir.mkdir(parents=True, exist_ok=True)
    call_dir = tmp_dir / f"pdf_{uuid.uuid4().hex[:8]}"
    call_dir.mkdir(parents=True, exist_ok=True)
    try:
        html_p = call_dir / "source.html"
        pdf_p = call_dir / "output.pdf"
        html_p.write_bytes(html_bytes if html_bytes is not None else render_html_bytes(md_text, title=title, theme=theme))
        sub_env = os.environ.copy()
        sub_env["TMPDIR"] = str(call_dir)
        sub_env["TEMP"] = str(call_dir)
        sub_env["TMP"] = str(call_dir)
        sub_env["HOME"] = str(call_dir)
        if browser:
            prof_dir = call_dir / "chrome_profile"
            prof_dir.mkdir(exist_ok=True)
            cmd = [
                browser,
                "--headless",
                "--disable-gpu",
                "--no-sandbox",
                f"--user-data-dir={prof_dir}",
                f"--print-to-pdf={pdf_p}",
                html_p.resolve().as_uri(),
            ]
            proc = subprocess.run(cmd, capture_output=True, cwd=str(call_dir), env=sub_env, timeout=30)
            if proc.returncode == 0 and pdf_p.exists() and pdf_p.stat().st_size > 100:
                return pdf_p.read_bytes()
        if cups:
            proc2 = subprocess.run([cups, "-m", "application/pdf", str(html_p)], capture_output=True, cwd=str(call_dir), env=sub_env, timeout=30)
            if proc2.returncode == 0 and proc2.stdout.startswith(b"%PDF"):
                return proc2.stdout
        raise RuntimeError("PDF_RENDER_FAILED: 本地 PDF 渲染未能生成有效文件，请改用 .docx 或 .html。")
    finally:
        shutil.rmtree(call_dir, ignore_errors=True)
