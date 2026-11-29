#!/usr/bin/env python3
"""
Read-only multi-format scanner, incremental extractor, and targeted Excel reader
for wanglaosi-yearend-organizer.

Runs cleanly on Python 3.9+ standard library only; optionally integrates pypdf,
PyMuPDF (fitz), and markitdown (for PDF and legacy .doc/.xls/.ppt) when installed.
Never modifies, moves, or renames anything inside source dirs.
"""

from __future__ import annotations

import argparse
from collections import deque
import datetime as dt
from decimal import Decimal, InvalidOperation
import hashlib
import html.parser
import importlib.util
import io
import json
import os
import posixpath
import re
import shutil
import subprocess
import sys
import tempfile
import uuid
import xml.etree.ElementTree as ET
import zipfile
import zlib
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
VENDOR_DIR = SCRIPT_DIR / "vendor"
for _p in (str(SCRIPT_DIR), str(VENDOR_DIR)):
    if Path(_p).is_dir() and _p not in sys.path:
        sys.path.insert(0, _p)

import workspace_guard as wg  # noqa: E402

PARSER_VERSION = "1.4.0"

DEFAULT_EXCLUDE_DIRS = {
    ".git",
    ".svn",
    ".hg",
    "__pycache__",
    "node_modules",
    ".venv",
    "venv",
    ".cache",
}

NOISE_FILE_PREFIXES = ("~$", "._")
NOISE_FILE_NAMES = {".DS_Store", "Thumbs.db", "desktop.ini"}

SUPPORTED_TEXT_EXTS = {".md", ".txt", ".csv", ".tsv", ".json", ".log", ".yaml", ".yml"}
SUPPORTED_HTML_EXTS = {".html", ".htm"}
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".gif", ".bmp", ".heic", ".tiff", ".tif"}
SUMMARY_SHEET_KEYWORDS = ("汇总", "合计", "总计", "统计", "总览", "summary", "total", "kpi", "okr")
BACKUP_DIR_KEYWORDS = ("备份", "backup", "bak", "归档旧", "old", "archive", "历史备份")

SECRET_POSITIVE_RE = re.compile(
    r"(?:绝密|机密|秘密\s*[★*]|内部资料|工作秘密|不得外传|严禁外传|严禁转发|涉密文件)"
)
SECRET_BENIGN_RE = re.compile(r"(?:保密工作|保密制度|保密协议|保密教育|保密培训|秘密武器)")

DEFAULT_MAX_FILE_BYTES = 50 * 1024 * 1024  # 50 MB raw file safety cap
DEFAULT_MAX_XML_PART_BYTES = 25 * 1024 * 1024  # 25 MB per inner OOXML entry
DEFAULT_MAX_OOXML_TOTAL_BYTES = 60 * 1024 * 1024


@dataclass
class ZipBudget:
    """Cumulative budget shared across nested archives and OOXML parts."""

    max_depth: int = 2
    max_bytes: int = 20 * 1024 * 1024
    max_entries: int = 100
    used_bytes: int = 0
    used_entries: int = 0


def optional_packages_status() -> Dict[str, bool]:
    pkgs: Dict[str, bool] = {}
    # Never __import__("markitdown") in the parent process (especially zero-write validate);
    # markitdown is imported ONLY inside the isolated child process when tmp_dir is active.
    pkgs["markitdown"] = importlib.util.find_spec("markitdown") is not None
    for name in ("pypdf", "xlrd", "fitz"):
        try:
            __import__(name)
            pkgs[name] = True
        except Exception:
            pkgs[name] = False
    return pkgs


def parser_signature(pkgs: Dict[str, bool]) -> str:
    active = ",".join(sorted(k for k, v in pkgs.items() if v)) or "stdlib"
    return f"{PARSER_VERSION}:{active}"


class _HTMLTextExtractor(html.parser.HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self._skip_depth = 0
        self._chunks: List[str] = []

    def handle_starttag(self, tag: str, attrs: List[Tuple[str, Optional[str]]]) -> None:
        if tag.lower() in ("script", "style", "noscript"):
            self._skip_depth += 1
        elif tag.lower() in ("p", "br", "div", "li", "tr", "h1", "h2", "h3", "h4", "h5", "h6"):
            self._chunks.append("\n")

    def handle_endtag(self, tag: str) -> None:
        if tag.lower() in ("script", "style", "noscript") and self._skip_depth > 0:
            self._skip_depth -= 1

    def handle_data(self, data: str) -> None:
        if self._skip_depth == 0:
            self._chunks.append(data)

    def text(self) -> str:
        raw = "".join(self._chunks)
        lines = [line.strip() for line in raw.splitlines()]
        return "\n".join(line for line in lines if line)


def decode_bytes(raw: bytes) -> Tuple[str, str]:
    if raw.startswith(b"\xef\xbb\xbf"):
        return raw[3:].decode("utf-8", errors="replace"), ""
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        try:
            return raw.decode("utf-16"), ""
        except UnicodeDecodeError:
            return raw.decode("utf-16", errors="replace"), "utf16_decode_errors"
    if raw.startswith((b"\xff\xfe\x00\x00", b"\x00\x00\xfe\xff")):
        return raw.decode("utf-32", errors="replace"), ""

    if len(raw) >= 4 and raw.count(b"\x00") > len(raw) * 0.25:
        even_nulls = sum(1 for i in range(0, len(raw), 2) if raw[i] == 0)
        odd_nulls = sum(1 for i in range(1, len(raw), 2) if raw[i] == 0)
        enc_guess = "utf-16-le" if odd_nulls > even_nulls * 2 else ("utf-16-be" if even_nulls > odd_nulls * 2 else "")
        if enc_guess:
            try:
                return raw.decode(enc_guess), ""
            except UnicodeDecodeError:
                pass
        return "", "likely_binary_or_unrecognized_encoding"

    for enc in ("utf-8", "gb18030", "gbk"):
        try:
            return raw.decode(enc), ""
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace"), "replacement_chars_used"


def detect_secret_signals(text: str) -> List[str]:
    cleaned = SECRET_BENIGN_RE.sub("", text)
    return sorted(set(SECRET_POSITIVE_RE.findall(cleaned)))


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def iso_mtime(path: Path) -> str:
    try:
        ts = path.stat().st_mtime
        return dt.datetime.fromtimestamp(ts).strftime("%Y-%m-%d %H:%M:%S")
    except OSError:
        return ""


def _read_zip_member_bounded(
    zf: zipfile.ZipFile,
    name: str,
    limit: int = DEFAULT_MAX_XML_PART_BYTES,
    budget: Optional[ZipBudget] = None,
) -> bytes:
    info = zf.getinfo(name)
    if info.file_size > limit:
        raise ValueError(f"ooxml_part_too_large:{name}({info.file_size}>{limit})")
    if budget is not None:
        if budget.used_bytes + info.file_size > budget.max_bytes:
            raise ValueError(f"ooxml_cumulative_budget_exceeded:{name}")
    with zf.open(info, "r") as fh:
        data = fh.read(limit + 1)
    if len(data) > limit:
        raise ValueError(f"ooxml_part_exceeded_limit:{name}")
    if budget is not None:
        budget.used_bytes += len(data)
        if budget.used_bytes > budget.max_bytes:
            raise ValueError(f"ooxml_cumulative_budget_exceeded:{name}")
    return data


def parse_ooxml_core_props(zf: zipfile.ZipFile, budget: Optional[ZipBudget] = None) -> Dict[str, str]:
    meta = {"author": "", "internal_created": "", "internal_modified": ""}
    if "docProps/core.xml" not in zf.namelist():
        return meta
    try:
        root = ET.fromstring(_read_zip_member_bounded(zf, "docProps/core.xml", 1024 * 1024, budget))
    except Exception:
        return meta
    for elem in root.iter():
        tag = elem.tag.split("}")[-1].lower()
        val = (elem.text or "").strip()
        if not val:
            continue
        if tag == "creator":
            meta["author"] = val
        elif tag == "created":
            meta["internal_created"] = val
        elif tag == "modified":
            meta["internal_modified"] = val
    return meta


def _extract_word_visible_text(elem: ET.Element) -> str:
    parts: List[str] = []

    def walk(node: ET.Element) -> None:
        tag = node.tag.split("}")[-1]
        if tag in ("del", "moveFrom", "instrText", "delText"):
            return
        if tag == "t" and node.text:
            parts.append(node.text)
            return
        if tag == "tab":
            parts.append("\t")
            return
        if tag == "br":
            parts.append(" ")
            return
        for child in node:
            walk(child)

    walk(elem)
    return "".join(parts).strip()


def extract_docx_bytes(raw: bytes) -> Dict[str, Any]:
    try:
        zf = zipfile.ZipFile(io.BytesIO(raw))
    except Exception as exc:
        return {"status": "failed", "text": "", "unread_units": [{"unit": "file", "reason": f"invalid_docx:{exc}"}], "metadata": {}}

    budget = ZipBudget(max_depth=1, max_bytes=DEFAULT_MAX_OOXML_TOTAL_BYTES, max_entries=500)
    with zf:
        meta = parse_ooxml_core_props(zf, budget)
        parts: List[str] = []
        unread: List[Dict[str, str]] = []

        hf_names = sorted(n for n in zf.namelist() if re.match(r"^word/(header|footer)\d*\.xml$", n))
        for hf in hf_names:
            try:
                root = ET.fromstring(_read_zip_member_bounded(zf, hf, DEFAULT_MAX_XML_PART_BYTES, budget))
                lines = [t for t in (_extract_word_visible_text(p) for p in root.iter() if p.tag.endswith("}p")) if t]
                if lines:
                    parts.append(f"[{hf}]\n" + "\n".join(lines))
            except Exception as exc:
                unread.append({"unit": hf, "reason": f"xml_error:{exc}"})

        if "word/document.xml" not in zf.namelist():
            return {"status": "failed", "text": "\n".join(parts), "unread_units": [{"unit": "word/document.xml", "reason": "missing_document_xml"}], "metadata": meta}

        try:
            doc_root = ET.fromstring(_read_zip_member_bounded(zf, "word/document.xml", DEFAULT_MAX_XML_PART_BYTES, budget))
        except Exception as exc:
            return {"status": "failed", "text": "\n".join(parts), "unread_units": [{"unit": "word/document.xml", "reason": f"xml_error:{exc}"}], "metadata": meta}

        body = next((child for child in doc_root if child.tag.endswith("}body")), doc_root)
        img_count = sum(1 for el in doc_root.iter() if el.tag.endswith("}blip") or el.tag.endswith("}imagedata"))

        doc_lines: List[str] = []
        p_counter = 0

        def walk_block_container(container: ET.Element) -> None:
            nonlocal p_counter
            for child in container:
                tag = child.tag.split("}")[-1]
                if tag == "p":
                    t = _extract_word_visible_text(child)
                    if t:
                        p_counter += 1
                        doc_lines.append(f"P{p_counter}: {t}")
                elif tag == "tbl":
                    for row in child:
                        if not row.tag.endswith("}tr"):
                            continue
                        cells = []
                        for tc in row:
                            if tc.tag.endswith("}tc"):
                                cell_text = " ".join(
                                    _extract_word_visible_text(p)
                                    for p in tc.iter()
                                    if p.tag.endswith("}p")
                                ).strip()
                                cells.append(cell_text)
                        if any(cells):
                            p_counter += 1
                            doc_lines.append(f"P{p_counter}: | " + " | ".join(cells) + " |")
                else:
                    walk_block_container(child)

        walk_block_container(body)

        if doc_lines:
            parts.append("[word/document.xml]\n" + "\n".join(doc_lines))

        full_text = "\n\n".join(parts).strip()
        if not full_text and img_count > 0:
            unread.append({"unit": "body", "reason": f"image_only_docx({img_count}_images)"})
            return {"status": "failed", "text": "", "unread_units": unread, "metadata": meta}
        if not full_text:
            unread.append({"unit": "body", "reason": "empty_docx"})
            return {"status": "failed", "text": "", "unread_units": unread, "metadata": meta}
        if img_count > 0:
            unread.append({"unit": "body_images", "reason": f"contains_{img_count}_embedded_images_not_ocred"})

        status = "partial" if unread else "extracted"
        return {"status": status, "text": full_text, "unread_units": unread, "metadata": meta}


def _ordered_pptx_slides(zf: zipfile.ZipFile, budget: ZipBudget) -> List[Tuple[int, str]]:
    rels_map: Dict[str, str] = {}
    if "ppt/_rels/presentation.xml.rels" in zf.namelist():
        try:
            rroot = ET.fromstring(_read_zip_member_bounded(zf, "ppt/_rels/presentation.xml.rels", 1024 * 1024, budget))
            for rel in rroot:
                rid = rel.attrib.get("Id", "")
                target = rel.attrib.get("Target", "").lstrip("/")
                if target and not target.startswith("ppt/"):
                    target = posixpath.normpath(posixpath.join("ppt", target))
                if rid and target:
                    rels_map[rid] = target
        except Exception:
            pass

    ordered: List[Tuple[int, str]] = []
    if "ppt/presentation.xml" in zf.namelist() and rels_map:
        try:
            proot = ET.fromstring(_read_zip_member_bounded(zf, "ppt/presentation.xml", 2 * 1024 * 1024, budget))
            idx = 0
            for el in proot.iter():
                if el.tag.endswith("}sldId"):
                    rid = ""
                    for k, v in el.attrib.items():
                        if k.endswith("}id") or k == "r:id":
                            rid = v
                            break
                    target = rels_map.get(rid, "")
                    if target and target in zf.namelist():
                        idx += 1
                        ordered.append((idx, target))
        except Exception:
            ordered = []

    if ordered:
        return ordered

    fallback: List[Tuple[int, str]] = []
    for name in zf.namelist():
        m = re.match(r"^ppt/slides/slide(\d+)\.xml$", name)
        if m:
            fallback.append((int(m.group(1)), name))
    fallback.sort(key=lambda x: x[0])
    return fallback


def extract_pptx_bytes(raw: bytes) -> Dict[str, Any]:
    try:
        zf = zipfile.ZipFile(io.BytesIO(raw))
    except Exception as exc:
        return {"status": "failed", "text": "", "unread_units": [{"unit": "file", "reason": f"invalid_pptx:{exc}"}], "metadata": {}}

    budget = ZipBudget(max_depth=1, max_bytes=DEFAULT_MAX_OOXML_TOTAL_BYTES, max_entries=1000)
    with zf:
        meta = parse_ooxml_core_props(zf, budget)
        slide_entries = _ordered_pptx_slides(zf, budget)
        if not slide_entries:
            return {"status": "failed", "text": "", "unread_units": [{"unit": "slides", "reason": "no_slides_found"}], "metadata": meta}

        parts: List[str] = []
        unread: List[Dict[str, str]] = []
        extracted_slides = 0
        all_raw_texts: List[str] = []

        for idx, slide_path in slide_entries:
            try:
                sroot = ET.fromstring(_read_zip_member_bounded(zf, slide_path, DEFAULT_MAX_XML_PART_BYTES, budget))
            except Exception as exc:
                unread.append({"unit": f"Slide {idx}", "reason": f"xml_error:{exc}"})
                continue

            texts = [t.text.strip() for t in sroot.iter() if t.tag.endswith("}t") and t.text and t.text.strip()]
            slide_text = "\n".join(texts).strip()
            pic_count = sum(1 for el in sroot.iter() if el.tag.endswith("}pic") or el.tag.endswith("}blip"))
            chart_count = sum(1 for el in sroot.iter() if el.tag.endswith("}chart"))

            notes_text = ""
            slide_base = posixpath.basename(slide_path)
            rels_path = f"ppt/slides/_rels/{slide_base}.rels"
            if rels_path in zf.namelist():
                try:
                    rroot = ET.fromstring(_read_zip_member_bounded(zf, rels_path, 1024 * 1024, budget))
                    for rel in rroot:
                        target = rel.attrib.get("Target", "")
                        if "notesSlide" in target:
                            norm = posixpath.normpath(posixpath.join("ppt/slides", target))
                            if norm in zf.namelist():
                                nroot = ET.fromstring(_read_zip_member_bounded(zf, norm, DEFAULT_MAX_XML_PART_BYTES, budget))
                                nlines = [t.text.strip() for t in nroot.iter() if t.tag.endswith("}t") and t.text and t.text.strip()]
                                if nlines:
                                    notes_text = "\n[演讲者备注] " + " ".join(nlines)
                except Exception:
                    pass

            if slide_text:
                all_raw_texts.append(slide_text)
            if notes_text:
                all_raw_texts.append(notes_text)

            if not slide_text and not notes_text and pic_count == 0 and chart_count == 0:
                unread.append({"unit": f"Slide {idx}", "reason": "empty_slide"})
            elif len(slide_text) < 15 and (pic_count > 0 or chart_count > 0):
                unread.append({
                    "unit": f"Slide {idx}",
                    "reason": f"image_or_chart_only_slide(pics={pic_count},charts={chart_count})",
                })
            else:
                extracted_slides += 1
                if pic_count > 0 or chart_count > 0:
                    unread.append({
                        "unit": f"Slide {idx}",
                        "reason": f"contains_unparsed_visuals(pics={pic_count},charts={chart_count})",
                    })

            if slide_text or notes_text:
                parts.append(f"[Slide {idx}]\n{slide_text}{notes_text}".strip())

        pre_secrets = detect_secret_signals("\n".join(all_raw_texts))
        if extracted_slides == 0 and unread:
            status = "failed"
        elif unread:
            status = "partial"
        else:
            status = "extracted"

        return {
            "status": status,
            "text": "\n\n".join(parts),
            "unread_units": unread,
            "metadata": meta,
            "precomputed_secrets": pre_secrets,
        }


def _col_letters_to_index(ref: str) -> int:
    letters = "".join(ch for ch in ref if ch.isalpha()).upper()
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return max(idx - 1, 0)


def _index_to_col_letters(idx: int) -> str:
    res = ""
    n = idx + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res


def _parse_col_spec(spec: str) -> Optional[Tuple[int, int]]:
    """Parse col spec like 'A:ZZ', '95:110', or 'CW:CZ' into 0-based inclusive range."""
    if not spec or spec.lower() == "all":
        return None
    if ":" not in spec:
        c = _col_letters_to_index(spec) if spec.isalpha() else max(int(spec) - 1, 0)
        return c, c
    a, b = spec.split(":", 1)
    def parse_one(tok: str, default_val: int) -> int:
        tok = tok.strip()
        if not tok:
            return default_val
        if tok.isalpha():
            return _col_letters_to_index(tok)
        return max(int(tok) - 1, 0)
    return parse_one(a, 0), parse_one(b, 16383)


def _load_xlsx_styles(zf: zipfile.ZipFile, budget: ZipBudget) -> List[str]:
    if "xl/styles.xml" not in zf.namelist():
        return []
    builtin = {
        9: "0%",
        10: "0.00%",
        14: "yyyy-mm-dd",
        15: "d-mmm-yy",
        16: "d-mmm",
        17: "mmm-yy",
        22: "yyyy-mm-dd hh:mm",
    }
    try:
        root = ET.fromstring(_read_zip_member_bounded(zf, "xl/styles.xml", 4 * 1024 * 1024, budget))
    except Exception:
        return []

    custom_fmts: Dict[int, str] = {}
    for el in root.iter():
        if el.tag.endswith("}numFmt"):
            nid = el.attrib.get("numFmtId", "")
            code = el.attrib.get("formatCode", "")
            if nid.isdigit():
                custom_fmts[int(nid)] = code

    xf_formats: List[str] = []
    for el in root.iter():
        if el.tag.endswith("}cellXfs"):
            for xf in el:
                if xf.tag.endswith("}xf"):
                    nid_str = xf.attrib.get("numFmtId", "0")
                    nid = int(nid_str) if nid_str.isdigit() else 0
                    xf_formats.append(custom_fmts.get(nid, builtin.get(nid, "")))
            break
    return xf_formats


def _split_excel_format_sections(fmt_code: str) -> List[str]:
    """Split an Excel custom numFmt code on unquoted, unescaped, non-bracket ';'."""
    sections: List[str] = []
    buf: List[str] = []
    in_quotes = False
    in_bracket = False
    escaped = False
    for ch in fmt_code:
        if escaped:
            buf.append(ch)
            escaped = False
            continue
        if in_quotes:
            buf.append(ch)
            if ch == '"':
                in_quotes = False
            continue
        if in_bracket:
            buf.append(ch)
            if ch == "]":
                in_bracket = False
            continue
        if ch == "\\":
            buf.append(ch)
            escaped = True
        elif ch == '"':
            buf.append(ch)
            in_quotes = True
        elif ch == "[":
            buf.append(ch)
            in_bracket = True
        elif ch == ";":
            sections.append("".join(buf))
            buf = []
        else:
            buf.append(ch)
    sections.append("".join(buf))
    return sections


def _select_excel_format_section(fmt_code: str, val_text: str) -> Optional[str]:
    """
    Pick the active Excel format section for numeric val_text:
    - 1 section: section 0
    - 2 sections: >=0 -> section 0, <0 -> section 1
    - 3+ sections: >0 -> section 0, <0 -> section 1, ==0 -> section 2
    Returns None if section has custom numeric condition brackets like [>100] (ambiguous).
    """
    sections = _split_excel_format_sections(fmt_code)
    if any(re.search(r"\[(?:<=|>=|<>|<|>|=)\s*[+-]?\d", s) for s in sections):
        return None
    if len(sections) == 1:
        return sections[0]
    try:
        num = Decimal(val_text)
    except InvalidOperation:
        return sections[0]
    if len(sections) == 2:
        return sections[0] if num >= 0 else sections[1]
    if num > 0:
        return sections[0]
    if num < 0:
        return sections[1]
    return sections[2]


def _parse_excel_numeric_section(sec: str) -> Dict[str, Any]:
    """
    Parse one Excel number format section cleanly into:
    - active: unquoted, unbracketed format tokens (outside "...", [...], \\x, _x, *x)
    - prefix: literal text strictly before the single numeric placeholder block
    - suffix: literal text strictly after the single numeric placeholder block
    - seen_num, multi_num_block, unsupported_inline
    """
    active: List[str] = []
    prefix: List[str] = []
    suffix: List[str] = []
    seen_num = False
    ended_num = False
    multi_num_block = False
    unsupported_inline = False

    i = 0
    n = len(sec)
    while i < n:
        ch = sec[i]
        if ch == '"':
            if seen_num:
                ended_num = True
            lit_buf: List[str] = []
            i += 1
            while i < n:
                if sec[i] == '"':
                    i += 1
                    break
                lit_buf.append(sec[i])
                i += 1
            lit = "".join(lit_buf)
            if not seen_num:
                prefix.append(lit)
            else:
                suffix.append(lit)
        elif ch == "[":
            i += 1
            while i < n and sec[i] != "]":
                i += 1
            if i < n:
                i += 1
        elif ch == "\\":
            if i + 1 < n:
                ch2 = sec[i + 1]
                i += 2
                if not seen_num:
                    prefix.append(ch2)
                else:
                    ended_num = True
                    suffix.append(ch2)
            else:
                i += 1
        elif ch in ("_", "*"):
            i += 2 if i + 1 < n else 1
        elif ch in ("0", "#", "?", ".", ","):
            if ended_num:
                multi_num_block = True
            seen_num = True
            active.append(ch)
            i += 1
        elif ch == "%":
            if seen_num:
                ended_num = True
            active.append(ch)
            i += 1
        else:
            if ch in ("+", "-"):
                if not seen_num:
                    prefix.append(ch)
                else:
                    ended_num = True
                    suffix.append(ch)
                i += 1
                continue
            if ch == "(" and not seen_num:
                prefix.append(ch)
                i += 1
                continue
            if ch == ")" and seen_num:
                ended_num = True
                suffix.append(ch)
                i += 1
                continue
            if ch != " ":
                unsupported_inline = True
            if seen_num:
                ended_num = True
                if ch != " ":
                    suffix.append(ch)
            else:
                if ch != " ":
                    prefix.append(ch)
            active.append(ch)
            i += 1
    return {
        "active": "".join(active),
        "prefix": "".join(prefix),
        "suffix": "".join(suffix),
        "seen_num": seen_num,
        "multi_num_block": multi_num_block,
        "unsupported_inline": unsupported_inline,
    }


def _format_xlsx_numeric(val_text: str, fmt_code: str, date1904: bool = False) -> str:
    if not fmt_code or not val_text:
        return val_text
    sections = _split_excel_format_sections(fmt_code)
    sec = _select_excel_format_section(fmt_code, val_text)
    if sec is None:
        return f"{val_text} [格式:{fmt_code}]"
    parsed = _parse_excel_numeric_section(sec)
    active_fmt = parsed["active"]
    prefix_lit = parsed["prefix"]
    suffix_lit = parsed["suffix"]

    low_active = active_fmt.lower()
    if any(tok in low_active for tok in ("yyyy", "yy", "mm", "dd")) and "h" not in low_active:
        try:
            serial = float(val_text)
            if 0 <= serial <= 80000:
                base = dt.date(1904, 1, 1) if date1904 else dt.date(1899, 12, 30)
                d = base + dt.timedelta(days=int(serial))
                return f"{d.isoformat()} [Excel日期序号:{val_text}, 基准:{'1904' if date1904 else '1900'}]"
        except ValueError:
            pass

    if not parsed["seen_num"] or parsed["multi_num_block"] or parsed["unsupported_inline"]:
        return f"{val_text} [格式:{fmt_code}]"

    if "," in active_fmt and re.search(r"(?<![0#?,]),", active_fmt):
        return f"{val_text} [格式:{fmt_code}]"
    scale_commas = sum(len(m.group(1)) for m in re.finditer(r"[0#?](,+)(?![0#?])", active_fmt))

    try:
        d_val = Decimal(val_text)
    except (ValueError, InvalidOperation):
        return f"{val_text} [格式:{fmt_code}]"

    # In multi-section Excel formats (positive;negative[;zero]), Excel suppresses implicit '-' when formatting negative section
    suppressed_neg = len(sections) >= 2 and d_val < 0
    if suppressed_neg:
        d_val = abs(d_val)

    if scale_commas > 0:
        d_val = d_val / (Decimal(1000) ** scale_commas)
    pct_ops = active_fmt.count("%")
    if pct_ops > 0:
        d_val = d_val * (Decimal(100) ** pct_ops)

    num_str = format(d_val, "f")
    if "." in num_str:
        num_str = num_str.rstrip("0").rstrip(".")
    pct_mark = "%" if pct_ops > 0 else ""

    if pct_ops > 0 or scale_commas > 0 or prefix_lit or suffix_lit or suppressed_neg:
        rendered_val = f"{prefix_lit}{num_str}{pct_mark}{suffix_lit}"
        return f"{rendered_val} [原值:{val_text}, 格式:{fmt_code}]"
    return val_text


def _load_xlsx_sheets(zf: zipfile.ZipFile, budget: ZipBudget) -> Tuple[List[Tuple[str, str]], List[str], List[str], bool]:
    """Return (sheets, sharedStrings, xf_formats, date1904). Raises if sharedStrings fails so secret check never skips."""
    shared: List[str] = []
    if "xl/sharedStrings.xml" in zf.namelist():
        raw_ss = _read_zip_member_bounded(zf, "xl/sharedStrings.xml", DEFAULT_MAX_XML_PART_BYTES, budget)
        for _, elem in ET.iterparse(io.BytesIO(raw_ss), events=("end",)):
            if elem.tag.endswith("}si"):
                shared.append("".join(el.text or "" for el in elem.iter() if el.tag.endswith("}t")))
                elem.clear()

    rels_map: Dict[str, str] = {}
    if "xl/_rels/workbook.xml.rels" in zf.namelist():
        try:
            rroot = ET.fromstring(_read_zip_member_bounded(zf, "xl/_rels/workbook.xml.rels", 1024 * 1024, budget))
            for rel in rroot:
                rid = rel.attrib.get("Id", "")
                target = rel.attrib.get("Target", "").lstrip("/")
                if target and not target.startswith("xl/"):
                    target = posixpath.normpath(posixpath.join("xl", target))
                if rid and target:
                    rels_map[rid] = target
        except Exception:
            pass

    sheets: List[Tuple[str, str]] = []
    date1904 = False
    if "xl/workbook.xml" in zf.namelist():
        wroot = ET.fromstring(_read_zip_member_bounded(zf, "xl/workbook.xml", 2 * 1024 * 1024, budget))
        for el in wroot.iter():
            if el.tag.endswith("}workbookPr"):
                if el.attrib.get("date1904", "").lower() in ("1", "true"):
                    date1904 = True
            elif el.tag.endswith("}sheet"):
                name = el.attrib.get("name", "Sheet")
                rid = ""
                for k, v in el.attrib.items():
                    if k.endswith("}id") or k == "r:id":
                        rid = v
                        break
                path = rels_map.get(rid, "")
                if path and path in zf.namelist():
                    sheets.append((name, path))

    if not sheets:
        for name in sorted(zf.namelist()):
            if re.match(r"^xl/worksheets/sheet\d+\.xml$", name):
                sheets.append((posixpath.basename(name), name))

    xf_formats = _load_xlsx_styles(zf, budget)
    return sheets, shared, xf_formats, date1904


_FULLWIDTH_MATCH_TRANS = str.maketrans({
    "０": "0", "１": "1", "２": "2", "３": "3", "４": "4",
    "５": "5", "６": "6", "７": "7", "８": "8", "９": "9",
    "＋": "+", "－": "-", "−": "-", "．": ".", "％": "%",
    "（": "(", "）": ")",
})


def _norm_match_str(text: str) -> str:
    """
    Normalize whitespace and fullwidth numeric/sign/percent symbols for matching only,
    while preserving column tabs ('\\t') and whitespace separating numeric digits so
    '8\\t0万元' NEVER fuses into '80万元', whereas '80 万元' matches '80万元'.
    """
    s = (text or "").translate(_FULLWIDTH_MATCH_TRANS)
    s = s.replace("\t", "\u241f")
    s = re.sub(r"(?<=[0-9.])\s+(?=[0-9])", "\u241f", s)
    return re.sub(r"\s+", "", s)


def quote_matches_text(haystack: str, raw_quote: str) -> bool:
    """
    Whitespace-insensitive quote matcher with strict numeric token boundaries:
    - Normalizes fullwidth digits/signs/percent (e.g. U+FF0D '－', '−', '０-９', '％').
    - Prevents '80' or '80万元' from matching '-80', '－80万元', '-180万元', '3.80万元', '80.5', or '80%'.
    - Still allows '80万元' inside prose like '实际节约80万元'.
    """
    q_norm = _norm_match_str(raw_quote)
    h_norm = _norm_match_str(haystack)
    if not q_norm or not h_norm:
        return False

    start = 0
    q_len = len(q_norm)
    starts_digit = q_norm[0].isdigit()
    starts_signed_digit = q_norm[0] in "+-" and q_len > 1 and q_norm[1].isdigit()
    ends_digit = q_norm[-1].isdigit()

    while True:
        idx = h_norm.find(q_norm, start)
        if idx == -1:
            return False

        ok = True
        if idx > 0:
            prev_ch = h_norm[idx - 1]
            if starts_digit:
                if prev_ch.isdigit() or prev_ch in "+-.":
                    ok = False
                elif prev_ch == "," and idx >= 2 and h_norm[idx - 2].isdigit():
                    # Thousands separator comma like '1,800万元', NOT '项目甲,80万元'
                    ok = False
            elif starts_signed_digit and (prev_ch.isdigit() or prev_ch == "."):
                ok = False

        end = idx + q_len
        if ok and end < len(h_norm):
            next_ch = h_norm[end]
            if ends_digit:
                if next_ch.isdigit() or next_ch == "%":
                    ok = False
                elif next_ch in ".," and end + 1 < len(h_norm) and h_norm[end + 1].isdigit():
                    ok = False
            if ok and q_norm[-1] not in "+-" and next_ch in "+-":
                # Block dropping a trailing accounting sign like '80万元-' -> '80万元'
                if end + 1 == len(h_norm) or not h_norm[end + 1].isalnum():
                    ok = False
        if ok and end < len(h_norm) and h_norm[end] == ")":
            # Prevent unclosed '(80万元' or bare '80万元' from matching '(80万元)'!
            if (idx > 0 and h_norm[idx - 1] == "(" and not (q_norm.startswith("(") and q_norm.endswith(")"))) or (
                q_norm.startswith("(") and not q_norm.endswith(")")
            ):
                ok = False

        if ok:
            return True
        start = idx + 1


def _cell_matches_quote(cell_val: str, raw_quote: str, norm_quote: str) -> bool:
    """
    Match quote against a single Excel cell's computed result value.
    - Pure numeric/percent quotes ('80', '-80', '99.999%') compare with Decimal exactness + strict sign + '%'.
    - Text/unit quotes ('80万元', '实际节约80万元') use quote_matches_text while strictly enforcing cell signs.
    """
    # Strip trailing metadata annotations ([公式:...], [原值:...], [Excel日期序号:...], [格式:...])
    primary_raw = re.split(r"\s+\[(?:公式|原值|Excel日期序号|格式):", cell_val.strip(), maxsplit=1)[0].strip()
    if not primary_raw:
        return False
    q_s = _norm_match_str(raw_quote)
    p_s = _norm_match_str(primary_raw)
    m_num = re.match(r"^([+-]?\d+(?:\.\d+)?)(%?)$", q_s)
    if m_num:
        m_cell = re.match(r"^([+-]?\d+(?:\.\d+)?)(%?)$", p_s)
        if not m_cell:
            return False
        if m_cell.group(2) != m_num.group(2):
            return False
        # Preserve sign strictly (80 != -80, even 0 vs -0)
        if q_s.startswith("-") != p_s.startswith("-"):
            return False
        try:
            return Decimal(m_cell.group(1)) == Decimal(m_num.group(1))
        except InvalidOperation:
            return False
    # Never allow positive unit quote ('80万元') to strip a cell-level accounting sign ('80万元-' or '(80万元)')
    if p_s.endswith("-") and not q_s.endswith("-"):
        return False
    if p_s.startswith("(") and p_s.endswith(")") and not (q_s.startswith("(") and q_s.endswith(")")):
        return False
    return quote_matches_text(primary_raw, raw_quote)


def _stream_xlsx_sheet(
    zf: zipfile.ZipFile,
    sheet_path: str,
    shared: List[str],
    xf_formats: List[str],
    date1904: bool,
    budget: ZipBudget,
    head_limit: Optional[int] = None,
    tail_limit: int = 5,
    row_window: Optional[Tuple[int, int]] = None,
    keep_rows: bool = True,
    quote_matcher: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """
    True streaming iterparse over an XLSX worksheet:
    - Scans EVERY row for secrets and uncached formulas without retaining discarded rows in RAM!
    - When keep_rows=False, retains zero rows (used for secret pre-scan or streaming quote match).
    """
    info = zf.getinfo(sheet_path)
    if info.file_size > DEFAULT_MAX_XML_PART_BYTES or budget.used_bytes + info.file_size > budget.max_bytes:
        raise ValueError(f"worksheet_budget_exceeded:{sheet_path}({info.file_size})")
    budget.used_bytes += info.file_size

    head_rows: List[Tuple[int, Dict[int, str]]] = []
    tail_rows: deque[Tuple[int, Dict[int, str]]] = deque(maxlen=max(tail_limit, 0))
    window_rows: List[Tuple[int, Dict[int, str]]] = []
    no_cache_formulas: List[Dict[str, str]] = []
    shared_formula_masters: Dict[str, str] = {}
    secret_hits: set[str] = set()
    total_non_empty = 0
    quote_matched = False

    with zf.open(info, "r") as fh:
        for _, elem in ET.iterparse(fh, events=("end",)):
            if not elem.tag.endswith("}row"):
                continue
            row_num_str = elem.attrib.get("r", "")
            row_num = int(row_num_str) if row_num_str.isdigit() else (total_non_empty + 1)
            cell_map: Dict[int, str] = {}
            verify_map: Dict[int, str] = {}
            max_col = -1

            for c_el in elem:
                if not c_el.tag.endswith("}c"):
                    continue
                ref = c_el.attrib.get("r", "")
                col_idx = _col_letters_to_index(ref) if ref else (max_col + 1)
                max_col = max(max_col, col_idx)
                ctype = c_el.attrib.get("t", "")
                style_str = c_el.attrib.get("s", "")
                fmt_code = xf_formats[int(style_str)] if style_str.isdigit() and int(style_str) < len(xf_formats) else ""

                has_formula = False
                formula_text = ""
                formula_type = ""
                shared_idx = ""
                val_text: Optional[str] = None
                inline_text = ""

                for child in c_el:
                    ctag = child.tag.split("}")[-1]
                    if ctag == "f":
                        has_formula = True
                        formula_text = (child.text or "").strip()
                        formula_type = child.attrib.get("t", "")
                        shared_idx = child.attrib.get("si", "")
                        if formula_type == "shared" and shared_idx and formula_text:
                            shared_formula_masters[shared_idx] = formula_text
                    elif ctag == "v":
                        val_text = (child.text or "").strip() if child.text is not None else ""
                    elif ctag == "is":
                        inline_text = "".join(t.text or "" for t in child.iter() if t.tag.endswith("}t"))

                eff_formula = formula_text
                if has_formula and not eff_formula and formula_type == "shared" and shared_idx:
                    base_f = shared_formula_masters.get(shared_idx, "")
                    eff_formula = f"SHARED(si={shared_idx},base={base_f})" if base_f else f"SHARED(si={shared_idx})"

                cell_ref = ref or f"{_index_to_col_letters(col_idx)}{row_num}"
                verify_val = ""
                if has_formula and (val_text is None or val_text == ""):
                    rendered = f"[FORMULA_NO_CACHE:{cell_ref}={eff_formula or 'FORMULA'}]"
                    no_cache_formulas.append({"cell": cell_ref, "formula": eff_formula or "FORMULA"})
                    verify_val = ""
                elif ctype == "s":
                    if val_text is None or not val_text.isdigit() or not (0 <= int(val_text) < len(shared)):
                        raise ValueError(f"missing_shared_string_index:{val_text}")
                    verify_val = shared[int(val_text)]
                    rendered = f"{verify_val} [公式:{eff_formula}]" if has_formula and eff_formula else verify_val
                elif ctype == "inlineStr":
                    verify_val = inline_text
                    rendered = f"{verify_val} [公式:{eff_formula}]" if has_formula and eff_formula else verify_val
                elif ctype == "b" and val_text is not None:
                    verify_val = "TRUE" if val_text == "1" else "FALSE"
                    rendered = f"{verify_val} [公式:{eff_formula}]" if has_formula and eff_formula else verify_val
                elif val_text is not None:
                    verify_val = _format_xlsx_numeric(val_text, fmt_code, date1904) if ctype in ("", "n") else val_text
                    rendered = f"{verify_val} [公式:{eff_formula}]" if has_formula and eff_formula else verify_val
                else:
                    verify_val = inline_text
                    rendered = f"{verify_val} [公式:{eff_formula}]" if has_formula and eff_formula else verify_val

                if has_formula and eff_formula:
                    secret_hits.update(detect_secret_signals(eff_formula))
                rendered = rendered.replace("\n", " ").strip()
                verify_clean = verify_val.replace("\n", " ").strip()
                if rendered:
                    cell_map[col_idx] = rendered
                    secret_hits.update(detect_secret_signals(rendered))
                if verify_clean:
                    verify_map[col_idx] = verify_clean

            if cell_map:
                total_non_empty += 1
                if quote_matcher is not None and not quote_matched and verify_map:
                    t_rows = quote_matcher.get("rows")
                    t_col = quote_matcher.get("col")
                    norm_q = quote_matcher["norm_quote"]
                    raw_q = quote_matcher.get("raw_quote", norm_q)
                    row_ok = t_rows is None or (t_rows[0] <= row_num <= t_rows[1])
                    if row_ok:
                        if t_col is not None:
                            cell_val = verify_map.get(t_col, "")
                            if cell_val and _cell_matches_quote(cell_val, raw_q, norm_q):
                                quote_matched = True
                        else:
                            if any(_cell_matches_quote(cv, raw_q, norm_q) for cv in verify_map.values()):
                                quote_matched = True
                            elif "|" in raw_q and not re.match(r"^[+-]?\d+(?:\.\d+)?%?$", _norm_match_str(raw_q)):
                                # Verify multi-cell 'A | B' quotes on STRICTLY contiguous physical columns!
                                parts = [p.strip() for p in raw_q.split("|")]
                                if len(parts) >= 2 and all(parts):
                                    for start_col in sorted(verify_map):
                                        if all(
                                            (start_col + j) in verify_map
                                            and _cell_matches_quote(
                                                verify_map[start_col + j],
                                                parts[j],
                                                re.sub(r"\s+", "", parts[j]),
                                            )
                                            for j in range(len(parts))
                                        ):
                                            quote_matched = True
                                            break
                if keep_rows:
                    if row_window is not None:
                        if row_window[0] <= row_num <= row_window[1]:
                            window_rows.append((row_num, cell_map))
                    elif head_limit is not None:
                        if len(head_rows) < head_limit:
                            head_rows.append((row_num, cell_map))
                        else:
                            tail_rows.append((row_num, cell_map))
                    else:
                        head_rows.append((row_num, cell_map))
            elem.clear()

    return {
        "total_non_empty": total_non_empty,
        "head_rows": window_rows if row_window is not None else head_rows,
        "tail_rows": list(tail_rows) if (keep_rows and row_window is None and head_limit is not None) else [],
        "no_cache_formulas": no_cache_formulas,
        "secret_hits": sorted(secret_hits),
        "quote_matched": quote_matched,
    }


def _render_sparse_row(
    cell_map: Dict[int, str],
    col_range: Optional[Tuple[int, int]] = None,
    max_cols_cap: Optional[int] = 40,
) -> Tuple[str, bool]:
    if not cell_map:
        return "", False
    if col_range is not None:
        lo, hi_req = col_range
        cols_present = sorted(c for c in cell_map if lo <= c <= hi_req)
        if not cols_present:
            return "(指定列范围内无非空单元格)", False
        return " | ".join(f"{_index_to_col_letters(c)}:{cell_map[c]}" for c in cols_present), False

    max_present = max(cell_map.keys())
    if max_cols_cap is None:
        if max_present < 30:
            return " | ".join(cell_map.get(i, "") for i in range(max_present + 1)), False
        return " | ".join(f"{_index_to_col_letters(c)}:{cell_map[c]}" for c in sorted(cell_map)), False

    hi = min(max_present + 1, max_cols_cap)
    vals = [cell_map.get(i, "") for i in range(hi)]
    truncated = max_present >= max_cols_cap
    if truncated:
        vals.append("... (更多列已截断，请用 read-excel --cols 回读)")
    return " | ".join(vals), truncated


def extract_xlsx_bytes(raw: bytes) -> Dict[str, Any]:
    try:
        zf = zipfile.ZipFile(io.BytesIO(raw))
    except Exception as exc:
        return {"status": "failed", "text": "", "unread_units": [{"unit": "file", "reason": f"invalid_xlsx:{exc}"}], "metadata": {}}

    budget = ZipBudget(max_depth=1, max_bytes=DEFAULT_MAX_OOXML_TOTAL_BYTES, max_entries=500)
    with zf:
        meta = parse_ooxml_core_props(zf, budget)
        try:
            sheets, shared, xf_formats, date1904 = _load_xlsx_sheets(zf, budget)
        except Exception as exc:
            return {
                "status": "failed",
                "text": "",
                "unread_units": [{"unit": "workbook", "reason": f"secret_check_incomplete_xml_error:{exc}"}],
                "metadata": meta,
            }

        if not sheets:
            return {"status": "failed", "text": "", "unread_units": [{"unit": "workbook", "reason": "no_sheets_found"}], "metadata": meta}

        parts: List[str] = [f"[工作表目录] {', '.join(name for name, _ in sheets)}"]
        unread: List[Dict[str, str]] = []
        all_no_cache: List[Dict[str, str]] = []
        full_secret_hits: set[str] = set()

        for sname, spath in sheets:
            full_secret_hits.update(detect_secret_signals(sname))
            is_summary = any(kw in sname.lower() for kw in SUMMARY_SHEET_KEYWORDS)
            limit = 40 if is_summary else 12
            try:
                sres = _stream_xlsx_sheet(
                    zf, spath, shared, xf_formats, date1904, budget,
                    head_limit=limit, tail_limit=5, keep_rows=True,
                )
            except Exception as exc:
                return {
                    "status": "failed",
                    "text": "",
                    "unread_units": [{"unit": f"Sheet:{sname}", "reason": f"secret_check_incomplete_xml_error:{exc}"}],
                    "metadata": meta,
                }

            full_secret_hits.update(sres["secret_hits"])
            for item in sres["no_cache_formulas"]:
                all_no_cache.append({"sheet": sname, **item})

            total_rows = sres["total_non_empty"]
            if total_rows == 0:
                parts.append(f"[Sheet: {sname}] (空表)")
                continue

            head = sres["head_rows"]
            tail = sres["tail_rows"]
            truncated_rows = total_rows > (len(head) + len(tail))
            if truncated_rows:
                unread.append({
                    "unit": f"Sheet:{sname}",
                    "reason": f"sampled_{len(head) + len(tail)}_of_{total_rows}_rows",
                })
                chosen = head + [(-1, {0: "... (中间行已抽样省略，正式引用数字请用 read-excel 回读全表口径) ..."})] + tail
            else:
                chosen = head + tail

            lines = [f"[Sheet: {sname}] (非空行数: {total_rows})"]
            if sres["no_cache_formulas"]:
                lines.append(f"[警告: 本页存在 {len(sres['no_cache_formulas'])} 个无缓存公式单元格，禁止把空缓存当 0]")
            sheet_cols_truncated = False
            for rnum, cmap in chosen:
                prefix = f"R{rnum}: " if rnum > 0 else ""
                rstr, ctrunc = _render_sparse_row(cmap, max_cols_cap=40)
                if ctrunc:
                    sheet_cols_truncated = True
                lines.append(prefix + rstr)
            if sheet_cols_truncated:
                unread.append({"unit": f"Sheet:{sname}", "reason": "columns_truncated_over_40"})
            parts.append("\n".join(lines))

        meta["formula_no_cache_count"] = len(all_no_cache)
        meta["date1904"] = date1904
        status = "partial" if unread else "extracted"
        return {
            "status": status,
            "text": "\n\n".join(parts),
            "unread_units": unread,
            "metadata": meta,
            "precomputed_secrets": sorted(full_secret_hits),
        }


def _xlrd_cell_to_text(book: Any, cell: Any) -> str:
    import xlrd  # type: ignore

    ctype = cell.ctype
    val = cell.value
    if ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
        return ""
    if ctype == xlrd.XL_CELL_BOOLEAN:
        return "TRUE" if val else "FALSE"
    if ctype == xlrd.XL_CELL_ERROR:
        return f"#ERR({xlrd.error_text_from_code.get(val, val)})"
    if ctype == xlrd.XL_CELL_DATE:
        try:
            dt_tuple = xlrd.xldate_as_tuple(val, book.datemode)
            y, m, d, hh, mm, ss = dt_tuple
            if hh == 0 and mm == 0 and ss == 0:
                return f"{y:04d}-{m:02d}-{d:02d}"
            return f"{y:04d}-{m:02d}-{d:02d} {hh:02d}:{mm:02d}:{ss:02d}"
        except Exception:
            return str(val)
    if ctype == xlrd.XL_CELL_NUMBER:
        if isinstance(val, float) and val.is_integer():
            return str(int(val))
        return str(val)
    return str(val).replace("\n", " ").strip()


def _read_xls_sheets_data(raw: bytes, pkgs: Dict[str, bool]) -> Dict[str, Any]:
    """Read legacy .xls workbook into structured sheet row maps completely in memory using vendored xlrd."""
    if not pkgs.get("xlrd"):
        raise RuntimeError("xlrd_unavailable")
    import xlrd  # type: ignore

    try:
        book = xlrd.open_workbook(file_contents=raw, formatting_info=True)
    except NotImplementedError:
        book = xlrd.open_workbook(file_contents=raw, formatting_info=False)
    try:
        meta = {
            "parser": "xlrd",
            "date1904": bool(book.datemode == 1),
        }
        sheets_out: List[Dict[str, Any]] = []
        full_secrets: set[str] = set()
        for idx in range(book.nsheets):
            sh = book.sheet_by_index(idx)
            full_secrets.update(detect_secret_signals(sh.name))
            merged = list(getattr(sh, "merged_cells", []) or [])
            rows_map: List[Tuple[int, Dict[int, str]]] = []
            for r in range(sh.nrows):
                cmap: Dict[int, str] = {}
                for c in range(sh.ncols):
                    txt = _xlrd_cell_to_text(book, sh.cell(r, c)).strip()
                    if txt:
                        cmap[c] = txt
                        full_secrets.update(detect_secret_signals(txt))
                if cmap:
                    rows_map.append((r + 1, cmap))
            sheets_out.append({
                "name": sh.name,
                "nrows": sh.nrows,
                "ncols": sh.ncols,
                "merged_cells": merged,
                "rows": rows_map,
            })
        return {"meta": meta, "sheets": sheets_out, "secret_hits": sorted(full_secrets)}
    finally:
        book.release_resources()


def extract_xls_bytes(raw: bytes, pkgs: Optional[Dict[str, bool]] = None) -> Dict[str, Any]:
    pkgs = pkgs or optional_packages_status()
    if not pkgs.get("xlrd"):
        return {
            "status": "failed",
            "text": "",
            "unread_units": [{"unit": "workbook", "reason": "xlrd_unavailable"}],
            "metadata": {},
        }
    try:
        parsed = _read_xls_sheets_data(raw, pkgs)
    except Exception as exc:
        return {
            "status": "failed",
            "text": "",
            "unread_units": [{"unit": "workbook", "reason": f"invalid_xls:{exc}"}],
            "metadata": {},
        }

    sheets = parsed["sheets"]
    meta = parsed["meta"]
    if not sheets:
        return {"status": "failed", "text": "", "unread_units": [{"unit": "workbook", "reason": "no_sheets_found"}], "metadata": meta}

    parts: List[str] = [f"[工作表目录] {', '.join(s['name'] for s in sheets)}"]
    unread: List[Dict[str, str]] = []
    for sh in sheets:
        sname = sh["name"]
        rows = sh["rows"]
        total_rows = len(rows)
        if total_rows == 0:
            parts.append(f"[Sheet: {sname}] (空表)")
            continue
        is_summary = any(kw in sname.lower() for kw in SUMMARY_SHEET_KEYWORDS)
        limit = 40 if is_summary else 12
        if total_rows > limit + 5:
            head = rows[:limit]
            tail = rows[-5:]
            unread.append({"unit": f"Sheet:{sname}", "reason": f"sampled_{len(head) + len(tail)}_of_{total_rows}_rows"})
            chosen = head + [(-1, {0: "... (中间行已抽样省略，正式引用数字请用 read-excel 回读全表口径) ..."})] + tail
        else:
            chosen = rows
        lines = [f"[Sheet: {sname}] (非空行数: {total_rows}, 合并区: {len(sh['merged_cells'])})"]
        sheet_cols_truncated = False
        for rnum, cmap in chosen:
            prefix = f"R{rnum}: " if rnum > 0 else ""
            rstr, ctrunc = _render_sparse_row(cmap, max_cols_cap=40)
            if ctrunc:
                sheet_cols_truncated = True
            lines.append(prefix + rstr)
        if sheet_cols_truncated:
            unread.append({"unit": f"Sheet:{sname}", "reason": "columns_truncated_over_40"})
        parts.append("\n".join(lines))

    return {
        "status": "partial" if unread else "extracted",
        "text": "\n\n".join(parts),
        "unread_units": unread,
        "metadata": meta,
        "precomputed_secrets": parsed["secret_hits"],
    }


def _decode_pdf_literal(raw_token: bytes) -> str:
    out = bytearray()
    i = 0
    while i < len(raw_token):
        b = raw_token[i]
        if b == 0x5C and i + 1 < len(raw_token):
            nxt = raw_token[i + 1]
            escape_map = {ord("n"): 10, ord("r"): 13, ord("t"): 9, ord("b"): 8, ord("f"): 12, ord("("): 40, ord(")"): 41, ord("\\"): 92}
            if nxt in escape_map:
                out.append(escape_map[nxt])
                i += 2
                continue
            if 48 <= nxt <= 55:
                oct_digits = raw_token[i + 1 : i + 4]
                m = re.match(rb"[0-7]{1,3}", oct_digits)
                if m:
                    out.append(int(m.group(0), 8) & 0xFF)
                    i += 1 + len(m.group(0))
                    continue
        out.append(b)
        i += 1
    data = bytes(out)
    if data.startswith(b"\xfe\xff"):
        return data[2:].decode("utf-16-be", errors="ignore")
    for enc in ("utf-8", "gb18030", "latin-1"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    return ""


def _extract_pdf_text_from_stream(stream_bytes: bytes) -> str:
    chunks: List[str] = []
    for m in re.finditer(rb"\((?:\\.|[^\\()])*\)\s*Tj|\[(.*?)\]\s*TJ|<([0-9A-Fa-f\s]+)>\s*Tj", stream_bytes, re.S):
        full = m.group(0)
        if full.endswith(b"TJ") and m.group(1) is not None:
            inner = m.group(1)
            for sm in re.finditer(rb"\((?:\\.|[^\\()])*\)|<([0-9A-Fa-f\s]+)>", inner):
                tok = sm.group(0)
                if tok.startswith(b"("):
                    chunks.append(_decode_pdf_literal(tok[1:-1]))
                else:
                    hex_str = re.sub(rb"\s+", b"", sm.group(1) or b"")
                    if len(hex_str) >= 4:
                        try:
                            bval = bytes.fromhex(hex_str.decode("ascii"))
                            if bval.startswith(b"\xfe\xff") or (len(bval) % 2 == 0 and b"\x00" in bval):
                                chunks.append(bval.decode("utf-16-be", errors="ignore"))
                        except Exception:
                            pass
        elif full.startswith(b"<") and m.group(2) is not None:
            hex_str = re.sub(rb"\s+", b"", m.group(2))
            try:
                bval = bytes.fromhex(hex_str.decode("ascii"))
                if bval.startswith(b"\xfe\xff") or (len(bval) % 2 == 0 and b"\x00" in bval):
                    chunks.append(bval.decode("utf-16-be", errors="ignore"))
            except Exception:
                pass
        else:
            chunks.append(_decode_pdf_literal(full[1 : full.rfind(b")")]))

    text = "".join(chunks)
    text = "".join(ch for ch in text if ch.isprintable() or ch in "\n\t")
    return re.sub(r"\s+", " ", text).strip()


def _ordered_pdf_pages(obj_map: Dict[int, bytes]) -> Tuple[List[Tuple[int, bytes]], bool]:
    visited: set[int] = set()
    ordered: List[Tuple[int, bytes]] = []

    def walk_node(oid: int) -> None:
        if oid in visited or oid not in obj_map:
            return
        visited.add(oid)
        body = obj_map[oid]
        if re.search(rb"/Type\s*/Pages\b", body):
            kids_m = re.search(rb"/Kids\s*\[(.*?)\]", body, re.S)
            if kids_m:
                for kid in re.findall(rb"(\d+)\s+\d+\s+R", kids_m.group(1)):
                    walk_node(int(kid))
        elif re.search(rb"/Type\s*/Page\b(?!s)", body):
            ordered.append((oid, body))

    root_pages_id: Optional[int] = None
    for oid, body in obj_map.items():
        if re.search(rb"/Type\s*/Catalog\b", body):
            pm = re.search(rb"/Pages\s+(\d+)\s+\d+\s+R", body)
            if pm:
                root_pages_id = int(pm.group(1))
                break

    if root_pages_id is not None:
        walk_node(root_pages_id)
        if ordered:
            return ordered, True

    fallback = [(oid, obj_map[oid]) for oid in sorted(obj_map) if re.search(rb"/Type\s*/Page\b(?!s)", obj_map[oid])]
    return fallback, False


def _pdf_page_has_images(page: Any) -> bool:
    try:
        imgs = getattr(page, "images", None)
        if imgs is not None and len(imgs) > 0:
            return True
    except Exception:
        pass
    try:
        res = page.get("/Resources")
        if res and hasattr(res, "get") and res.get("/XObject"):
            return True
    except Exception:
        pass
    return False


def extract_pdf_via_pdfkit(
    raw: bytes,
    real_path: Optional[Path] = None,
    tmp_dir: Optional[Path] = None,
) -> Optional[Dict[str, Any]]:
    """macOS native PDFKit fallback via /usr/bin/osascript (JXA), keeping sources read-only."""
    if sys.platform != "darwin" or not Path("/usr/bin/osascript").exists():
        return None
    target_path: Optional[Path] = real_path if (real_path is not None and real_path.exists()) else None
    temp_file: Optional[Path] = None
    try:
        if target_path is None:
            if tmp_dir is None:
                return None
            if tmp_dir.is_symlink():
                return None
            tmp_dir.mkdir(parents=True, exist_ok=True)
            fd, tname = tempfile.mkstemp(prefix=".pdfkit_", suffix=".pdf", dir=str(tmp_dir.resolve()))
            os.chmod(fd, 0o600)
            with os.fdopen(fd, "wb") as fh:
                fh.write(raw)
            temp_file = Path(tname)
            target_path = temp_file

        jxa = (
            'ObjC.import("PDFKit"); ObjC.import("Foundation");\n'
            'function run(argv) {\n'
            '  var url = $.NSURL.fileURLWithPath(argv[0]);\n'
            '  var doc = $.PDFDocument.alloc.initWithURL(url);\n'
            '  if (!doc || doc.isNil()) { return JSON.stringify({error: "open_failed"}); }\n'
            '  if (doc.isLocked) { return JSON.stringify({locked: true}); }\n'
            '  var n = doc.pageCount;\n'
            '  var pages = [];\n'
            '  for (var i = 0; i < n; i++) {\n'
            '    var p = doc.pageAtIndex(i);\n'
            '    var s = p ? ObjC.unwrap(p.string) : "";\n'
            '    pages.push(s || "");\n'
            '  }\n'
            '  return JSON.stringify({pages: pages});\n'
            '}'
        )
        proc = subprocess.run(
            ["/usr/bin/osascript", "-l", "JavaScript", "-e", jxa, "--", str(target_path)],
            capture_output=True,
            timeout=25,
        )
        if proc.returncode != 0 or not proc.stdout:
            return None
        info = json.loads(proc.stdout.decode("utf-8", errors="replace").strip())
        if info.get("locked"):
            return {"status": "failed", "text": "", "unread_units": [{"unit": "file", "reason": "encrypted_pdf"}], "metadata": {"parser": "macos_pdfkit"}}
        pages = info.get("pages")
        if not isinstance(pages, list) or not pages:
            return None
        pages_out: List[str] = []
        all_raw: List[str] = []
        unread: List[Dict[str, str]] = []
        for idx, ptxt in enumerate(pages, 1):
            t = str(ptxt or "").strip()
            if t:
                all_raw.append(t)
                pages_out.append(f"[Page {idx}]\n{t}")
            if len(t) < 20:
                unread.append({"unit": f"Page {idx}", "reason": "scanned_or_image_page"})
        status = "failed" if not pages_out else ("partial" if unread else "extracted")
        return {
            "status": status,
            "text": "\n\n".join(pages_out),
            "unread_units": unread,
            "metadata": {"parser": "macos_pdfkit"},
            "precomputed_secrets": detect_secret_signals("\n".join(all_raw)),
        }
    except Exception:
        return None
    finally:
        if temp_file is not None and temp_file.exists():
            try:
                temp_file.unlink()
            except OSError:
                pass


def extract_pdf_bytes(
    raw: bytes,
    pkgs: Optional[Dict[str, bool]] = None,
    real_path: Optional[Path] = None,
    tmp_dir: Optional[Path] = None,
) -> Dict[str, Any]:
    pkgs = pkgs or {}
    if b"/Encrypt" in raw:
        return {"status": "failed", "text": "", "unread_units": [{"unit": "file", "reason": "encrypted_pdf"}], "metadata": {}}

    if pkgs.get("pypdf"):
        try:
            import pypdf  # type: ignore

            reader = pypdf.PdfReader(io.BytesIO(raw))
            meta = {"parser": "pypdf"}
            if reader.metadata:
                meta["author"] = str(reader.metadata.get("/Author") or "")
                meta["internal_created"] = str(reader.metadata.get("/CreationDate") or "")
                meta["internal_modified"] = str(reader.metadata.get("/ModDate") or "")
            pages_out: List[str] = []
            all_raw: List[str] = []
            unread: List[Dict[str, str]] = []
            for idx, page in enumerate(reader.pages, 1):
                txt = (page.extract_text() or "").strip()
                has_img = _pdf_page_has_images(page)
                if txt:
                    all_raw.append(txt)
                    pages_out.append(f"[Page {idx}]\n{txt}")
                if len(txt) < 20:
                    unread.append({"unit": f"Page {idx}", "reason": "scanned_or_image_page"})
                elif has_img and len(txt) < 120:
                    unread.append({"unit": f"Page {idx}", "reason": "mixed_image_and_sparse_text_page"})
            status = "failed" if not pages_out else ("partial" if unread else "extracted")
            return {
                "status": status,
                "text": "\n\n".join(pages_out),
                "unread_units": unread,
                "metadata": meta,
                "precomputed_secrets": detect_secret_signals("\n".join(all_raw)),
            }
        except Exception:
            pass

    if pkgs.get("fitz"):
        try:
            import fitz  # type: ignore

            doc = fitz.open(stream=raw, filetype="pdf")
            pages_out = []
            all_raw = []
            unread = []
            for idx, page in enumerate(doc, 1):
                txt = page.get_text("text").strip()
                if txt:
                    all_raw.append(txt)
                    pages_out.append(f"[Page {idx}]\n{txt}")
                if len(txt) < 20:
                    unread.append({"unit": f"Page {idx}", "reason": "scanned_or_image_page"})
            status = "failed" if not pages_out else ("partial" if unread else "extracted")
            return {
                "status": status,
                "text": "\n\n".join(pages_out),
                "unread_units": unread,
                "metadata": {"parser": "fitz"},
                "precomputed_secrets": detect_secret_signals("\n".join(all_raw)),
            }
        except Exception:
            pass

    pk_res = extract_pdf_via_pdfkit(raw, real_path=real_path, tmp_dir=tmp_dir)
    if pk_res is not None and pk_res.get("text"):
        return pk_res

    obj_map: Dict[int, bytes] = {}
    for m in re.finditer(rb"(\d+)\s+\d+\s+obj\b(.*?)endobj", raw, re.S):
        obj_map[int(m.group(1))] = m.group(2)

    page_objs, tree_ordered = _ordered_pdf_pages(obj_map)
    if not page_objs:
        return {"status": "failed", "text": "", "unread_units": [{"unit": "PDF", "reason": "scanned_or_needs_pypdf"}], "metadata": {}}

    pages_out = []
    all_raw_texts: List[str] = []
    unread = []
    if not tree_ordered and len(page_objs) > 1:
        unread.append({"unit": "PDF_order", "reason": "page_tree_uncertain_install_pypdf"})

    for idx, (_, pbody) in enumerate(page_objs, 1):
        content_ids: List[int] = []
        arr_m = re.search(rb"/Contents\s*\[(.*?)\]", pbody, re.S)
        if arr_m:
            content_ids = [int(x) for x in re.findall(rb"(\d+)\s+\d+\s+R", arr_m.group(1))]
        else:
            single_m = re.search(rb"/Contents\s+(\d+)\s+\d+\s+R", pbody)
            if single_m:
                content_ids = [int(single_m.group(1))]

        page_chunks: List[str] = []
        for cid in content_ids:
            cobj = obj_map.get(cid, b"")
            sm = re.search(rb"stream\r?\n(.*?)\r?\nendstream", cobj, re.S)
            if not sm:
                continue
            sdata = sm.group(1)
            if b"/FlateDecode" in cobj:
                try:
                    sdata = zlib.decompress(sdata)
                except Exception:
                    continue
            t = _extract_pdf_text_from_stream(sdata)
            if t:
                page_chunks.append(t)

        page_text = " ".join(page_chunks).strip()
        if page_text:
            all_raw_texts.append(page_text)
        has_xobj_ref = bool(re.search(rb"/XObject\b|/Resources\b", pbody))
        if len(page_text) < 20:
            reason = "scanned_or_image_page" if has_xobj_ref else "unreadable_or_needs_pypdf"
            unread.append({"unit": f"Page {idx}", "reason": reason})
        else:
            pages_out.append(f"[Page {idx}]\n{page_text}")

    # Detect secrets across ALL extracted page text INCLUDING short pages (<20 chars)!
    pre_secrets = detect_secret_signals("\n".join(all_raw_texts))
    status = "failed" if not pages_out else ("partial" if unread else "extracted")
    return {
        "status": status,
        "text": "\n\n".join(pages_out),
        "unread_units": unread,
        "metadata": {},
        "precomputed_secrets": pre_secrets,
    }


def _build_os_sandbox_exec_prefix(call_res: str) -> Optional[List[str]]:
    """
    Return OS-level kernel write-confinement wrapper command targeting ONLY call_res + /dev/null,
    or None if host OS kernel write confinement is unavailable or blocked.
    Never silently runs unconfined converters on arbitrary hosts.
    """
    if sys.platform != "darwin" or not os.path.exists("/usr/bin/sandbox-exec"):
        return None
    escaped = call_res.replace("\\", "\\\\").replace('"', '\\"')
    profile = (
        f'(version 1)(allow default)(deny file-write*)'
        f'(allow file-write* (subpath "{escaped}") (literal "/dev/null"))'
    )
    try:
        probe = subprocess.run(
            ["/usr/bin/sandbox-exec", "-p", profile, sys.executable, "-B", "-c", "import sys; sys.exit(0)"],
            capture_output=True,
            cwd=call_res,
            timeout=5,
        )
        if probe.returncode == 0:
            return ["/usr/bin/sandbox-exec", "-p", profile]
    except Exception:
        pass
    return None


def extract_via_markitdown_bytes(
    raw: bytes,
    ext: str,
    tmp_dir: Optional[Path] = None,
) -> Tuple[Optional[str], str]:
    """
    Extract via optional markitdown strictly contained inside a per-invocation private directory under tmp_dir.
    - When tmp_dir is None (e.g. zero-write validate), NEVER imports or runs markitdown.
    - Enforces OS kernel write confinement (macOS sandbox-exec deny file-write* except call_dir + /dev/null)
      PLUS Python sys.addaudithook in defense-in-depth, and removes call_dir in parent finally.
    - If host kernel write confinement is unavailable, skips markitdown safely ('markitdown_skipped_no_os_sandbox').
    Returns (extracted_text_or_None, skip_reason_or_empty).
    """
    if tmp_dir is None:
        return None, "requires_separate_verification_without_disk_tmp"

    if tmp_dir.is_symlink():
        raise wg.WorkspaceError("SYMLINK_FORBIDDEN", f"Temp directory cannot be a symlink: {tmp_dir}")
    tmp_dir.mkdir(parents=True, exist_ok=True)
    if tmp_dir.is_symlink():
        raise wg.WorkspaceError("SYMLINK_FORBIDDEN", f"Temp directory cannot be a symlink: {tmp_dir}")

    call_dir = Path(tempfile.mkdtemp(prefix=f"mk_{uuid.uuid4().hex[:8]}_", dir=str(tmp_dir.resolve())))
    os.chmod(call_dir, 0o700)
    call_res = str(call_dir.resolve())

    child_code = (
        "import io, os, sys, tempfile\n"
        "from pathlib import Path\n"
        "sys.dont_write_bytecode = True\n"
        "ext = sys.argv[1]\n"
        "tmp_d = os.path.realpath(sys.argv[2])\n"
        "def _inside_tmp(p):\n"
        "    if isinstance(p, int):\n"
        "        return False\n"
        "    try:\n"
        "        rp = os.path.realpath(os.path.abspath(os.fspath(p)))\n"
        "    except Exception:\n"
        "        return False\n"
        "    return rp == tmp_d or rp.startswith(tmp_d + os.sep)\n"
        "def _audit(event, args):\n"
        "    if event == 'open':\n"
        "        path_arg, mode_arg, flags_arg = args\n"
        "        if isinstance(path_arg, int):\n"
        "            return\n"
        "        w_flags = os.O_WRONLY | os.O_RDWR | os.O_CREAT | os.O_TRUNC | os.O_APPEND\n"
        "        is_write = bool((mode_arg and any(c in str(mode_arg) for c in ('w', 'a', 'x', '+'))) or (isinstance(flags_arg, int) and (flags_arg & w_flags)))\n"
        "        if is_write:\n"
        "            try:\n"
        "                rp = os.path.realpath(os.path.abspath(os.fspath(path_arg)))\n"
        "            except Exception:\n"
        "                rp = ''\n"
        "            if rp != os.devnull and not (rp == tmp_d or rp.startswith(tmp_d + os.sep)):\n"
        "                raise PermissionError(f'MARKITDOWN_WRITE_OUTSIDE_TMP_FORBIDDEN: {path_arg}')\n"
        "    elif event == 'os.chdir':\n"
        "        if not args or not _inside_tmp(args[0]):\n"
        "            raise PermissionError(f'MARKITDOWN_CHDIR_OUTSIDE_TMP_FORBIDDEN: {args}')\n"
        "    elif event == 'os.mkdir':\n"
        "        if (len(args) > 2 and isinstance(args[2], int) and args[2] >= 0) or not _inside_tmp(args[0]):\n"
        "            raise PermissionError(f'MARKITDOWN_FS_MUTATION_FORBIDDEN: {event}')\n"
        "    elif event in ('os.remove', 'os.unlink', 'os.rmdir'):\n"
        "        if (len(args) > 1 and isinstance(args[1], int) and args[1] >= 0) or not args or not _inside_tmp(args[0]):\n"
        "            raise PermissionError(f'MARKITDOWN_FS_MUTATION_FORBIDDEN: {event}')\n"
        "    elif event == 'os.chmod':\n"
        "        if (len(args) > 2 and isinstance(args[2], int) and args[2] >= 0) or (args and not isinstance(args[0], int) and not _inside_tmp(args[0])):\n"
        "            raise PermissionError(f'MARKITDOWN_FS_MUTATION_FORBIDDEN: {event}')\n"
        "    elif event == 'os.chown':\n"
        "        if (len(args) > 3 and isinstance(args[3], int) and args[3] >= 0) or (args and not isinstance(args[0], int) and not _inside_tmp(args[0])):\n"
        "            raise PermissionError(f'MARKITDOWN_FS_MUTATION_FORBIDDEN: {event}')\n"
        "    elif event == 'os.truncate':\n"
        "        if args and not isinstance(args[0], int) and not _inside_tmp(args[0]):\n"
        "            raise PermissionError(f'MARKITDOWN_FS_MUTATION_FORBIDDEN: {event}')\n"
        "    elif event in ('os.rename', 'os.link', 'os.symlink'):\n"
        "        if any(isinstance(a, int) and a >= 0 for a in args[2:]) or any(not _inside_tmp(a) for a in args[:2]):\n"
        "            raise PermissionError(f'MARKITDOWN_FS_MUTATION_FORBIDDEN: {event}')\n"
        "    elif event in ('subprocess.Popen', 'os.system', 'os.posix_spawn', 'os.exec'):\n"
        "        raise PermissionError(f'MARKITDOWN_SUBPROCESS_FORBIDDEN: {event}')\n"
        "sys.addaudithook(_audit)\n"
        "raw = sys.stdin.buffer.read()\n"
        "try:\n"
        "    from markitdown import MarkItDown\n"
        "except Exception:\n"
        "    sys.exit(10)\n"
        "md = MarkItDown()\n"
        "txt = ''\n"
        "if hasattr(md, 'convert_stream'):\n"
        "    for kw in ({'file_extension': ext}, {}):\n"
        "        try:\n"
        "            res = md.convert_stream(io.BytesIO(raw), **kw)\n"
        "            txt = (getattr(res, 'text_content', '') or '').strip()\n"
        "            if txt:\n"
        "                sys.stdout.write(txt)\n"
        "                sys.exit(0)\n"
        "        except Exception:\n"
        "            pass\n"
        "fd, tname = tempfile.mkstemp(prefix='.md_', suffix=ext, dir=tmp_d)\n"
        "tp = Path(tname)\n"
        "wrapped = False\n"
        "try:\n"
        "    os.chmod(fd, 0o600)\n"
        "    with os.fdopen(fd, 'wb') as fh:\n"
        "        wrapped = True\n"
        "        fh.write(raw)\n"
        "        fh.flush()\n"
        "    res = md.convert(str(tp))\n"
        "    txt = (getattr(res, 'text_content', '') or '').strip()\n"
        "    if txt:\n"
        "        sys.stdout.write(txt)\n"
        "        sys.exit(0)\n"
        "    sys.exit(11)\n"
        "finally:\n"
        "    if not wrapped:\n"
        "        try:\n"
        "            os.close(fd)\n"
        "        except OSError:\n"
        "            pass\n"
        "    if tp.exists():\n"
        "        try:\n"
        "            tp.unlink()\n"
        "        except OSError:\n"
        "            pass\n"
    )

    env = os.environ.copy()
    env["TMPDIR"] = call_res
    env["TEMP"] = call_res
    env["TMP"] = call_res
    env["HOME"] = call_res
    env["PYTHONDONTWRITEBYTECODE"] = "1"
    env["PYTHONNOUSERSITE"] = "1"
    try:
        sb_prefix = _build_os_sandbox_exec_prefix(call_res)
        if sb_prefix is None:
            return None, "markitdown_skipped_no_os_sandbox"
        proc = subprocess.run(
            [*sb_prefix, sys.executable, "-B", "-c", child_code, ext, call_res],
            input=raw,
            capture_output=True,
            cwd=call_res,
            env=env,
            timeout=30,
        )
        if proc.returncode == 0 and proc.stdout:
            txt = proc.stdout.decode("utf-8", errors="replace").strip()
            return (txt or None), ""
    except Exception:
        pass
    finally:
        shutil.rmtree(call_dir, ignore_errors=True)
    return None, ""


def extract_via_textutil(path: Path) -> Optional[str]:
    if sys.platform != "darwin" or not Path("/usr/bin/textutil").exists():
        return None
    try:
        res = subprocess.run(
            ["/usr/bin/textutil", "-convert", "txt", "-stdout", str(path)],
            capture_output=True,
            timeout=20,
        )
        if res.returncode == 0 and res.stdout:
            txt, warn = decode_bytes(res.stdout)
            return txt.strip() if txt.strip() and not warn else None
    except Exception:
        pass
    return None


def extract_single_bytes(
    virtual_path: str,
    ext: str,
    raw: bytes,
    pkgs: Dict[str, bool],
    real_path: Optional[Path] = None,
    tmp_dir: Optional[Path] = None,
) -> Dict[str, Any]:
    ext = ext.lower()
    if ext in SUPPORTED_TEXT_EXTS:
        text, warn = decode_bytes(raw)
        if not text.strip():
            return {"status": "failed", "text": "", "unread_units": [{"unit": "file", "reason": "empty_text_file"}], "metadata": {}}
        if warn == "likely_binary_or_unrecognized_encoding":
            return {"status": "failed", "text": "", "unread_units": [{"unit": "file", "reason": warn}], "metadata": {}}
        text = text.rstrip("\r\n")
        unread = [{"unit": "encoding", "reason": warn}] if warn else []
        return {"status": "partial" if unread else "extracted", "text": text, "unread_units": unread, "metadata": {}}

    if ext in SUPPORTED_HTML_EXTS:
        decoded, warn = decode_bytes(raw)
        if warn == "likely_binary_or_unrecognized_encoding":
            return {"status": "failed", "text": "", "unread_units": [{"unit": "file", "reason": warn}], "metadata": {}}
        parser = _HTMLTextExtractor()
        parser.feed(decoded)
        text = parser.text()
        if not text:
            return {"status": "failed", "text": "", "unread_units": [{"unit": "file", "reason": "empty_html"}], "metadata": {}}
        return {"status": "extracted", "text": text, "unread_units": [], "metadata": {}}

    if ext == ".docx":
        return extract_docx_bytes(raw)

    if ext == ".pptx":
        return extract_pptx_bytes(raw)

    if ext == ".xlsx":
        return extract_xlsx_bytes(raw)

    if ext == ".xls":
        res_xls = extract_xls_bytes(raw, pkgs)
        if res_xls.get("status") != "failed":
            return res_xls
        if pkgs.get("markitdown"):
            mt, skip_reason = extract_via_markitdown_bytes(raw, ".xls", tmp_dir=tmp_dir)
            if mt:
                return {"status": "extracted", "text": mt, "unread_units": [], "metadata": {"parser": "markitdown"}}
        return res_xls

    if ext == ".pdf":
        res = extract_pdf_bytes(raw, pkgs, real_path=real_path, tmp_dir=tmp_dir)
        if res["status"] == "failed" and pkgs.get("markitdown"):
            mt, skip_reason = extract_via_markitdown_bytes(raw, ".pdf", tmp_dir=tmp_dir)
            if mt:
                return {"status": "extracted", "text": mt, "unread_units": [], "metadata": {"parser": "markitdown"}}
            if skip_reason == "requires_separate_verification_without_disk_tmp":
                res.setdefault("metadata", {})["markitdown_skipped_no_disk_tmp"] = True
            elif skip_reason:
                res.setdefault("metadata", {})[skip_reason] = True
                res.setdefault("unread_units", []).append({"unit": "markitdown", "reason": skip_reason})
        return res

    if ext in (".doc", ".rtf") and real_path is not None:
        txt = extract_via_textutil(real_path)
        if txt:
            return {"status": "extracted", "text": txt, "unread_units": [], "metadata": {"parser": "textutil"}}

    if ext in (".doc", ".ppt", ".rtf"):
        if pkgs.get("markitdown"):
            mt, skip_reason = extract_via_markitdown_bytes(raw, ext, tmp_dir=tmp_dir)
            if mt:
                return {"status": "extracted", "text": mt, "unread_units": [], "metadata": {"parser": "markitdown"}}
            if skip_reason == "requires_separate_verification_without_disk_tmp":
                return {
                    "status": "failed",
                    "text": "",
                    "unread_units": [{"unit": "file", "reason": skip_reason}],
                    "metadata": {"markitdown_skipped_no_disk_tmp": True},
                }
            if skip_reason:
                return {
                    "status": "failed",
                    "text": "",
                    "unread_units": [{"unit": "file", "reason": skip_reason}],
                    "metadata": {skip_reason: True},
                }
        return {"status": "failed", "text": "", "unread_units": [{"unit": "file", "reason": f"legacy_{ext.lstrip('.')}_unsupported_in_stdlib"}], "metadata": {}}

    if ext in IMAGE_EXTS:
        return {"status": "failed", "text": "", "unread_units": [{"unit": "image", "reason": "image_requires_vision_or_ocr"}], "metadata": {}}

    return {"status": "excluded", "text": "", "unread_units": [{"unit": "file", "reason": f"unsupported_extension:{ext or 'none'}"}], "metadata": {}}


def is_safe_zip_member(member_name: str) -> bool:
    if not member_name or member_name.startswith("/") or "\\" in member_name:
        return False
    if re.match(r"^[A-Za-z]:", member_name):
        return False
    parts = posixpath.normpath(member_name).split("/")
    if any(part == ".." for part in parts) or member_name.startswith("../") or "/../" in f"/{member_name}":
        return False
    return True


def zip_member_excluded(member_name: str, exclude_names: set[str]) -> bool:
    parts = [p for p in posixpath.normpath(member_name).split("/") if p and p != "."]
    for seg in parts[:-1]:
        if seg in exclude_names or seg.startswith("."):
            return True
    base = parts[-1] if parts else ""
    if base.startswith(NOISE_FILE_PREFIXES) or base in NOISE_FILE_NAMES:
        return True
    return False


def inspect_zip_bytes(
    archive_virtual_path: str,
    raw: bytes,
    pkgs: Dict[str, bool],
    exclude_names: set[str],
    budget: ZipBudget,
    depth: int = 1,
    tmp_dir: Optional[Path] = None,
) -> List[Dict[str, Any]]:
    results: List[Dict[str, Any]] = []
    if depth > budget.max_depth:
        results.append({
            "virtual_path": archive_virtual_path,
            "ext": ".zip",
            "status": "failed",
            "text": "",
            "unread_units": [{"unit": "archive", "reason": f"zip_max_depth_exceeded({budget.max_depth})"}],
            "metadata": {},
            "security_warnings": [],
        })
        return results

    try:
        zf = zipfile.ZipFile(io.BytesIO(raw))
    except Exception as exc:
        results.append({
            "virtual_path": archive_virtual_path,
            "ext": ".zip",
            "status": "failed",
            "text": "",
            "unread_units": [{"unit": "archive", "reason": f"invalid_zip:{exc}"}],
            "metadata": {},
            "security_warnings": [],
        })
        return results

    sec_warnings: List[str] = []
    processed = 0

    with zf:
        infos = [info for info in zf.infolist() if not info.is_dir()]
        for info in infos:
            mname = info.filename
            if not is_safe_zip_member(mname):
                sec_warnings.append(f"blocked_zip_slip_member:{mname}")
                continue
            if zip_member_excluded(mname, exclude_names):
                continue

            budget.used_entries += 1
            if budget.used_entries > budget.max_entries:
                results.append({
                    "virtual_path": f"{archive_virtual_path}::{mname}",
                    "ext": posixpath.splitext(posixpath.basename(mname))[1].lower(),
                    "status": "failed",
                    "text": "",
                    "unread_units": [{"unit": "archive_budget", "reason": f"zip_too_many_entries(>{budget.max_entries})"}],
                    "metadata": {},
                    "security_warnings": sec_warnings,
                })
                break

            budget.used_bytes += info.file_size
            if budget.used_bytes > budget.max_bytes:
                results.append({
                    "virtual_path": f"{archive_virtual_path}::{mname}",
                    "ext": posixpath.splitext(posixpath.basename(mname))[1].lower(),
                    "status": "failed",
                    "text": "",
                    "unread_units": [{"unit": "archive_budget", "reason": f"zip_uncompressed_limit_exceeded({budget.max_bytes})"}],
                    "metadata": {},
                    "security_warnings": sec_warnings,
                })
                break

            try:
                with zf.open(info, "r") as mfh:
                    member_bytes = mfh.read(budget.max_bytes + 1)
                if len(member_bytes) > budget.max_bytes:
                    raise ValueError(f"zip_member_exceeded_budget({budget.max_bytes})")
            except Exception as exc:
                results.append({
                    "virtual_path": f"{archive_virtual_path}::{mname}",
                    "ext": posixpath.splitext(posixpath.basename(mname))[1].lower(),
                    "status": "failed",
                    "text": "",
                    "unread_units": [{"unit": mname, "reason": f"zip_read_error:{exc}"}],
                    "metadata": {},
                    "security_warnings": [],
                })
                continue

            mext = posixpath.splitext(posixpath.basename(mname))[1].lower()
            vpath = f"{archive_virtual_path}::{mname}"
            if mext == ".zip":
                results.extend(inspect_zip_bytes(vpath, member_bytes, pkgs, exclude_names, budget, depth + 1, tmp_dir=tmp_dir))
            else:
                res = extract_single_bytes(vpath, mext, member_bytes, pkgs, real_path=None, tmp_dir=tmp_dir)
                res["virtual_path"] = vpath
                res["ext"] = mext
                res["sha256"] = sha256_bytes(member_bytes)
                res["size_bytes"] = len(member_bytes)
                res["security_warnings"] = []
                results.append(res)
            processed += 1

    if sec_warnings:
        results.append({
            "virtual_path": archive_virtual_path,
            "ext": ".zip",
            "status": "partial" if processed > 0 else "failed",
            "text": "",
            "unread_units": [{"unit": "archive_security", "reason": ";".join(sec_warnings)}],
            "metadata": {},
            "security_warnings": sec_warnings,
            "sha256": sha256_bytes(raw),
            "size_bytes": len(raw),
        })
    return results


def read_target_bytes_multi_zip(
    target: str,
    max_file_bytes: int = DEFAULT_MAX_FILE_BYTES,
    max_zip_depth: int = 2,
    max_zip_bytes: int = 20 * 1024 * 1024,
) -> bytes:
    """Safely read a regular file or multi-layer zip::inner.xlsx with pre-read size & depth limits."""
    parts = target.split("::")
    if len(parts) - 1 > max_zip_depth:
        raise ValueError(f"Zip nesting depth {len(parts) - 1} exceeds max_zip_depth={max_zip_depth}")

    root_file = Path(parts[0]).expanduser().resolve()
    fsize = root_file.stat().st_size
    if fsize > max_file_bytes:
        raise ValueError(f"File size {fsize} exceeds max_file_bytes={max_file_bytes}")
    raw = root_file.read_bytes()
    if len(parts) == 1:
        return raw

    budget = ZipBudget(max_depth=max_zip_depth, max_bytes=max_zip_bytes)
    for inner in parts[1:]:
        if not is_safe_zip_member(inner):
            raise ValueError(f"Unsafe zip member path: {inner}")
        with zipfile.ZipFile(io.BytesIO(raw)) as zf:
            info = zf.getinfo(inner)
            if budget.used_bytes + info.file_size > budget.max_bytes:
                raise ValueError(f"Zip cumulative budget exceeded ({budget.max_bytes})")
            with zf.open(info, "r") as fh:
                chunk = fh.read(budget.max_bytes - budget.used_bytes + 1)
            budget.used_bytes += len(chunk)
            if budget.used_bytes > budget.max_bytes:
                raise ValueError(f"Zip cumulative budget exceeded ({budget.max_bytes})")
            raw = chunk
    return raw


def _is_valid_cached_extracted_rel(out_dir: Path, trel: str) -> bool:
    if not trel or not trel.startswith(".cache/extracted/"):
        return False
    tail = trel[len(".cache/extracted/"):]
    if not tail or "/" in tail or "\\" in tail or ".." in tail:
        return False
    try:
        tpath = wg.assert_no_symlink_chain(out_dir, trel)
    except wg.WorkspaceError:
        return False
    return tpath.exists() and not tpath.is_symlink() and tpath.is_file()


PERIODIC_LOG_ZH_KW = ("日报", "周报", "月报", "工作日志", "工作周志", "每日工作", "本周工作", "本月工作")
PERIODIC_LOG_EN_RE = re.compile(r"(?<![a-z])(?:daily|weekly|monthly)(?![a-z])")
PROCESS_NOTE_ZH_KW = ("纪要", "会议记录", "评审记录", "备忘", "沟通记录", "笔记", "草稿")
PROCESS_NOTE_EN_RE = re.compile(r"(?<![a-z])(?:minutes|meeting|notes)(?![a-z])")
DELIVERABLE_ZH_KW = ("方案", "立项", "设计", "架构", "需求", "结项", "验收", "汇报", "复盘", "总结", "述职", "台账", "合同", "评审报告")
DELIVERABLE_EN_RE = re.compile(r"(?<![a-z])(?:prd|roadmap|report)(?![a-z])")
ROLE_PRIORITY = {"periodic_log": 0, "project_deliverable": 1, "process_note": 2, "unclassified": 3}


STRONG_DELIVERABLE_ZH_KW = ("方案", "立项", "设计", "架构", "需求", "结项", "验收", "台账", "合同", "评审报告", "复盘", "总结", "述职")
STRONG_DELIVERABLE_EN_RE = re.compile(r"(?<![a-z])(?:prd|roadmap|rfc|spec|architecture|design)(?![a-z])")
STRONG_PROCESS_ZH_KW = ("纪要", "会议记录", "评审记录", "备忘", "沟通记录", "笔记")


def classify_material_role(
    vpath: str,
    ext: str,
    status: str,
    text_sample: str,
    withheld: bool = False,
) -> Tuple[str, str]:
    """Deterministically classify each readable source file's role using filename and opening snippet."""
    if withheld:
        return "unclassified", "withheld_for_secret"
    if status not in ("extracted", "partial"):
        return "unclassified", "unreadable_or_excluded"
    name_low = Path(vpath.split("::")[-1]).name.lower()
    head_low = text_sample[:400].lower()
    # 1. Explicit process note filenames first
    if any(kw in name_low for kw in STRONG_PROCESS_ZH_KW) or PROCESS_NOTE_EN_RE.search(name_low):
        return "process_note", "matched_process_note_signals"
    # 2. Explicit project deliverables (e.g., *方案*, *设计*, *复盘*) before periodic logs so "自动日报系统建设方案.docx" stays deliverable
    if any(kw in name_low for kw in STRONG_DELIVERABLE_ZH_KW) or STRONG_DELIVERABLE_EN_RE.search(name_low):
        return "project_deliverable", "matched_project_deliverable_signals"
    # 3. Explicit periodic logs in filename (before generic .pptx or bare 'report' so "Weekly Report.md" & "客户周报.pptx" are periodic logs)
    if any(kw in name_low for kw in PERIODIC_LOG_ZH_KW) or PERIODIC_LOG_EN_RE.search(name_low):
        return "periodic_log", "matched_periodic_log_signals"
    # 4. Generic presentations, structured tables, and generic report names
    if ext in (".pptx", ".xlsx", ".xls", ".csv") or "汇报" in name_low or DELIVERABLE_EN_RE.search(name_low):
        return "project_deliverable", "matched_project_deliverable_signals" if ext not in (".xlsx", ".xls", ".csv") else f"structured_table:{ext}"
    # 5. Opening body signals
    if any(kw in head_low for kw in ("本周工作", "本月工作", "今日工作", "每日工作", "工作日报", "工作周报", "工作月报")):
        return "periodic_log", "matched_periodic_log_signals"
    if any(kw in head_low for kw in ("项目背景", "建设方案", "验收结论", "复盘总结", "年度汇报")):
        return "project_deliverable", "matched_project_deliverable_signals"
    if any(kw in name_low for kw in PROCESS_NOTE_ZH_KW) or any(kw in head_low for kw in ("参会人员", "会议主题", "会议纪要", "待办事项")):
        return "process_note", "matched_process_note_signals"
    return "unclassified", "general_document"


def summarize_material_roles(records: List[Dict[str, Any]]) -> Dict[str, Any]:
    """Aggregate material roles deterministically per unique content hash+ext (order-independent)."""
    group_best: Dict[Tuple[str, str], str] = {}
    for idx, r in enumerate(records):
        if r.get("withheld_for_secret") or r.get("status") == "excluded":
            continue
        fhash = str(r.get("sha256") or "").strip()
        ext = str(r.get("ext") or "").lower()
        key = (fhash, ext) if fhash else (f"path:{r.get('path', idx)}", ext)
        role = str(r.get("material_role") or "unclassified")
        if role not in ROLE_PRIORITY:
            role = "unclassified"
        prev = group_best.get(key)
        if prev is None or ROLE_PRIORITY[role] < ROLE_PRIORITY[prev]:
            group_best[key] = role

    counts = {
        "project_deliverable": 0,
        "periodic_log": 0,
        "process_note": 0,
        "unclassified": 0,
    }
    for role in group_best.values():
        counts[role] += 1
    has_periodic = counts["periodic_log"] > 0
    return {
        "counts": counts,
        "has_periodic_logs": has_periodic,
        "recommended_mode": "hybrid_project_plus_logs" if has_periodic else "project_docs_primary",
    }


def _run_scan_locked(
    out_dir: Path,
    source_dirs: List[Path],
    exclude_dirs: str = "",
    max_zip_depth: int = 2,
    max_zip_bytes: int = 20 * 1024 * 1024,
    max_file_bytes: int = DEFAULT_MAX_FILE_BYTES,
    max_chars_per_file: int = 12000,
    resolved_info: Optional[Dict[str, Any]] = None,
    force: bool = False,
) -> Dict[str, Any]:
    out_dir = wg.validate_existing_workspace(
        out_dir,
        source_dirs=source_dirs,
        check_meta_sources=(out_dir / "meta.json").exists(),
        require_verified=False,
    )
    if not force:
        has_recorded_sources = False
        for rel_src_chk in ("meta.json", ".cache/manifest.json"):
            sp_chk = wg.assert_no_symlink_chain(out_dir, rel_src_chk)
            if sp_chk.exists():
                try:
                    data_chk = json.loads(wg.read_text_nofollow(out_dir, rel_src_chk))
                    if isinstance(data_chk, dict) and data_chk.get("source_dirs"):
                        has_recorded_sources = True
                        break
                except Exception:
                    has_recorded_sources = True
                    break
        if has_recorded_sources and not wg.workspace_matches_sources(out_dir, source_dirs):
            raise wg.WorkspaceError(
                "SOURCE_MISMATCH",
                f"Workspace '{out_dir}' is already bound to different source directories; pass --force or use a separate workspace.",
                {"requested_sources": [str(s) for s in source_dirs]},
            )
    wg.ensure_dir_no_symlink(out_dir, ".cache", mode=0o700)

    # Immediately invalidate prior completed scan state so interrupted rescans cannot pass gating
    prior_wf = wg.load_workflow_state(out_dir)
    wg.save_workflow_state(
        out_dir,
        {
            **prior_wf,
            "suite": wg.SUITE_NAME,
            "scan_status": "in_progress",
            "scan_started_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "checkpoint_a_cleared": False,
        },
    )
    wg.ensure_dir_no_symlink(out_dir, ".cache/extracted", mode=0o700)
    tmp_dir = wg.ensure_dir_no_symlink(out_dir, ".cache/tmp", mode=0o700)

    user_excludes = {x.strip() for x in (exclude_dirs or "").split(",") if x.strip()}
    exclude_names = DEFAULT_EXCLUDE_DIRS | user_excludes
    pkgs = optional_packages_status()
    psig = parser_signature(pkgs)

    extract_cache: Dict[str, Any] = {}
    cache_rel = ".cache/extract_cache.json"
    cache_p = wg.assert_no_symlink_chain(out_dir, cache_rel)
    if cache_p.exists():
        try:
            loaded_ec = json.loads(wg.read_text_nofollow(out_dir, cache_rel))
            if isinstance(loaded_ec, dict):
                extract_cache = loaded_ec
        except Exception:
            extract_cache = {}

    managed_reg, _ = wg.reconcile_pending_managed_files(out_dir)

    discovered_files: List[Tuple[Path, Path]] = []
    dir_counts: Dict[str, int] = {}
    walk_errors: List[Dict[str, str]] = []

    def on_walk_error(exc: OSError) -> None:
        walk_errors.append({"path": str(getattr(exc, "filename", "")), "reason": str(exc)})

    for root_dir in source_dirs:
        for cur_root, dirs, files in os.walk(root_dir, followlinks=False, onerror=on_walk_error):
            cur_path = Path(cur_root).resolve()
            if wg.is_subpath(cur_path, out_dir):
                dirs[:] = []
                continue
            kept_dirs = []
            for d in sorted(dirs):
                raw_dpath = Path(cur_root) / d
                if raw_dpath.is_symlink():
                    walk_errors.append({"path": str(raw_dpath), "reason": "skipped_dir_symlink"})
                    continue
                dpath = raw_dpath.resolve()
                if d in exclude_names or d.startswith(".") or wg.is_subpath(dpath, out_dir):
                    continue
                kept_dirs.append(d)
            dirs[:] = kept_dirs

            for fname in sorted(files):
                if fname.startswith(NOISE_FILE_PREFIXES) or fname in NOISE_FILE_NAMES:
                    continue
                raw_fpath = Path(cur_root) / fname
                # Skip ALL file symlinks so excluded dirs or external targets can never be bypassed
                if raw_fpath.is_symlink():
                    walk_errors.append({"path": str(raw_fpath), "reason": "skipped_file_symlink"})
                    continue
                fpath = raw_fpath.resolve()
                if wg.is_subpath(fpath, out_dir):
                    continue
                discovered_files.append((root_dir, fpath))
                try:
                    rel_parent = str(fpath.parent.relative_to(root_dir)) if fpath.parent != root_dir else "."
                except ValueError:
                    rel_parent = fpath.parent.name
                dir_counts[f"{root_dir.name}/{rel_parent}"] = dir_counts.get(f"{root_dir.name}/{rel_parent}", 0) + 1

    records: List[Dict[str, Any]] = []
    hash_to_paths: Dict[str, List[str]] = {}
    seen_parse_keys: Dict[Tuple[str, str], Dict[str, Any]] = {}
    active_extracted_rels: set[str] = set()
    cache_hits = 0
    cache_misses = 0
    total_extracted_chars = 0
    secret_files: List[Dict[str, Any]] = []

    def build_cache_key(fhash: str, ext: str) -> str:
        return f"{fhash}:{ext}:{psig}:{max_chars_per_file}"

    REPORT_INCLUDE_KW = ("周报", "月报", "季度", "季报", "半年报", "年终", "年度总结", "述职", "工作总结", "个人汇报", "weekly", "monthly")
    REPORT_EXCLUDE_KW = ("立项", "方案", "设计文档", "架构", "需求", "prd", "纪要", "会议记录", "招标", "合同", "手册", "制度", "规范", "模板", "部门汇总", "部门总结", "团队汇总", "全员")

    def classify_style_candidate(vpath: str, ext: str, status: str, text_sample: str) -> Tuple[bool, str]:
        if status not in ("extracted", "partial") or not text_sample.strip():
            return False, "unreadable_or_empty"
        if ext in (".xlsx", ".xls", ".csv", ".json", ".yaml", ".yml"):
            return False, "structured_data_not_prose_report"
        name_low = Path(vpath.split("::")[-1]).name.lower()
        head_low = text_sample[:400].lower()
        if any(kw in name_low for kw in REPORT_EXCLUDE_KW):
            return False, "excluded_non_report_or_compilation_doc"
        if not (any(kw in name_low for kw in REPORT_INCLUDE_KW) or any(kw in head_low for kw in ("本周工作", "本月工作", "年度工作总结", "个人述职"))):
            return False, "not_periodic_or_personal_report"
        if "部门汇报汇总" in head_low or "各部门汇总" in head_low or "团队成果汇编" in head_low:
            return False, "multi_author_compilation"
        return True, "matched_personal_report_doc"

    def finalize_and_store_payload(
        vpath: str,
        ext: str,
        fhash: str,
        size_bytes: int,
        mtime_str: str,
        res: Dict[str, Any],
    ) -> Dict[str, Any]:
        nonlocal total_extracted_chars
        full_text = res.get("text", "")
        secrets = sorted(set(detect_secret_signals(full_text)) | set(res.get("precomputed_secrets", [])))

        if secrets:
            secret_files.append({"path": vpath, "signals": secrets})
            m_role, m_reason = classify_material_role(vpath, ext, "excluded", "", withheld=True)
            rec = {
                "path": vpath, "ext": ext, "sha256": fhash, "size_bytes": size_bytes, "os_mtime": mtime_str,
                "status": "excluded",
                "unread_units": [{"unit": "file", "reason": f"withheld_secret_signals:{','.join(secrets)}"}],
                "metadata": res.get("metadata", {}),
                "secret_signals": secrets, "withheld_for_secret": True,
                "security_warnings": res.get("security_warnings", []),
                "extracted_text_file": "", "extracted_text_sha256": "", "extracted_chars": 0,
                "style_candidate": False, "style_candidate_reason": "withheld_for_secret",
                "material_role": m_role, "material_role_reason": m_reason,
            }
            records.append(rec)
            seen_parse_keys[(fhash, ext)] = rec
            return rec

        text = full_text
        unread_units = list(res.get("unread_units", []))
        status = res.get("status", "failed")
        if len(text) > max_chars_per_file:
            cut = max_chars_per_file
            if cut < len(text) and (text[cut - 1].isalnum() or text[cut - 1] in ".,%+-"):
                back = cut
                while back > max(0, cut - 128) and (text[back - 1].isalnum() or text[back - 1] in ".,%+-"):
                    back -= 1
                if back > 0:
                    cut = back
            text = text[:cut] + "\n\n[... 已按单文件字符上限截断，必要时请分段或用 read-excel 回读 ...]"
            unread_units.append({"unit": "tail", "reason": f"truncated_over_{max_chars_per_file}_chars"})
            if status == "extracted":
                status = "partial"

        text_rel = ""
        text_sha = ""
        if text:
            ext_tag = re.sub(r"[^a-z0-9]", "", ext.lstrip(".")) or "bin"
            winfo: Optional[Dict[str, Any]] = None
            for slot in range(100):
                suffix = "" if slot == 0 else f"_{slot}"
                cand_rel = f".cache/extracted/{fhash[:16]}_{ext_tag}_{max_chars_per_file}{suffix}.txt"
                try:
                    winfo = wg.write_managed_file(
                        out_dir,
                        cand_rel,
                        text,
                        kind="extracted",
                        encoding="utf-8",
                        mode=0o600,
                        allow_existing_managed=True,
                        reg=managed_reg,
                    )
                    text_rel = cand_rel
                    break
                except wg.WorkspaceError as exc:
                    if exc.code in ("OVERWRITE_FORBIDDEN", "TARGET_ALREADY_EXISTS", "MANAGED_FILE_CHANGED"):
                        continue
                    raise
            if not text_rel or winfo is None:
                raise wg.WorkspaceError("EXTRACTED_SLOT_EXHAUSTED", f"Could not find safe slot for {vpath}")
            text_sha = winfo["sha256"]
            active_extracted_rels.add(text_rel)
            total_extracted_chars += len(text)

        is_style, style_reason = classify_style_candidate(vpath, ext, status, text)
        m_role, m_reason = classify_material_role(vpath, ext, status, text)
        rec = {
            "path": vpath, "ext": ext, "sha256": fhash, "size_bytes": size_bytes, "os_mtime": mtime_str,
            "status": status, "unread_units": unread_units, "metadata": res.get("metadata", {}),
            "secret_signals": [], "withheld_for_secret": False,
            "security_warnings": res.get("security_warnings", []),
            "extracted_text_file": text_rel, "extracted_text_sha256": text_sha, "extracted_chars": len(text),
            "style_candidate": is_style, "style_candidate_reason": style_reason,
            "material_role": m_role, "material_role_reason": m_reason,
        }
        records.append(rec)
        seen_parse_keys[(fhash, ext)] = rec
        return rec

    vision_withheld_by_key: Dict[Tuple[str, str], List[str]] = {}
    vision_withheld_by_hash: Dict[str, List[str]] = {}
    vis_pre: Dict[str, Any] = {}
    vis_pre_p = wg.assert_no_symlink_chain(out_dir, ".cache/vision_status.json")
    if vis_pre_p.exists():
        try:
            parsed_vis = json.loads(wg.read_text_nofollow(out_dir, ".cache/vision_status.json"))
            if not isinstance(parsed_vis, dict):
                raise ValueError("vision_status.json must contain a JSON object")
            vis_pre = parsed_vis
        except Exception as exc:
            raise wg.WorkspaceError(
                "VISION_STATUS_UNREADABLE",
                f"Existing .cache/vision_status.json could not be read or parsed: {exc}",
            ) from exc
        for vitem in (vis_pre.get("items") or {}).values():
            if not isinstance(vitem, dict):
                continue
            if vitem.get("status") == "withheld_secret" or vitem.get("withheld_for_secret"):
                v_sha = str(vitem.get("sha256", "")).strip()
                v_k = (str(vitem.get("path", "")), v_sha)
                sigs = [str(s) for s in (vitem.get("secret_signals") or []) if s] or ["vision_secret_withheld"]
                vision_withheld_by_key[v_k] = sorted(set(sigs))
                if v_sha:
                    prev_hs = set(vision_withheld_by_hash.get(v_sha, []))
                    vision_withheld_by_hash[v_sha] = sorted(prev_hs | set(sigs))

    def _make_vision_withheld_record(
        vpath: str,
        ext: str,
        fhash: str,
        size_bytes: int,
        mtime_str: str,
        sigs: List[str],
    ) -> Dict[str, Any]:
        secret_files.append({"path": vpath, "signals": sigs})
        rec = {
            "path": vpath, "ext": ext, "sha256": fhash, "size_bytes": size_bytes, "os_mtime": mtime_str,
            "status": "excluded",
            "unread_units": [{"unit": "file", "reason": f"withheld_secret_signals:{','.join(sigs)}"}],
            "metadata": {"vision_withheld": True},
            "secret_signals": sigs, "withheld_for_secret": True,
            "security_warnings": [],
            "extracted_text_file": "", "extracted_text_sha256": "", "extracted_chars": 0,
            "style_candidate": False, "style_candidate_reason": "withheld_for_secret",
            "material_role": "unclassified", "material_role_reason": "withheld_for_secret",
        }
        records.append(rec)
        extract_cache[build_cache_key(fhash, ext)] = {
            "status": "excluded",
            "unread_units": rec["unread_units"],
            "metadata": rec["metadata"],
            "secret_signals": sigs,
            "withheld_for_secret": True,
            "extracted_text_file": "",
            "extracted_text_sha256": "",
            "extracted_chars": 0,
        }
        return rec

    for _, fpath in discovered_files:
        vpath = str(fpath)
        ext = fpath.suffix.lower()
        mtime_str = iso_mtime(fpath)

        try:
            fsize = fpath.stat().st_size
        except OSError as exc:
            records.append({
                "path": vpath, "ext": ext, "sha256": "", "size_bytes": 0, "os_mtime": mtime_str,
                "status": "failed", "unread_units": [{"unit": "file", "reason": f"stat_error:{exc}"}],
                "metadata": {}, "secret_signals": [], "withheld_for_secret": False,
                "security_warnings": [], "extracted_text_file": "", "extracted_text_sha256": "", "extracted_chars": 0,
                "material_role": "unclassified", "material_role_reason": "unreadable_or_excluded",
            })
            continue

        if ext not in SUPPORTED_TEXT_EXTS | SUPPORTED_HTML_EXTS | {".docx", ".pptx", ".xlsx", ".pdf", ".doc", ".xls", ".ppt", ".rtf", ".zip"} | IMAGE_EXTS:
            records.append({
                "path": vpath, "ext": ext, "sha256": "", "size_bytes": fsize, "os_mtime": mtime_str,
                "status": "excluded", "unread_units": [{"unit": "file", "reason": f"unsupported_extension:{ext or 'none'}"}],
                "metadata": {}, "secret_signals": [], "withheld_for_secret": False,
                "security_warnings": [], "extracted_text_file": "", "extracted_text_sha256": "", "extracted_chars": 0,
                "material_role": "unclassified", "material_role_reason": "unreadable_or_excluded",
            })
            continue

        if fsize > max_file_bytes:
            records.append({
                "path": vpath, "ext": ext, "sha256": "", "size_bytes": fsize, "os_mtime": mtime_str,
                "status": "failed", "unread_units": [{"unit": "file", "reason": f"file_too_large({fsize}>{max_file_bytes})"}],
                "metadata": {}, "secret_signals": [], "withheld_for_secret": False,
                "security_warnings": [], "extracted_text_file": "", "extracted_text_sha256": "", "extracted_chars": 0,
                "material_role": "unclassified", "material_role_reason": "unreadable_or_excluded",
            })
            continue

        try:
            raw = fpath.read_bytes()
        except OSError as exc:
            records.append({
                "path": vpath, "ext": ext, "sha256": "", "size_bytes": fsize, "os_mtime": mtime_str,
                "status": "failed", "unread_units": [{"unit": "file", "reason": f"read_error:{exc}"}],
                "metadata": {}, "secret_signals": [], "withheld_for_secret": False,
                "security_warnings": [], "extracted_text_file": "", "extracted_text_sha256": "", "extracted_chars": 0,
                "material_role": "unclassified", "material_role_reason": "unreadable_or_excluded",
            })
            continue

        fhash = sha256_bytes(raw)
        if (vpath, fhash) in vision_withheld_by_key or fhash in vision_withheld_by_hash:
            vsigs = vision_withheld_by_key.get((vpath, fhash)) or vision_withheld_by_hash[fhash]
            _make_vision_withheld_record(vpath, ext, fhash, len(raw), mtime_str, vsigs)
            continue

        if ext == ".zip":
            budget = ZipBudget(max_depth=max_zip_depth, max_bytes=max_zip_bytes)
            zip_entries = inspect_zip_bytes(vpath, raw, pkgs, exclude_names, budget, tmp_dir=tmp_dir)
            for item in zip_entries:
                ihash = item.get("sha256") or sha256_bytes(item["virtual_path"].encode("utf-8"))
                iext = item["ext"]
                hash_to_paths.setdefault(ihash, []).append(item["virtual_path"])
                if (item["virtual_path"], ihash) in vision_withheld_by_key or ihash in vision_withheld_by_hash:
                    vsigs_i = vision_withheld_by_key.get((item["virtual_path"], ihash)) or vision_withheld_by_hash[ihash]
                    _make_vision_withheld_record(
                        item["virtual_path"], iext, ihash, item.get("size_bytes", 0), mtime_str, vsigs_i
                    )
                    continue
                if (ihash, iext) in seen_parse_keys:
                    existing = seen_parse_keys[(ihash, iext)]
                    if existing.get("secret_signals"):
                        secret_files.append({"path": item["virtual_path"], "signals": existing["secret_signals"]})
                    ex_trel = existing.get("extracted_text_file", "")
                    ex_text = item.get("text", "") or (
                        wg.read_text_nofollow(out_dir, ex_trel) if ex_trel and not existing.get("withheld_for_secret") else ""
                    )
                    dup_style, dup_style_r = (
                        (False, "withheld_for_secret")
                        if existing.get("withheld_for_secret")
                        else classify_style_candidate(item["virtual_path"], iext, existing["status"], ex_text)
                    )
                    dup_role, dup_role_r = classify_material_role(
                        item["virtual_path"], iext, existing["status"], ex_text, withheld=bool(existing.get("withheld_for_secret"))
                    )
                    records.append({
                        "path": item["virtual_path"], "ext": iext, "sha256": ihash,
                        "size_bytes": item.get("size_bytes", 0), "os_mtime": mtime_str,
                        "status": existing["status"], "unread_units": existing["unread_units"],
                        "metadata": existing["metadata"], "secret_signals": existing["secret_signals"],
                        "withheld_for_secret": existing.get("withheld_for_secret", False),
                        "security_warnings": item.get("security_warnings", []),
                        "extracted_text_file": ex_trel,
                        "extracted_text_sha256": existing.get("extracted_text_sha256", ""),
                        "extracted_chars": existing["extracted_chars"],
                        "style_candidate": dup_style,
                        "style_candidate_reason": dup_style_r,
                        "material_role": dup_role,
                        "material_role_reason": dup_role_r,
                        "duplicate_of_hash": ihash,
                    })
                    continue
                finalize_and_store_payload(item["virtual_path"], iext, ihash, item.get("size_bytes", 0), mtime_str, item)
            continue

        hash_to_paths.setdefault(fhash, []).append(vpath)
        cache_key = build_cache_key(fhash, ext)

        if (fhash, ext) in seen_parse_keys:
            existing = seen_parse_keys[(fhash, ext)]
            if existing.get("secret_signals"):
                secret_files.append({"path": vpath, "signals": existing["secret_signals"]})
            ex_trel = existing.get("extracted_text_file", "")
            ex_text = wg.read_text_nofollow(out_dir, ex_trel) if ex_trel and not existing.get("withheld_for_secret") else ""
            dup_style, dup_style_r = (
                (False, "withheld_for_secret")
                if existing.get("withheld_for_secret")
                else classify_style_candidate(vpath, ext, existing["status"], ex_text)
            )
            dup_role, dup_role_r = classify_material_role(
                vpath, ext, existing["status"], ex_text, withheld=bool(existing.get("withheld_for_secret"))
            )
            records.append({
                "path": vpath, "ext": ext, "sha256": fhash, "size_bytes": len(raw), "os_mtime": mtime_str,
                "status": existing["status"], "unread_units": existing["unread_units"],
                "metadata": existing["metadata"], "secret_signals": existing["secret_signals"],
                "withheld_for_secret": existing.get("withheld_for_secret", False),
                "security_warnings": [],
                "extracted_text_file": ex_trel,
                "extracted_text_sha256": existing.get("extracted_text_sha256", ""),
                "extracted_chars": existing["extracted_chars"],
                "style_candidate": dup_style,
                "style_candidate_reason": dup_style_r,
                "material_role": dup_role,
                "material_role_reason": dup_role_r,
                "duplicate_of_hash": fhash,
            })
            continue

        cached = extract_cache.get(cache_key)
        cache_valid = False
        if isinstance(cached, dict):
            trel = str(cached.get("extracted_text_file", ""))
            c_meta = cached.get("metadata") or {}
            is_retryable_skip = bool(
                c_meta.get("markitdown_skipped_no_os_sandbox") or c_meta.get("markitdown_skipped_no_disk_tmp")
            )
            if not trel:
                if not is_retryable_skip:
                    cache_valid = True
            elif (
                _is_valid_cached_extracted_rel(out_dir, trel)
                and wg.is_managed_file_intact(out_dir, trel, managed_reg)
                and managed_reg.get("files", {}).get(trel, {}).get("sha256") == cached.get("extracted_text_sha256", "")
            ):
                cache_valid = True
                active_extracted_rels.add(trel)

        if cache_valid and isinstance(cached, dict):
            cache_hits += 1
            chars = cached.get("extracted_chars", 0)
            total_extracted_chars += chars
            secrets = cached.get("secret_signals", [])
            if secrets:
                secret_files.append({"path": vpath, "signals": secrets})
            trel_cached = cached.get("extracted_text_file", "")
            cached_text = wg.read_text_nofollow(out_dir, trel_cached) if trel_cached and not cached.get("withheld_for_secret") else ""
            is_style_c, style_reason_c = (
                (False, "withheld_for_secret")
                if cached.get("withheld_for_secret")
                else classify_style_candidate(vpath, ext, cached["status"], cached_text)
            )
            m_role_c, m_reason_c = classify_material_role(
                vpath, ext, cached["status"], cached_text, withheld=bool(cached.get("withheld_for_secret"))
            )
            rec = {
                "path": vpath, "ext": ext, "sha256": fhash, "size_bytes": len(raw), "os_mtime": mtime_str,
                "status": cached["status"], "unread_units": cached["unread_units"],
                "metadata": cached["metadata"], "secret_signals": secrets,
                "withheld_for_secret": cached.get("withheld_for_secret", False),
                "security_warnings": [],
                "extracted_text_file": trel_cached,
                "extracted_text_sha256": cached.get("extracted_text_sha256", ""),
                "extracted_chars": chars,
                "style_candidate": is_style_c, "style_candidate_reason": style_reason_c,
                "material_role": m_role_c, "material_role_reason": m_reason_c,
            }
            records.append(rec)
            seen_parse_keys[(fhash, ext)] = rec
            continue

        cache_misses += 1
        res = extract_single_bytes(vpath, ext, raw, pkgs, real_path=fpath, tmp_dir=tmp_dir)
        rec = finalize_and_store_payload(vpath, ext, fhash, len(raw), mtime_str, res)
        extract_cache[cache_key] = {
            "status": rec["status"],
            "unread_units": rec["unread_units"],
            "metadata": rec["metadata"],
            "secret_signals": rec["secret_signals"],
            "withheld_for_secret": rec["withheld_for_secret"],
            "extracted_text_file": rec["extracted_text_file"],
            "extracted_text_sha256": rec["extracted_text_sha256"],
            "extracted_chars": rec["extracted_chars"],
        }

    # Preserve vision_extracted files whose bound (path, sha256) is still an active non-withheld record
    active_path_hashes = {
        (r.get("path", ""), r.get("sha256", ""))
        for r in records
        if not r.get("withheld_for_secret") and r.get("status") != "excluded"
    }
    active_vision_rels: set[str] = set()
    for vitem in (vis_pre.get("items") or {}).values():
        if (
            isinstance(vitem, dict)
            and vitem.get("status") == "extracted"
            and not vitem.get("withheld_for_secret")
            and (vitem.get("path", ""), vitem.get("sha256", "")) in active_path_hashes
            and vitem.get("extracted_text_file")
        ):
            active_vision_rels.add(str(vitem["extracted_text_file"]))

    # Safely unlink ONLY verified script-managed extracted/vision files no longer active
    for rel_p, minfo in list(managed_reg.get("files", {}).items()):
        if not isinstance(minfo, dict):
            continue
        k = minfo.get("kind")
        if k == "extracted" and rel_p not in active_extracted_rels:
            wg.safe_unlink_managed(out_dir, rel_p, managed_reg)
        elif k == "vision_extracted" and rel_p not in active_vision_rels:
            wg.safe_unlink_managed(out_dir, rel_p, managed_reg)

    unique_records = [r for r in records if "duplicate_of_hash" not in r]
    status_counts = {"extracted": 0, "partial": 0, "failed": 0, "excluded": 0}
    for r in unique_records:
        st = r["status"]
        status_counts[st] = status_counts.get(st, 0) + 1

    active_candidate_count = status_counts["extracted"] + status_counts["partial"] + status_counts["failed"]
    unread_or_failed_count = status_counts["partial"] + status_counts["failed"]
    unread_ratio = (unread_or_failed_count / active_candidate_count) if active_candidate_count > 0 else 0.0

    backup_dir_warnings = [
        {"dir": dname, "file_count": cnt}
        for dname, cnt in sorted(dir_counts.items())
        if cnt >= 20 and any(kw in dname.lower() for kw in BACKUP_DIR_KEYWORDS)
    ]

    warnings: List[str] = []
    if (status_counts["extracted"] + status_counts["partial"]) > 150:
        warnings.append(f"去重后待处理文件数 ({status_counts['extracted'] + status_counts['partial']}) 超过 150 份，将自动分批整理")
    if total_extracted_chars > 600_000:
        warnings.append(f"提取总文本量 ({total_extracted_chars} 字符) 超过 600,000 字符，将自动按项目重点推进")
    if unread_or_failed_count >= 3 and unread_ratio > 0.20:
        warnings.append(
            f"局部漏读/未能读取文件数较多 ({unread_or_failed_count}/{active_candidate_count}, {unread_ratio:.0%})，已登记在清单中"
        )
    if backup_dir_warnings:
        warnings.append(
            "发现体量较大的疑似备份/归档目录（已按内容哈希自动去重并提示）: "
            + ", ".join(f"{b['dir']}({b['file_count']}份)" for b in backup_dir_warnings)
        )

    pause_reasons: List[str] = []
    if secret_files:
        pause_reasons.append(f"检测到疑似涉密或内部限定标识 ({len(secret_files)} 份文件，已扣留正文)")

    material_role_summary = summarize_material_roles(records)

    vision_queue: List[Dict[str, Any]] = []
    for r in unique_records:
        if r.get("withheld_for_secret") or r.get("status") == "excluded":
            continue
        rext = r.get("ext", "")
        if rext in IMAGE_EXTS:
            vision_queue.append({
                "path": r["path"], "sha256": r["sha256"], "ext": rext,
                "unit": "image", "reason": "image_requires_vision_or_ocr",
            })
        else:
            for u in r.get("unread_units", []):
                ur = str(u.get("reason", ""))
                if any(tok in ur for tok in ("scanned", "image", "chart", "mixed_image")):
                    vision_queue.append({
                        "path": r["path"], "sha256": r["sha256"], "ext": rext,
                        "unit": u.get("unit", "page"), "reason": ur,
                    })

    style_seen_hashes: Set[str] = set()
    style_candidate_files: List[str] = []
    for r in records:
        if r.get("withheld_for_secret") or r.get("status") == "excluded" or not r.get("style_candidate"):
            continue
        r_hash = str(r.get("sha256") or "")
        if r_hash and r_hash in style_seen_hashes:
            continue
        if r_hash:
            style_seen_hashes.add(r_hash)
        style_candidate_files.append(r["path"])

    duplicate_groups = {h: paths for h, paths in hash_to_paths.items() if len(paths) > 1}
    manifest = {
        "schema_version": "1.4",
        "parser_version": PARSER_VERSION,
        "parser_signature": psig,
        "scanned_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "source_dirs": [str(p) for p in source_dirs],
        "exclude_names": sorted(exclude_names),
        "output_dir": str(out_dir),
        "optional_packages": pkgs,
        "cache_stats": {"hits": cache_hits, "misses": cache_misses},
        "walk_errors": walk_errors,
        "total_discovered_entries": len(records),
        "unique_content_entries": len(unique_records),
        "duplicate_groups": duplicate_groups,
        "vision_queue": vision_queue,
        "style_candidate_files": style_candidate_files,
        "material_role_summary": material_role_summary,
        "files": records,
    }
    manifest_json = json.dumps(manifest, ensure_ascii=False, indent=2)
    manifest_sha256 = sha256_bytes(manifest_json.encode("utf-8"))
    scan_id = f"scan_{dt.datetime.now().strftime('%Y%m%d_%H%M%S')}_{manifest_sha256[:8]}"
    should_pause = bool(pause_reasons)
    next_action = "STOP_AND_WAIT_FOR_USER_CHECKPOINT_A" if should_pause else "PROCEED_TO_BATCH_UPSERT"

    receipt = {
        "scan_id": scan_id,
        "scanned_at": manifest["scanned_at"],
        "actual_output_dir": str(out_dir),
        "source_dirs_readonly": [str(p) for p in source_dirs],
        "auto_nested_in_parent": bool(resolved_info.get("auto_nested_in_parent")) if resolved_info else False,
        "total_discovered_entries": len(records),
        "unique_content_entries": len(unique_records),
        "duplicate_extra_count": len(records) - len(unique_records),
        "status_counts_unique": status_counts,
        "total_extracted_chars": total_extracted_chars,
        "unread_or_failed_count": unread_or_failed_count,
        "unread_ratio": round(unread_ratio, 4),
        "vision_pending_count": len(vision_queue),
        "style_candidate_count": len(manifest["style_candidate_files"]),
        "material_role_summary": material_role_summary,
        "secret_signal_files": secret_files,
        "backup_dir_warnings": backup_dir_warnings,
        "walk_errors": walk_errors,
        "warnings": warnings,
        "should_pause": should_pause,
        "pause_reasons": pause_reasons,
        "next_action": next_action,
    }

    wg.save_managed_registry(out_dir, managed_reg)
    wg.safe_atomic_write(out_dir, cache_rel, json.dumps(extract_cache, ensure_ascii=False, indent=2))
    wg.safe_atomic_write(out_dir, ".cache/manifest.json", manifest_json)
    wg.safe_atomic_write(out_dir, ".cache/scan_receipt.json", json.dumps(receipt, ensure_ascii=False, indent=2))
    wg.save_workflow_state(
        out_dir,
        {
            **prior_wf,
            "suite": wg.SUITE_NAME,
            "scan_status": "completed",
            "scan_id": scan_id,
            "manifest_sha256": manifest_sha256,
            "warnings": warnings,
            "should_pause": should_pause,
            "pause_reasons": pause_reasons,
            "checkpoint_a_cleared": not should_pause,
            "checkpoint_a_note": "" if should_pause else "no_pause_triggered",
            "scanned_at": manifest["scanned_at"],
        },
    )
    return receipt


def cmd_scan(args: argparse.Namespace) -> int:
    source_dirs = [Path(p).expanduser().resolve() for p in args.sources]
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
        with wg.store_lock(out_dir, require_verified=False):
            receipt = _run_scan_locked(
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
    except wg.WorkspaceError as exc:
        print(json.dumps(exc.to_dict(), ensure_ascii=False), file=sys.stderr)
        return 2

    print(json.dumps(receipt, ensure_ascii=False, indent=2))
    return 0


def cmd_read_excel(args: argparse.Namespace) -> int:
    manifest_entry: Optional[Dict[str, Any]] = None
    if args.output:
        try:
            out_dir = wg.validate_existing_workspace(Path(args.output).expanduser())
            mpath = out_dir / ".cache" / "manifest.json"
            if not mpath.exists():
                print(f"[WITHHELD_SECRET] manifest.json not found in '{args.output}'; run scan first.", file=sys.stderr)
                return 3
            m_raw = wg.read_text_nofollow(out_dir, ".cache/manifest.json")
            mdata = json.loads(m_raw)
            wf_p = wg.assert_no_symlink_chain(out_dir, wg.WORKFLOW_STATE_REL)
            if not wf_p.exists():
                print(f"[WITHHELD_SECRET] workflow_state.json missing in '{args.output}'; run completed scan first.", file=sys.stderr)
                return 3
            wf = wg.load_workflow_state(out_dir)
            if wf.get("scan_status") != "completed" or wf.get("manifest_sha256") != wg.sha256_str(m_raw):
                print(f"[WITHHELD_SECRET] Scan state in '{args.output}' is incomplete or drifted; run completed scan first.", file=sys.stderr)
                return 3
            if wf.get("should_pause") and not wf.get("checkpoint_a_cleared"):
                print(
                    "[WITHHELD_SECRET] Checkpoint A pause triggers are unresolved; clear Checkpoint A via ack-pause first.",
                    file=sys.stderr,
                )
                return 3
        except wg.WorkspaceError as exc:
            print(f"[ERROR] {exc}", file=sys.stderr)
            return 2
        req_abs = str(Path(args.file.split("::")[0]).expanduser().resolve()) + ("::" + args.file.split("::", 1)[1] if "::" in args.file else "")
        exclude_set = set(mdata.get("exclude_names", []))
        for idx_l, layer in enumerate(req_abs.split("::")):
            p_parts = Path(layer).parts[:-1] if idx_l == 0 else tuple(layer.split("/")[:-1])
            if any(p in exclude_set for p in p_parts):
                print(f"[WITHHELD_SECRET] Target workbook '{args.file}' resides in an excluded directory.", file=sys.stderr)
                return 3

        matched = [e for e in mdata.get("files", []) if e.get("path") in (args.file, req_abs)]
        if not matched:
            print(f"[WITHHELD_SECRET] Target workbook '{args.file}' is not present in active manifest.json.", file=sys.stderr)
            return 3
        manifest_entry = matched[0]
        if manifest_entry.get("withheld_for_secret") and not args.allow_secret:
            print(f"[WITHHELD_SECRET] Target workbook '{args.file}' is withheld in manifest.json.", file=sys.stderr)
            return 3
        if manifest_entry.get("status") not in ("extracted", "partial") and not (manifest_entry.get("withheld_for_secret") and args.allow_secret):
            print(f"[WITHHELD_SECRET] Target workbook '{args.file}' has disallowed status '{manifest_entry.get('status')}'.", file=sys.stderr)
            return 3

    raw = read_target_bytes_multi_zip(
        args.file,
        max_file_bytes=args.max_file_bytes,
        max_zip_depth=args.max_zip_depth,
        max_zip_bytes=args.max_zip_bytes,
    )
    if manifest_entry is not None and sha256_bytes(raw) != manifest_entry.get("sha256"):
        print(f"[WITHHELD_SECRET] Target workbook '{args.file}' changed on disk since last scan (hash mismatch).", file=sys.stderr)
        return 3

    target_ext = Path(args.file.split("::")[-1]).suffix.lower()
    if target_ext == ".xls":
        pkgs = optional_packages_status()
        parsed_xls = _read_xls_sheets_data(raw, pkgs)
        if parsed_xls["secret_hits"] and not args.allow_secret:
            print(
                f"[WITHHELD_SECRET] Refusing to print '{args.file}': detected restricted markers {parsed_xls['secret_hits']}.",
                file=sys.stderr,
            )
            return 3
        sheets_xls = parsed_xls["sheets"]
        if not args.sheet:
            print("Available sheets:", ", ".join(s["name"] for s in sheets_xls))
            target_xls = sheets_xls[:1]
        else:
            target_xls = [s for s in sheets_xls if s["name"] == args.sheet]
            if not target_xls:
                print(f"[ERROR] Sheet '{args.sheet}' not found. Available: {[s['name'] for s in sheets_xls]}", file=sys.stderr)
                return 2
        start_row, end_row = 1, 60
        col_range = _parse_col_spec(args.cols)
        if args.cell:
            mcell = re.match(r"^([A-Za-z]+)(\d+)$", args.cell.strip())
            if not mcell:
                print(f"[ERROR] Invalid cell reference '{args.cell}'", file=sys.stderr)
                return 2
            cidx = _col_letters_to_index(mcell.group(1))
            rnum_target = int(mcell.group(2))
            start_row, end_row = rnum_target, rnum_target
            col_range = (cidx, cidx)
        elif args.rows and ":" in args.rows:
            a, b = args.rows.split(":", 1)
            start_row = int(a) if a.strip() else 1
            end_row = int(b) if b.strip() else 999999
        for sh in target_xls:
            print(f"=== Sheet: {sh['name']} (total non-empty rows: {len(sh['rows'])}, date1904: {parsed_xls['meta']['date1904']}, merged: {len(sh['merged_cells'])}) ===")
            for rnum, cmap in sh["rows"]:
                if start_row <= rnum <= end_row:
                    rstr, _ = _render_sparse_row(cmap, col_range=col_range, max_cols_cap=None)
                    print(f"R{rnum}: " + rstr)
        return 0

    budget = ZipBudget(max_depth=1, max_bytes=DEFAULT_MAX_OOXML_TOTAL_BYTES, max_entries=500)
    with zipfile.ZipFile(io.BytesIO(raw)) as zf:
        try:
            sheets, shared, xf_formats, date1904 = _load_xlsx_sheets(zf, budget)
        except Exception as exc:
            print(f"[WITHHELD_SECRET] Secret check incomplete for '{args.file}' ({exc}); refusing to print cells.", file=sys.stderr)
            return 3

        # Scan ALL sheets for secret markers using shared budget and keep_rows=False!
        all_secrets: set[str] = set()
        for sname, spath in sheets:
            all_secrets.update(detect_secret_signals(sname))
            try:
                s_chk = _stream_xlsx_sheet(zf, spath, shared, xf_formats, date1904, budget, keep_rows=False)
            except Exception as exc:
                print(f"[WITHHELD_SECRET] Secret check incomplete on sheet '{sname}' ({exc}); refusing to print cells.", file=sys.stderr)
                return 3
            all_secrets.update(s_chk["secret_hits"])
        if all_secrets and not args.allow_secret:
            print(
                f"[WITHHELD_SECRET] Refusing to print '{args.file}': detected restricted markers {sorted(all_secrets)}.",
                file=sys.stderr,
            )
            return 3

        if not args.sheet:
            print("Available sheets:", ", ".join(name for name, _ in sheets))
            target_sheets = sheets[:1]
        else:
            target_sheets = [(n, p) for n, p in sheets if n == args.sheet]
            if not target_sheets:
                print(f"[ERROR] Sheet '{args.sheet}' not found. Available: {[n for n, _ in sheets]}", file=sys.stderr)
                return 2

        start_row, end_row = 1, 60
        col_range = _parse_col_spec(args.cols)
        if args.cell:
            mcell = re.match(r"^([A-Za-z]+)(\d+)$", args.cell.strip())
            if not mcell:
                print(f"[ERROR] Invalid cell reference '{args.cell}'", file=sys.stderr)
                return 2
            cidx = _col_letters_to_index(mcell.group(1))
            rnum_target = int(mcell.group(2))
            start_row, end_row = rnum_target, rnum_target
            col_range = (cidx, cidx)
        elif args.rows and ":" in args.rows:
            a, b = args.rows.split(":", 1)
            start_row = int(a) if a.strip() else 1
            end_row = int(b) if b.strip() else 999999

        for sname, spath in target_sheets:
            # Reuse same shared budget across read-excel passes!
            sres = _stream_xlsx_sheet(
                zf, spath, shared, xf_formats, date1904,
                budget,
                row_window=(start_row, end_row),
                keep_rows=True,
            )
            print(f"=== Sheet: {sname} (total non-empty rows: {sres['total_non_empty']}, date1904: {date1904}, no-cache formulas: {len(sres['no_cache_formulas'])}) ===")
            for rnum, cmap in sres["head_rows"]:
                rstr, _ = _render_sparse_row(cmap, col_range=col_range, max_cols_cap=None)
                print(f"R{rnum}: " + rstr)
            if sres["no_cache_formulas"]:
                print("--- Uncached formulas ---")
                for nc in sres["no_cache_formulas"]:
                    print(f"  {nc['cell']}: ={nc['formula']}")
    return 0


def cmd_read_chunk(args: argparse.Namespace) -> int:
    """Safely read untruncated character ranges from any scanned document (e.g. long Word/PDF/MD/TXT)."""
    tmp_dir: Optional[Path] = None
    manifest_entry: Optional[Dict[str, Any]] = None
    if args.output:
        try:
            out_dir = wg.validate_existing_workspace(Path(args.output).expanduser())
            mpath = out_dir / ".cache" / "manifest.json"
            if not mpath.exists():
                print(f"[WITHHELD_SECRET] manifest.json not found in '{args.output}'; run scan first.", file=sys.stderr)
                return 3
            m_raw = wg.read_text_nofollow(out_dir, ".cache/manifest.json")
            mdata = json.loads(m_raw)
            wf_p = wg.assert_no_symlink_chain(out_dir, wg.WORKFLOW_STATE_REL)
            if not wf_p.exists():
                print(f"[WITHHELD_SECRET] workflow_state.json missing in '{args.output}'; run scan first.", file=sys.stderr)
                return 3
            wf = wg.load_workflow_state(out_dir)
            if wf.get("scan_status") != "completed" or wf.get("manifest_sha256") != wg.sha256_str(m_raw):
                print(f"[WITHHELD_SECRET] Scan state in '{args.output}' is incomplete or drifted.", file=sys.stderr)
                return 3
            if wf.get("should_pause") and not wf.get("checkpoint_a_cleared"):
                print("[WITHHELD_SECRET] Checkpoint A pause triggers are unresolved.", file=sys.stderr)
                return 3
            tmp_dir = out_dir / ".cache" / "tmp"
        except wg.WorkspaceError as exc:
            print(f"[ERROR] {exc}", file=sys.stderr)
            return 2
        req_abs = str(Path(args.file.split("::")[0]).expanduser().resolve()) + ("::" + args.file.split("::", 1)[1] if "::" in args.file else "")
        exclude_set = set(mdata.get("exclude_names", []))
        for idx_l, layer in enumerate(req_abs.split("::")):
            p_parts = Path(layer).parts[:-1] if idx_l == 0 else tuple(layer.split("/")[:-1])
            if any(p in exclude_set for p in p_parts):
                print(f"[WITHHELD_SECRET] Target '{args.file}' resides in an excluded directory.", file=sys.stderr)
                return 3
        matched = [e for e in mdata.get("files", []) if e.get("path") in (args.file, req_abs)]
        if not matched:
            print(f"[WITHHELD_SECRET] Target '{args.file}' not found in active manifest.json.", file=sys.stderr)
            return 3
        manifest_entry = matched[0]
        if manifest_entry.get("withheld_for_secret") and not args.allow_secret:
            print(f"[WITHHELD_SECRET] Target '{args.file}' is withheld in manifest.json.", file=sys.stderr)
            return 3

    raw = read_target_bytes_multi_zip(
        args.file,
        max_file_bytes=args.max_file_bytes,
        max_zip_depth=args.max_zip_depth,
        max_zip_bytes=args.max_zip_bytes,
    )
    if manifest_entry is not None and sha256_bytes(raw) != manifest_entry.get("sha256"):
        print(f"[WITHHELD_SECRET] Target '{args.file}' changed on disk since last scan (hash mismatch).", file=sys.stderr)
        return 3

    pkgs = optional_packages_status()
    real_p = Path(args.file).expanduser().resolve() if "::" not in args.file and Path(args.file).expanduser().exists() else None
    ext = Path(args.file.split("::")[-1]).suffix.lower()
    res = extract_single_bytes(args.file, ext, raw, pkgs, real_path=real_p, tmp_dir=tmp_dir)
    full_text = res.get("text", "")
    secrets = sorted(set(detect_secret_signals(full_text)) | set(res.get("precomputed_secrets", [])))
    if secrets and not args.allow_secret:
        print(f"[WITHHELD_SECRET] Refusing to print '{args.file}': detected restricted markers {secrets}.", file=sys.stderr)
        return 3

    start_idx = max(0, int(args.start))
    length = max(1, int(args.length))
    end_idx = min(len(full_text), start_idx + length)
    print(f"=== Chunk start={start_idx} end={end_idx} total_chars={len(full_text)} status={res.get('status')} ===")
    print(full_text[start_idx:end_idx])
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="wanglaosi-yearend-organizer scanner & extractor")
    sub = parser.add_subparsers(dest="command", required=True)

    p_scan = sub.add_parser("scan", help="Read-only scan & extract source directories")
    p_scan.add_argument("--sources", nargs="+", required=True, help="One or more source directories")
    p_scan.add_argument("--output", default="", help="Optional independent output directory (defaults to subfolder in CWD)")
    p_scan.add_argument("--cwd", default="", help="Optional initial working directory override")
    p_scan.add_argument("--exclude-dirs", default="", help="Comma-separated directory names to exclude")
    p_scan.add_argument("--max-zip-depth", type=int, default=2)
    p_scan.add_argument("--max-zip-bytes", type=int, default=20 * 1024 * 1024)
    p_scan.add_argument("--max-file-bytes", type=int, default=DEFAULT_MAX_FILE_BYTES)
    p_scan.add_argument("--max-chars-per-file", type=int, default=12000)
    p_scan.add_argument("--force", action="store_true", help="Allow overwriting bound source_dirs on existing workspace")

    p_xls = sub.add_parser("read-excel", help="Read exact cells/headers/formulas from .xlsx or .xls")
    p_xls.add_argument("--file", required=True, help="Path to .xlsx or .xls (supports zip::inner)")
    p_xls.add_argument("--sheet", default="", help="Sheet name")
    p_xls.add_argument("--rows", default="1:60", help="Row range start:end")
    p_xls.add_argument("--cols", default="all", help="Column range e.g. A:ZZ, 95:110, or all")
    p_xls.add_argument("--cell", default="", help="Single cell e.g. CW5")
    p_xls.add_argument("--output", default="", help="Optional output dir to check manifest withholding")
    p_xls.add_argument("--allow-secret", action="store_true", help="Allow reading after explicit user approval")
    p_xls.add_argument("--max-zip-depth", type=int, default=2)
    p_xls.add_argument("--max-zip-bytes", type=int, default=20 * 1024 * 1024)
    p_xls.add_argument("--max-file-bytes", type=int, default=DEFAULT_MAX_FILE_BYTES)

    p_chk = sub.add_parser("read-chunk", help="Read untruncated text slice from any scanned document")
    p_chk.add_argument("--file", required=True, help="Path to file (supports zip::inner)")
    p_chk.add_argument("--start", type=int, default=0, help="Start char offset (0-based)")
    p_chk.add_argument("--length", type=int, default=8000, help="Characters to print")
    p_chk.add_argument("--output", default="", help="Optional output dir to check manifest withholding")
    p_chk.add_argument("--allow-secret", action="store_true", help="Allow reading after explicit user approval")
    p_chk.add_argument("--max-zip-depth", type=int, default=2)
    p_chk.add_argument("--max-zip-bytes", type=int, default=20 * 1024 * 1024)
    p_chk.add_argument("--max-file-bytes", type=int, default=DEFAULT_MAX_FILE_BYTES)
    return parser


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    if args.command == "scan":
        return cmd_scan(args)
    if args.command == "read-excel":
        return cmd_read_excel(args)
    if args.command == "read-chunk":
        return cmd_read_chunk(args)
    return 1


if __name__ == "__main__":
    sys.exit(main())
