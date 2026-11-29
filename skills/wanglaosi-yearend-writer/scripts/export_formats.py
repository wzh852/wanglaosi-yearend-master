#!/usr/bin/env python3
"""
Pure-Python deterministic multi-format exporter for wanglaosi-yearend-writer.

Converts audited Markdown manuscripts into:
- .docx (native ECMA-376 OpenXML Word document, editable headings/paragraphs/bold/lists/tables)
- .html (standalone escaped print-friendly HTML)
- .txt (clean readable UTF-8 plain text)
- .pdf (best-effort via local headless Chrome/Edge/cupsfilter inside tmp_dir, never modifying content)

Uses deterministic ZIP timestamps so identical audited content produces identical SHA-256 hashes.
"""

from __future__ import annotations

import html
import io
import os
import re
import shutil
import subprocess
import uuid
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from xml.sax.saxutils import escape as xml_escape

FIXED_ZIP_DT = (2026, 1, 1, 0, 0, 0)


def _zip_writestr_det(zf: zipfile.ZipFile, name: str, data: bytes) -> None:
    zi = zipfile.ZipInfo(filename=name, date_time=FIXED_ZIP_DT)
    zi.compress_type = zipfile.ZIP_DEFLATED
    zi.external_attr = 0o644 << 16
    zf.writestr(zi, data)


def parse_markdown_blocks(md_text: str) -> List[Dict[str, Any]]:
    """Parse Markdown into clean structural blocks (heading, paragraph, bullet, ordered, quote, table)."""
    lines = (md_text or "").replace("\r\n", "\n").replace("\r", "\n").split("\n")
    blocks: List[Dict[str, Any]] = []
    i = 0
    n = len(lines)

    while i < n:
        ln = lines[i]
        stripped = ln.strip()
        if not stripped or re.match(r"^[-*_]{3,}$", stripped):
            i += 1
            continue

        # Headings
        mh = re.match(r"^(#{1,4})\s+(.+)$", stripped)
        if mh:
            blocks.append({"type": "heading", "level": min(len(mh.group(1)), 3), "text": mh.group(2).strip()})
            i += 1
            continue

        # Tables (header + separator |---|---|)
        if "|" in stripped and i + 1 < n and re.match(r"^\|?\s*[:\-]+(?:\s*\|\s*[:\-]+)+\s*\|?$", lines[i + 1].strip()):
            def _split_row(rline: str) -> List[str]:
                s = rline.strip().strip("|")
                return [c.strip() for c in s.split("|")]
            headers = _split_row(stripped)
            i += 2
            rows: List[List[str]] = []
            while i < n and "|" in lines[i].strip() and lines[i].strip():
                rows.append(_split_row(lines[i]))
                i += 1
            blocks.append({"type": "table", "headers": headers, "rows": rows})
            continue

        # Blockquote
        if stripped.startswith(">"):
            q_lines = []
            while i < n and lines[i].strip().startswith(">"):
                q_lines.append(lines[i].strip().lstrip(">").strip())
                i += 1
            blocks.append({"type": "quote", "text": " ".join(q_lines)})
            continue

        # Bullet / Ordered list items
        mb = re.match(r"^[-*+]\s+(.+)$", stripped)
        if mb:
            blocks.append({"type": "bullet", "text": mb.group(1).strip()})
            i += 1
            continue
        mo = re.match(r"^(\d+)[.)]\s+(.+)$", stripped)
        if mo:
            blocks.append({"type": "ordered", "num": mo.group(1), "text": mo.group(2).strip()})
            i += 1
            continue

        # Paragraph
        p_lines = [stripped]
        i += 1
        while i < n:
            nxt = lines[i].strip()
            if (
                not nxt
                or re.match(r"^#{1,4}\s+", nxt)
                or re.match(r"^[-*+]\s+", nxt)
                or re.match(r"^\d+[.)]\s+", nxt)
                or nxt.startswith(">")
                or re.match(r"^[-*_]{3,}$", nxt)
                or ("|" in nxt and i + 1 < n and re.match(r"^\|?\s*[:\-]+", lines[i + 1].strip()))
            ):
                break
            p_lines.append(nxt)
            i += 1
        blocks.append({"type": "paragraph", "text": " ".join(p_lines)})
    return blocks


def _split_inline_runs(text: str) -> List[Tuple[str, bool]]:
    """Split text into [(segment, is_bold)] handling **bold** spans cleanly."""
    runs: List[Tuple[str, bool]] = []
    pos = 0
    for m in re.finditer(r"\*\*(.+?)\*\*", text):
        if m.start() > pos:
            runs.append((text[pos : m.start()], False))
        runs.append((m.group(1), True))
        pos = m.end()
    if pos < len(text):
        runs.append((text[pos:], False))
    return runs or [(text, False)]


def _docx_runs_xml(text: str, force_bold: bool = False, size_half_pt: Optional[int] = None, color_hex: Optional[str] = None) -> str:
    out: List[str] = []
    for seg, is_bold in _split_inline_runs(text):
        rpr_parts = ['<w:rFonts w:ascii="PingFang SC" w:eastAsia="微软雅黑" w:hAnsi="PingFang SC"/>']
        if force_bold or is_bold:
            rpr_parts.append("<w:b/>")
        if size_half_pt is not None:
            rpr_parts.append(f'<w:sz w:val="{size_half_pt}"/><w:szCs w:val="{size_half_pt}"/>')
        if color_hex:
            rpr_parts.append(f'<w:color w:val="{color_hex}"/>')
        rpr = f"<w:rPr>{''.join(rpr_parts)}</w:rPr>"
        escaped = xml_escape(seg)
        out.append(f'<w:r>{rpr}<w:t xml:space="preserve">{escaped}</w:t></w:r>')
    return "".join(out)


def render_docx_bytes(md_text: str, title: str = "年度工作总结") -> bytes:
    """Build a valid, editable ECMA-376 .docx file directly in memory."""
    blocks = parse_markdown_blocks(md_text)
    body_xml: List[str] = []

    for blk in blocks:
        btype = blk["type"]
        if btype == "heading":
            lvl = blk["level"]
            sz_map = {1: 36, 2: 28, 3: 24}
            col_map = {1: "1F3A5F", 2: "1F3A5F", 3: "2C3E50"}
            before = 240 if lvl > 1 else 120
            after = 120 if lvl == 1 else 80
            ppr = f'<w:pPr><w:pStyle w:val="Heading{lvl}"/><w:spacing w:before="{before}" w:after="{after}"/></w:pPr>'
            body_xml.append(f"<w:p>{ppr}{_docx_runs_xml(blk['text'], force_bold=True, size_half_pt=sz_map[lvl], color_hex=col_map[lvl])}</w:p>")
        elif btype == "bullet":
            ppr = '<w:pPr><w:spacing w:after="80" w:line="320" w:lineRule="auto"/><w:ind w:left="420" w:hanging="210"/></w:pPr>'
            body_xml.append(f"<w:p>{ppr}{_docx_runs_xml('• ' + blk['text'], size_half_pt=21)}</w:p>")
        elif btype == "ordered":
            ppr = '<w:pPr><w:spacing w:after="80" w:line="320" w:lineRule="auto"/><w:ind w:left="420" w:hanging="260"/></w:pPr>'
            body_xml.append(f"<w:p>{ppr}{_docx_runs_xml(blk['num'] + '. ' + blk['text'], size_half_pt=21)}</w:p>")
        elif btype == "quote":
            ppr = '<w:pPr><w:pBdr><w:left w:val="single" w:sz="12" w:space="12" w:color="4A6FA5"/></w:pBdr><w:spacing w:before="80" w:after="100" w:line="320" w:lineRule="auto"/><w:ind w:left="420"/></w:pPr>'
            body_xml.append(f"<w:p>{ppr}{_docx_runs_xml(blk['text'], size_half_pt=20, color_hex='4B5563')}</w:p>")
        elif btype == "table":
            headers = blk["headers"]
            rows = blk["rows"]
            ncols = max([len(headers)] + [len(r) for r in rows] + [1])
            col_w = max(1200, 9000 // ncols)
            tbl_grid = "".join(f'<w:gridCol w:w="{col_w}"/>' for _ in range(ncols))
            tbl_pr = (
                "<w:tblPr>"
                '<w:tblW w:w="9000" w:type="dxa"/>'
                "<w:tblBorders>"
                '<w:top w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>'
                '<w:left w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>'
                '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>'
                '<w:right w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>'
                '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
                '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
                "</w:tblBorders>"
                "</w:tblPr>"
            )
            tr_xmls: List[str] = []
            for r_idx, row in enumerate([headers] + rows):
                is_hdr = r_idx == 0
                cells_xml: List[str] = []
                for c_idx in range(ncols):
                    cell_txt = row[c_idx] if c_idx < len(row) else ""
                    shd = '<w:shd w:val="clear" w:color="auto" w:fill="F1F5F9"/>' if is_hdr else ""
                    tc_pr = f'<w:tcPr><w:tcW w:w="{col_w}" w:type="dxa"/>{shd}</w:tcPr>'
                    p_cell = f"<w:p><w:pPr><w:spacing w:before=\"40\" w:after=\"40\"/></w:pPr>{_docx_runs_xml(cell_txt, force_bold=is_hdr, size_half_pt=20)}</w:p>"
                    cells_xml.append(f"<w:tc>{tc_pr}{p_cell}</w:tc>")
                tr_xmls.append(f"<w:tr>{''.join(cells_xml)}</w:tr>")
            body_xml.append(f"<w:tbl>{tbl_pr}<w:tblGrid>{tbl_grid}</w:tblGrid>{''.join(tr_xmls)}</w:tbl>")
        else:
            ppr = '<w:pPr><w:spacing w:after="120" w:line="340" w:lineRule="auto"/></w:pPr>'
            body_xml.append(f"<w:p>{ppr}{_docx_runs_xml(blk['text'], size_half_pt=21)}</w:p>")

    if not body_xml:
        body_xml.append("<w:p><w:r><w:t></w:t></w:r></w:p>")

    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body>{''.join(body_xml)}"
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'
        "</w:body></w:document>"
    )
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:docDefaults><w:rPrDefault><w:rPr>'
        '<w:rFonts w:ascii="PingFang SC" w:eastAsia="微软雅黑" w:hAnsi="PingFang SC"/>'
        '<w:sz w:val="21"/><w:szCs w:val="21"/>'
        '</w:rPr></w:rPrDefault></w:docDefaults>'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
        '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="2"/></w:pPr></w:style>'
        "</w:styles>"
    )
    settings_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:defaultTabStop w:val="420"/>'
        '<w:characterSpacingControl w:val="doNotCompress"/>'
        '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>'
        "</w:settings>"
    )
    font_table_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:font w:name="PingFang SC"><w:charset w:val="86"/><w:family w:val="swiss"/><w:pitch w:val="variable"/></w:font>'
        '<w:font w:name="微软雅黑"><w:charset w:val="86"/><w:family w:val="swiss"/><w:pitch w:val="variable"/></w:font>'
        "</w:fonts>"
    )
    app_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
        "<Application>wanglaosi-yearend-writer</Application>"
        "<DocSecurity>0</DocSecurity>"
        "<ScaleCrop>false</ScaleCrop>"
        "<LinksUpToDate>false</LinksUpToDate>"
        "<SharedDoc>false</SharedDoc>"
        "<HyperlinksChanged>false</HyperlinksChanged>"
        "<AppVersion>16.0000</AppVersion>"
        "</Properties>"
    )
    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
        '<Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>'
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
        "</Types>"
    )
    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
        "</Relationships>"
    )
    doc_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>'
        "</Relationships>"
    )
    core_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" '
        'xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        f"<dc:title>{xml_escape(title)}</dc:title>"
        "<dc:creator>wanglaosi-yearend-writer</dc:creator>"
        '<dcterms:created xsi:type="dcterms:W3CDTF">2026-01-01T00:00:00Z</dcterms:created>'
        '<dcterms:modified xsi:type="dcterms:W3CDTF">2026-01-01T00:00:00Z</dcterms:modified>'
        "</cp:coreProperties>"
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        _zip_writestr_det(zf, "[Content_Types].xml", content_types_xml.encode("utf-8"))
        _zip_writestr_det(zf, "_rels/.rels", root_rels_xml.encode("utf-8"))
        _zip_writestr_det(zf, "docProps/core.xml", core_xml.encode("utf-8"))
        _zip_writestr_det(zf, "docProps/app.xml", app_xml.encode("utf-8"))
        _zip_writestr_det(zf, "word/document.xml", document_xml.encode("utf-8"))
        _zip_writestr_det(zf, "word/styles.xml", styles_xml.encode("utf-8"))
        _zip_writestr_det(zf, "word/settings.xml", settings_xml.encode("utf-8"))
        _zip_writestr_det(zf, "word/fontTable.xml", font_table_xml.encode("utf-8"))
        _zip_writestr_det(zf, "word/_rels/document.xml.rels", doc_rels_xml.encode("utf-8"))
    return buf.getvalue()


def _inline_html(text: str) -> str:
    parts = []
    for seg, is_bold in _split_inline_runs(text):
        esc = html.escape(seg)
        parts.append(f"<strong>{esc}</strong>" if is_bold else esc)
    return "".join(parts)


def render_html_bytes(md_text: str, title: str = "年度工作总结") -> bytes:
    blocks = parse_markdown_blocks(md_text)
    body_parts: List[str] = []
    in_ul = False
    in_ol = False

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
            body_parts.append(f"<h{lvl}>{_inline_html(blk['text'])}</h{lvl}>")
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

    page = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{html.escape(title)}</title>
<style>
  body {{ font-family: -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif; color: #1f2937; line-height: 1.75; max-width: 820px; margin: 40px auto; padding: 0 24px; background: #fff; }}
  h1 {{ color: #1f3a5f; border-bottom: 2px solid #e5e7eb; padding-bottom: 10px; font-size: 24px; }}
  h2 {{ color: #1f3a5f; margin-top: 28px; font-size: 19px; }}
  h3 {{ color: #334155; margin-top: 20px; font-size: 16px; }}
  p, li {{ font-size: 15px; }}
  blockquote {{ border-left: 3px solid #4a6fa5; padding: 6px 14px; margin: 12px 0; color: #4b5563; background: #f8fafc; }}
  table {{ border-collapse: collapse; width: 100%; margin: 16px 0; font-size: 14px; }}
  th, td {{ border: 1px solid #cbd5e1; padding: 8px 10px; text-align: left; }}
  th {{ background: #f1f5f9; font-weight: 600; }}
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
    blocks = parse_markdown_blocks(md_text)
    out: List[str] = []
    for blk in blocks:
        bt = blk["type"]
        clean = re.sub(r"\*\*(.+?)\*\*", r"\1", blk.get("text", ""))
        if bt == "heading":
            prefix = "" if blk["level"] == 1 else ("## " if blk["level"] == 2 else "### ")
            out.append(f"\n{prefix}{clean}")
            if blk["level"] == 1:
                out.append("=" * min(len(clean) * 2, 48))
        elif bt == "bullet":
            out.append(f"  - {clean}")
        elif bt == "ordered":
            out.append(f"  {blk['num']}. {clean}")
        elif bt == "quote":
            out.append(f"  | {clean}")
        elif bt == "table":
            out.append(" | ".join(blk["headers"]))
            out.append("-" * 36)
            for row in blk["rows"]:
                out.append(" | ".join(row))
        else:
            out.append(clean)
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


def render_pdf_bytes(md_text: str, title: str, tmp_dir: Path) -> bytes:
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
        html_p.write_bytes(render_html_bytes(md_text, title=title))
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
