#!/usr/bin/env python3
"""
Pure-Python zero-dependency Editorial Word (.docx) OOXML Renderer (MIT).

Consumes structured parsed output from export_formats.parse_editorial_document()
and renders three award-grade white-ground themes:
- swiss_monograph: 68:32 sculptural masthead, 28:72 Swiss watermark split grid,
  em-dash relaxed list, 40:60 buffered reflection & roadmap split.
- consulting_flagship: Two-tone top accent bar, 3-col executive summary banner,
  2x2 gapped independent project & action cards.
- oriental_editorial: Magazine double-rule masthead, museum centered KPI strip,
  12:88 calm sidebar index & optimal reading measure.

Guarantees 100% content conservation: any standalone paragraphs, lists, quotes,
code blocks, tables, or table-bearing subsections outside grid-eligible runs
are rendered cleanly in source order with zero text dropped.
"""

from __future__ import annotations

import io
import re
import unicodedata
import zipfile
from dataclasses import dataclass
from typing import Any, Dict, List, Optional, Tuple
from xml.sax.saxutils import escape as xml_escape

FIXED_ZIP_DT = (2026, 1, 1, 0, 0, 0)
PAGE_W_DXA = 11906
PAGE_H_DXA = 16838
MARGIN_LR_DXA = 1320
MARGIN_TB_DXA = 1280
CONTENT_W_DXA = PAGE_W_DXA - MARGIN_LR_DXA * 2  # 9266 dxa

CN_PREFIX_RE = re.compile(r"^[一二三四五六七八九十]+、\s*")
NUM_PREFIX_RE = re.compile(r"^(\d+)(?:、\s*|\.(?!\d)\s*)(.+)$")


def _sanitize_xml_10(text: str) -> str:
    """Strip characters disallowed in XML 1.0 (C0 controls except tab/nl/cr, surrogates, U+FFFE/U+FFFF)."""
    if not text:
        return ""
    out: List[str] = []
    for ch in text:
        cp = ord(ch)
        if cp in (0x9, 0xA, 0xD) or (0x20 <= cp <= 0xD7FF) or (0xE000 <= cp <= 0xFFFD) or (0x10000 <= cp <= 0x10FFFF):
            out.append(ch)
    return "".join(out)


def _esc_xml(text: str) -> str:
    return xml_escape(_sanitize_xml_10(text))


def _build_tbl_pr(tbl_w_xml: str, borders_inner_xml: str, cell_mar_inner_xml: str) -> str:
    """Build schema-valid CT_TblPr preserving ECMA-376 child order: tblW -> tblBorders -> tblLayout -> tblCellMar."""
    return (
        "<w:tblPr>"
        f"{tbl_w_xml}"
        f"<w:tblBorders>{borders_inner_xml}</w:tblBorders>"
        '<w:tblLayout w:type="fixed"/>'
        f"<w:tblCellMar>{cell_mar_inner_xml}</w:tblCellMar>"
        "</w:tblPr>"
    )


@dataclass(frozen=True)
class ThemeSpec:
    theme_id: str
    display_name: str
    archetype: str      # "swiss_monograph" | "consulting_flagship" | "oriental_editorial"
    font_ea: str
    font_ascii: str
    font_head_ea: str
    font_head_ascii: str
    font_mono: str
    primary: str
    accent: str
    watermark: str
    text_main: str
    text_muted: str
    text_light: str
    line_strong: str
    line_subtle: str
    bg_card: str
    bg_th: str
    bg_zebra: str
    bg_code: str
    kicker: str
    footer_brand: str


THEMES: Dict[str, ThemeSpec] = {
    "swiss_monograph": ThemeSpec(
        theme_id="swiss_monograph",
        display_name="01_瑞士国际主义白皮书",
        archetype="swiss_monograph",
        font_ea="PingFang SC",
        font_ascii="PingFang SC",
        font_head_ea="PingFang SC",
        font_head_ascii="PingFang SC",
        font_mono="Menlo",
        primary="0F172A",
        accent="1E40AF",
        watermark="CBD5E1",
        text_main="1E293B",
        text_muted="475569",
        text_light="64748B",
        line_strong="0F172A",
        line_subtle="E2E8F0",
        bg_card="F6F7F9",
        bg_th="EFF2F6",
        bg_zebra="F9FAFB",
        bg_code="F1F5F9",
        kicker="EXECUTIVE MONOGRAPH  ·  ANNUAL REVIEW",
        footer_brand="年度工作汇报 · 瑞士白皮书版",
    ),
    "consulting_flagship": ThemeSpec(
        theme_id="consulting_flagship",
        display_name="02_现代旗舰咨询年报",
        archetype="consulting_flagship",
        font_ea="PingFang SC",
        font_ascii="PingFang SC",
        font_head_ea="PingFang SC",
        font_head_ascii="PingFang SC",
        font_mono="Menlo",
        primary="16324F",
        accent="0E7490",
        watermark="BAE6FD",
        text_main="1E293B",
        text_muted="475569",
        text_light="64748B",
        line_strong="16324F",
        line_subtle="DCE4EC",
        bg_card="F4F7FA",
        bg_th="EAF0F6",
        bg_zebra="F8FAFC",
        bg_code="EEF2F6",
        kicker="STRATEGIC BRIEFING  ·  DELIVERY REPORT",
        footer_brand="年度工作汇报 · 旗舰咨询版",
    ),
    "oriental_editorial": ThemeSpec(
        theme_id="oriental_editorial",
        display_name="03_当代东方雅致年报",
        archetype="oriental_editorial",
        font_ea="Songti SC",
        font_ascii="Georgia",
        font_head_ea="PingFang SC",
        font_head_ascii="PingFang SC",
        font_mono="Menlo",
        primary="141815",
        accent="2F6B3B",
        watermark="CBD5CE",
        text_main="1F2421",
        text_muted="4B554E",
        text_light="6B726D",
        line_strong="141815",
        line_subtle="DDE2DD",
        bg_card="F6F8F5",
        bg_th="EEF1ED",
        bg_zebra="FAFBF9",
        bg_code="F1F3F0",
        kicker="ANNUAL ARCHIVE  ·  WORK REPORT",
        footer_brand="年度工作汇报 · 东方雅致版",
    ),
}


def _zip_writestr_det(zf: zipfile.ZipFile, name: str, data: bytes) -> None:
    zi = zipfile.ZipInfo(filename=name, date_time=FIXED_ZIP_DT)
    zi.compress_type = zipfile.ZIP_DEFLATED
    zi.create_system = 3
    zi.external_attr = 0o644 << 16
    zf.writestr(zi, data)


def _display_width(text: str) -> int:
    w = 0
    for ch in text:
        ea = unicodedata.east_asian_width(ch)
        w += 2 if ea in ("W", "F") else 1
    return w


def _clean_cn_section_title(text: str) -> str:
    return CN_PREFIX_RE.sub("", text).strip()


def _split_sculptural_title(title: str) -> Tuple[str, str]:
    """Split leading year/month prefix when remainder has >= 4 chars to avoid orphan wrapping."""
    m = re.match(r"^(\d{4}年(?:\d{1,2}(?:[—\-~～]\d{1,2})?月)?)(.+)$", title.strip())
    if m and len(m.group(2).strip()) >= 4:
        return m.group(1).strip(), m.group(2).strip()
    return "", title.strip()


def _split_num_unit(val_str: str) -> Tuple[str, str]:
    m = re.match(r"^([+\-<>≤≥≈~]?\d+(?:[.,]\d+)*)\s*([^0-9.,\s].*)$", val_str.strip())
    if m:
        return m.group(1), f" {m.group(2)}"
    return val_str.strip(), ""


def _tokenize_inline(text: str, auto_lead_bold: bool = False) -> List[Tuple[str, str]]:
    """Tokenize **bold** and 1+ backtick `code` spans cleanly without touching ** inside code."""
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
    if not tokens:
        tokens = [(text, "text")]

    if auto_lead_bold and tokens and tokens[0][1] == "text":
        ml = re.match(r"^([^\s，。；！？：:]{2,16}[：:])(.*)$", tokens[0][0])
        if ml:
            new_tokens = [(ml.group(1), "lead_bold")]
            if ml.group(2):
                new_tokens.append((ml.group(2), "text"))
            tokens = new_tokens + tokens[1:]
    return tokens


def _single_run(
    text: str,
    *,
    ea: str,
    ascii_f: str,
    sz: int,
    color: str,
    bold: bool = False,
    tracking: Optional[int] = None,
    shading: str = "",
) -> str:
    rpr_parts = [f'<w:rFonts w:ascii="{ascii_f}" w:eastAsia="{ea}" w:hAnsi="{ascii_f}"/>']
    if bold:
        rpr_parts.append("<w:b/>")
    rpr_parts.append(f'<w:color w:val="{color}"/>')
    if tracking is not None:
        rpr_parts.append(f'<w:spacing w:val="{tracking}"/>')
    rpr_parts.append(f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/>')
    if shading:
        rpr_parts.append(f'<w:shd w:val="clear" w:color="auto" w:fill="{shading}"/>')
    return f'<w:r><w:rPr>{"".join(rpr_parts)}</w:rPr><w:t xml:space="preserve">{_esc_xml(text)}</w:t></w:r>'


def _runs_xml(
    text: str,
    theme: ThemeSpec,
    *,
    force_bold: bool = False,
    size_half_pt: int = 19,
    color_hex: Optional[str] = None,
    heading_font: bool = False,
    auto_lead_bold: bool = False,
    tracking: Optional[int] = None,
) -> str:
    ea_f = theme.font_head_ea if heading_font else theme.font_ea
    asc_f = theme.font_head_ascii if heading_font else theme.font_ascii
    base_col = color_hex or theme.text_main

    out: List[str] = []
    for seg, kind in _tokenize_inline(text, auto_lead_bold=auto_lead_bold):
        if not seg:
            continue
        rpr: List[str] = []
        if kind == "code":
            rpr.append(f'<w:rFonts w:ascii="{theme.font_mono}" w:eastAsia="{ea_f}" w:hAnsi="{theme.font_mono}"/>')
            if force_bold:
                rpr.append("<w:b/>")
            rpr.append(f'<w:color w:val="{theme.primary}"/>')
            sz_c = max(15, size_half_pt - 2)
            rpr.append(f'<w:sz w:val="{sz_c}"/><w:szCs w:val="{sz_c}"/>')
            rpr.append(f'<w:shd w:val="clear" w:color="auto" w:fill="{theme.bg_code}"/>')
        else:
            rpr.append(f'<w:rFonts w:ascii="{asc_f}" w:eastAsia="{ea_f}" w:hAnsi="{asc_f}"/>')
            if force_bold or kind in ("bold", "lead_bold"):
                rpr.append("<w:b/>")
            col = theme.primary if kind == "lead_bold" else base_col
            rpr.append(f'<w:color w:val="{col}"/>')
            if tracking is not None:
                rpr.append(f'<w:spacing w:val="{tracking}"/>')
            rpr.append(f'<w:sz w:val="{size_half_pt}"/><w:szCs w:val="{size_half_pt}"/>')
        out.append(f'<w:r><w:rPr>{"".join(rpr)}</w:rPr><w:t xml:space="preserve">{_esc_xml(seg)}</w:t></w:r>')
    return "".join(out)


def _spacer(after_dxa: int = 120) -> str:
    return f'<w:p><w:pPr><w:spacing w:before="0" w:after="{after_dxa}" w:line="20" w:lineRule="exact"/></w:pPr></w:p>'


def _tiny_bar_para() -> str:
    return (
        '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr>'
        '<w:r><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr><w:t xml:space="preserve"> </w:t></w:r></w:p>'
    )


def _two_segment_p_rule(left_col: str, right_col: str, left_pct: int = 800, left_sz: int = 20, right_sz: int = 4) -> str:
    right_pct = 5000 - left_pct
    left_w = int(CONTENT_W_DXA * (left_pct / 5000.0))
    right_w = CONTENT_W_DXA - left_w
    tbl_pr = _build_tbl_pr(
        '<w:tblW w:w="5000" w:type="pct"/>',
        '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>',
        '<w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/>',
    )
    tc1 = (
        f'<w:tc><w:tcPr><w:tcW w:w="{left_pct}" w:type="pct"/>'
        f'<w:tcBorders><w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="single" w:sz="{left_sz}" w:space="0" w:color="{left_col}"/><w:right w:val="none"/></w:tcBorders>'
        '</w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr></w:p></w:tc>'
    )
    tc2 = (
        f'<w:tc><w:tcPr><w:tcW w:w="{right_pct}" w:type="pct"/>'
        f'<w:tcBorders><w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="single" w:sz="{right_sz}" w:space="0" w:color="{right_col}"/><w:right w:val="none"/></w:tcBorders>'
        '</w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr></w:p></w:tc>'
    )
    return (
        f'<w:tbl>{tbl_pr}<w:tblGrid><w:gridCol w:w="{left_w}"/><w:gridCol w:w="{right_w}"/></w:tblGrid>'
        f'<w:tr><w:trPr><w:trHeight w:val="40" w:hRule="exact"/></w:trPr>{tc1}{tc2}</w:tr></w:tbl>'
    )


def _buffered_callout(
    label: str,
    text: str,
    theme: ThemeSpec,
    *,
    bar_col: Optional[str] = None,
    bg_fill: Optional[str] = None,
    total_w: int = CONTENT_W_DXA,
    text_sz: int = 18,
) -> str:
    b_col = bar_col or theme.accent
    fill = bg_fill or theme.bg_card
    bar_w = 55
    buf_w = 175
    txt_w = total_w - bar_w - buf_w
    tbl_pr = _build_tbl_pr(
        f'<w:tblW w:w="{total_w}" w:type="dxa"/>',
        '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>',
        '<w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/>',
    )
    tc_bar = f'<w:tc><w:tcPr><w:tcW w:w="{bar_w}" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="{b_col}"/></w:tcPr>{_tiny_bar_para()}</w:tc>'
    tc_buf = f'<w:tc><w:tcPr><w:tcW w:w="{buf_w}" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="{fill}"/></w:tcPr>{_tiny_bar_para()}</w:tc>'
    p_lbl = (
        '<w:p><w:pPr><w:spacing w:before="115" w:after="45"/><w:ind w:right="150"/></w:pPr>'
        f'{_single_run(label, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=14, color=b_col, bold=True, tracking=28)}</w:p>'
    )
    p_body = (
        '<w:p><w:pPr><w:spacing w:before="0" w:after="115" w:line="340" w:lineRule="auto"/><w:ind w:right="150"/></w:pPr>'
        f'{_runs_xml(text, theme, size_half_pt=text_sz, color_hex=theme.text_main, auto_lead_bold=True)}</w:p>'
    )
    tc_txt = (
        f'<w:tc><w:tcPr><w:tcW w:w="{txt_w}" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="{fill}"/>'
        '<w:tcMar><w:top w:w="130" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="130" w:type="dxa"/><w:right w:w="150" w:type="dxa"/></w:tcMar>'
        f'<w:vAlign w:val="center"/></w:tcPr>{p_lbl}{p_body}</w:tc>'
    )
    return (
        f'<w:tbl>{tbl_pr}<w:tblGrid><w:gridCol w:w="{bar_w}"/><w:gridCol w:w="{buf_w}"/><w:gridCol w:w="{txt_w}"/></w:tblGrid>'
        f'<w:tr><w:trPr><w:cantSplit/></w:trPr>{tc_bar}{tc_buf}{tc_txt}</w:tr></w:tbl>'
    )


def _render_code_block(code_text: str, lang: str, theme: ThemeSpec) -> str:
    """Render a fenced code block preserving indentation, newlines, and literal brackets."""
    lines = code_text.split("\n")
    ps: List[str] = []
    if lang:
        ps.append(
            '<w:p><w:pPr><w:spacing w:before="90" w:after="35"/><w:ind w:left="140" w:right="140"/></w:pPr>'
            f'{_single_run(lang.upper(), ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=13, color=theme.text_light, bold=True, tracking=20)}</w:p>'
        )
    for li, ln in enumerate(lines):
        bef = "95" if (li == 0 and not lang) else "0"
        aft = "95" if li == len(lines) - 1 else "20"
        disp = ln if ln != "" else " "
        ps.append(
            f'<w:p><w:pPr><w:spacing w:before="{bef}" w:after="{aft}" w:line="260" w:lineRule="auto"/><w:ind w:left="140" w:right="140"/></w:pPr>'
            f'{_single_run(disp, ea=theme.font_ea, ascii_f=theme.font_mono, sz=16, color=theme.primary)}</w:p>'
        )
    tbl_pr = _build_tbl_pr(
        '<w:tblW w:w="5000" w:type="pct"/>',
        (
            f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{theme.line_subtle}"/>'
            f'<w:left w:val="single" w:sz="12" w:space="0" w:color="{theme.line_subtle}"/>'
            f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{theme.line_subtle}"/>'
            f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{theme.line_subtle}"/>'
        ),
        '<w:top w:w="100" w:type="dxa"/><w:left w:w="140" w:type="dxa"/><w:bottom w:w="100" w:type="dxa"/><w:right w:w="140" w:type="dxa"/>',
    )
    tc_pr = (
        f'<w:tcPr><w:tcW w:w="5000" w:type="pct"/>'
        f'<w:shd w:val="clear" w:color="auto" w:fill="{theme.bg_code}"/></w:tcPr>'
    )
    return (
        f'<w:tbl>{tbl_pr}<w:tblGrid><w:gridCol w:w="{CONTENT_W_DXA}"/></w:tblGrid>'
        f'<w:tr><w:tc>{tc_pr}{"".join(ps)}</w:tc></w:tr></w:tbl>{_spacer(120)}'
    )


def _render_masthead(meta: Dict[str, str], lead_paras: List[str], theme: ThemeSpec) -> List[str]:
    raw_title = meta.get("title") or "年度工作总结"
    period_eyebrow, main_title = _split_sculptural_title(raw_title)
    subtitle = meta.get("subtitle") or ""
    reporter = meta.get("reporter") or ""
    period = meta.get("period") or ""
    doc_type = meta.get("doc_type") or ""
    meta_pairs = [(k, v) for k, v in [("汇报人", reporter), ("汇报周期", period), ("文档类型", doc_type)] if v]
    out: List[str] = []

    title_sz = 56 if _display_width(main_title) <= 22 else (46 if _display_width(main_title) <= 34 else 38)

    if theme.archetype == "swiss_monograph":
        out.append(_two_segment_p_rule(theme.accent, theme.primary, left_pct=1100, left_sz=24, right_sz=24))
        out.append(_spacer(90))

        if meta_pairs:
            left_w = 6160
            gap_w = 220
            right_w = CONTENT_W_DXA - left_w - gap_w
            tbl_pr = _build_tbl_pr(
                '<w:tblW w:w="5000" w:type="pct"/>',
                (
                    f'<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="single" w:sz="6" w:space="0" w:color="{theme.line_subtle}"/>'
                    '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
                ),
                '<w:top w:w="20" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="140" w:type="dxa"/><w:right w:w="0" w:type="dxa"/>',
            )
            p_kicker = (
                '<w:p><w:pPr><w:spacing w:before="0" w:after="55"/></w:pPr>'
                f'{_single_run(theme.kicker, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=14, color=theme.accent, bold=True, tracking=34)}</w:p>'
            )
            p_year = (
                '<w:p><w:pPr><w:spacing w:before="0" w:after="20"/></w:pPr>'
                f'{_single_run(period_eyebrow, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=25, color=theme.text_muted)}</w:p>'
            ) if period_eyebrow else ""
            p_title = (
                '<w:p><w:pPr><w:spacing w:before="0" w:after="85" w:line="260" w:lineRule="auto"/></w:pPr>'
                f'{_single_run(main_title, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=title_sz, color=theme.primary, bold=True, tracking=-12)}</w:p>'
            )
            p_sub = (
                '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="300" w:lineRule="auto"/></w:pPr>'
                f'{_single_run(subtitle, ea=theme.font_ea, ascii_f=theme.font_ascii, sz=17, color=theme.text_muted)}</w:p>'
            ) if subtitle else ""

            meta_ps: List[str] = [
                '<w:p><w:pPr><w:spacing w:before="0" w:after="70"/><w:ind w:left="160"/></w:pPr>'
                + _single_run("  DOCUMENT INDEX  ", ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=13, color="FFFFFF", bold=True, tracking=24, shading=theme.primary)
                + "</w:p>"
            ]
            for idx_m, (mk, mv) in enumerate(meta_pairs):
                aft = "0" if idx_m == len(meta_pairs) - 1 else "65"
                meta_ps.append(
                    '<w:p><w:pPr><w:spacing w:before="0" w:after="14"/><w:ind w:left="160"/></w:pPr>'
                    f'{_single_run(mk, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=14, color=theme.text_light)}</w:p>'
                )
                meta_ps.append(
                    f'<w:p><w:pPr><w:spacing w:before="0" w:after="{aft}"/><w:ind w:left="160"/></w:pPr>'
                    f'{_single_run(mv, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=16, color=theme.primary, bold=True)}</w:p>'
                )

            tc_l_bdr = f'<w:tcBorders><w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="single" w:sz="6" w:space="0" w:color="{theme.line_subtle}"/><w:right w:val="none"/></w:tcBorders>'
            tc_r_bdr = (
                f'<w:tcBorders><w:top w:val="none"/><w:left w:val="single" w:sz="6" w:space="0" w:color="{theme.line_subtle}"/>'
                f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{theme.line_subtle}"/><w:right w:val="none"/></w:tcBorders>'
            )
            tc1 = f'<w:tc><w:tcPr><w:tcW w:w="{left_w}" w:type="dxa"/>{tc_l_bdr}<w:vAlign w:val="center"/></w:tcPr>{p_kicker}{p_year}{p_title}{p_sub}</w:tc>'
            tc_g = f'<w:tc><w:tcPr><w:tcW w:w="{gap_w}" w:type="dxa"/>{tc_l_bdr}</w:tcPr><w:p/></w:tc>'
            tc2 = (
                f'<w:tc><w:tcPr><w:tcW w:w="{right_w}" w:type="dxa"/>{tc_r_bdr}'
                '<w:tcMar><w:top w:w="20" w:type="dxa"/><w:left w:w="160" w:type="dxa"/><w:bottom w:w="140" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tcMar>'
                f'<w:vAlign w:val="center"/></w:tcPr>{"".join(meta_ps)}</w:tc>'
            )
            out.append(
                f'<w:tbl>{tbl_pr}<w:tblGrid><w:gridCol w:w="{left_w}"/><w:gridCol w:w="{gap_w}"/><w:gridCol w:w="{right_w}"/></w:tblGrid>'
                f'<w:tr><w:trPr><w:cantSplit/></w:trPr>{tc1}{tc_g}{tc2}</w:tr></w:tbl>'
            )
        else:
            out.append(
                '<w:p><w:pPr><w:spacing w:before="0" w:after="45"/></w:pPr>'
                f'{_single_run(theme.kicker, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=14, color=theme.accent, bold=True, tracking=34)}</w:p>'
            )
            if period_eyebrow:
                out.append(
                    '<w:p><w:pPr><w:spacing w:before="0" w:after="20"/></w:pPr>'
                    f'{_single_run(period_eyebrow, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=25, color=theme.text_muted)}</w:p>'
                )
            out.append(
                f'<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="12" w:color="{theme.line_subtle}"/></w:pBdr>'
                f'<w:spacing w:before="0" w:after="110" w:line="260" w:lineRule="auto"/></w:pPr>'
                f'{_single_run(main_title, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=title_sz, color=theme.primary, bold=True, tracking=-12)}</w:p>'
            )
            if subtitle:
                out.append(
                    '<w:p><w:pPr><w:spacing w:before="0" w:after="100" w:line="300" w:lineRule="auto"/></w:pPr>'
                    f'{_single_run(subtitle, ea=theme.font_ea, ascii_f=theme.font_ascii, sz=17, color=theme.text_muted)}</w:p>'
                )
        out.append(_spacer(120))
        for lp in lead_paras:
            out.append(
                '<w:p><w:pPr><w:spacing w:before="0" w:after="140" w:line="372" w:lineRule="auto"/></w:pPr>'
                f'{_runs_xml(lp, theme, size_half_pt=19, color_hex=theme.text_muted)}</w:p>'
            )

    elif theme.archetype == "consulting_flagship":
        out.append(_two_segment_p_rule(theme.accent, theme.primary, left_pct=1300, left_sz=28, right_sz=28))
        out.append(
            '<w:p><w:pPr><w:spacing w:before="120" w:after="45"/></w:pPr>'
            f'{_single_run(theme.kicker, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=14, color=theme.accent, bold=True, tracking=34)}</w:p>'
        )
        if period_eyebrow:
            out.append(
                '<w:p><w:pPr><w:spacing w:before="0" w:after="18"/></w:pPr>'
                f'{_single_run(period_eyebrow, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=25, color=theme.text_muted)}</w:p>'
            )
        out.append(
            f'<w:p><w:pPr><w:spacing w:before="0" w:after="70" w:line="260" w:lineRule="auto"/></w:pPr>'
            f'{_single_run(main_title, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=title_sz, color=theme.primary, bold=True, tracking=-12)}</w:p>'
        )
        if subtitle:
            out.append(
                '<w:p><w:pPr><w:spacing w:before="0" w:after="85" w:line="290" w:lineRule="auto"/></w:pPr>'
                f'{_single_run(subtitle, ea=theme.font_ea, ascii_f=theme.font_ascii, sz=19, color=theme.text_muted)}</w:p>'
            )
        if meta_pairs:
            meta_txt = "    ·    ".join(f"{k}：{v}" for k, v in meta_pairs)
            out.append(
                '<w:p><w:pPr><w:spacing w:before="0" w:after="130"/></w:pPr>'
                f'{_single_run(meta_txt, ea=theme.font_ea, ascii_f=theme.font_ascii, sz=17, color=theme.text_light)}</w:p>'
            )
        if lead_paras:
            if len(lead_paras) == 1:
                out.append(_buffered_callout("EXECUTIVE SUMMARY · 核心概览", lead_paras[0], theme))
                out.append(_spacer(140))
            else:
                for lp in lead_paras:
                    out.append(
                        '<w:p><w:pPr><w:spacing w:before="0" w:after="135" w:line="372" w:lineRule="auto"/></w:pPr>'
                        f'{_runs_xml(lp, theme, size_half_pt=19, color_hex=theme.text_main)}</w:p>'
                    )

    else:  # oriental_editorial
        out.append(
            f'<w:p><w:pPr><w:pBdr><w:top w:val="single" w:sz="22" w:space="8" w:color="{theme.primary}"/>'
            f'<w:bottom w:val="single" w:sz="6" w:space="6" w:color="{theme.primary}"/></w:pBdr>'
            f'<w:spacing w:before="0" w:after="125"/></w:pPr>'
            f'{_single_run(theme.kicker, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=15, color=theme.accent, bold=True, tracking=36)}</w:p>'
        )
        if period_eyebrow:
            out.append(
                '<w:p><w:pPr><w:spacing w:before="0" w:after="20"/></w:pPr>'
                f'{_single_run(period_eyebrow, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=25, color=theme.text_muted)}</w:p>'
            )
        title_sz_ink = min(60, title_sz + 2)
        out.append(
            f'<w:p><w:pPr><w:spacing w:before="0" w:after="75" w:line="260" w:lineRule="auto"/></w:pPr>'
            f'{_single_run(main_title, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=title_sz_ink, color=theme.primary, bold=True, tracking=-12)}</w:p>'
        )
        if subtitle:
            out.append(
                '<w:p><w:pPr><w:spacing w:before="0" w:after="90" w:line="300" w:lineRule="auto"/></w:pPr>'
                f'{_single_run(subtitle, ea=theme.font_ea, ascii_f=theme.font_ascii, sz=19, color=theme.text_muted)}</w:p>'
            )
        if meta_pairs:
            meta_runs_list: List[str] = []
            for idx_m, (mk, mv) in enumerate(meta_pairs):
                if idx_m > 0:
                    meta_runs_list.append(_single_run("    ｜    ", ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=17, color=theme.text_light))
                meta_runs_list.append(_single_run(f"{mk}：", ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=17, color=theme.text_light))
                meta_runs_list.append(_single_run(mv, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=17, color=theme.primary, bold=True))
            out.append(
                f'<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="4" w:space="8" w:color="{theme.line_subtle}"/></w:pBdr>'
                f'<w:spacing w:before="0" w:after="135"/></w:pPr>{"".join(meta_runs_list)}</w:p>'
            )
        for lp in lead_paras:
            out.append(
                '<w:p><w:pPr><w:spacing w:before="0" w:after="145" w:line="384" w:lineRule="auto"/></w:pPr>'
                f'{_runs_xml(lp, theme, size_half_pt=19, color_hex=theme.text_main)}</w:p>'
            )

    return out


def _allocate_positive_widths(weights: List[float], total_w: int, min_w: int) -> List[int]:
    """Allocate integer widths summing strictly to total_w with every width > 0."""
    n = len(weights)
    if n <= 0:
        return []
    safe_min = min(min_w, max(120, total_w // (n * 2)))
    base = [safe_min] * n
    rem = total_w - safe_min * n
    if rem <= 0:
        even = total_w // n
        widths = [even] * n
        widths[0] += total_w - sum(widths)
        return widths
    wsum = sum(max(1.0, float(w)) for w in weights)
    extra = [int(round(rem * (max(1.0, float(w)) / wsum))) for w in weights]
    widths = [base[i] + extra[i] for i in range(n)]
    diff = total_w - sum(widths)
    if diff != 0:
        # Adjust iteratively across largest columns so no column ever flips negative
        order = sorted(range(n), key=lambda i: widths[i], reverse=True)
        step = 1 if diff > 0 else -1
        for k in range(abs(diff)):
            for idx in order:
                if step > 0 or widths[idx] > 120:
                    widths[idx] += step
                    break
    return widths


def _render_kpi_row(items: List[Dict[str, str]], theme: ThemeSpec) -> str:
    n = len(items)
    if n == 0:
        return ""
    if theme.archetype == "oriental_editorial":
        weights = [max(_display_width(it["value"]) * 1.4, _display_width(it["label"]), 11.0) for it in items]
        widths = _allocate_positive_widths(weights, CONTENT_W_DXA, min_w=1400)
        grid_xml = "".join(f'<w:gridCol w:w="{w}"/>' for w in widths)
        tbl_pr = _build_tbl_pr(
            '<w:tblW w:w="5000" w:type="pct"/>',
            (
                f'<w:top w:val="single" w:sz="14" w:space="0" w:color="{theme.primary}"/>'
                '<w:left w:val="none"/>'
                f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{theme.primary}"/>'
                '<w:right w:val="none"/><w:insideH w:val="none"/>'
                f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="{theme.line_subtle}"/>'
            ),
            '<w:top w:w="155" w:type="dxa"/><w:left w:w="90" w:type="dxa"/><w:bottom w:w="155" w:type="dxa"/><w:right w:w="90" w:type="dxa"/>',
        )
        tcs = []
        for idx, it in enumerate(items):
            num_s, unit_s = _split_num_unit(it["value"])
            r_val = _single_run(num_s, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=50, color=theme.primary, bold=True, tracking=-14)
            if unit_s:
                r_val += _single_run(unit_s, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=18, color=theme.accent, bold=True)
            p_v = f'<w:p><w:pPr><w:spacing w:before="110" w:after="45"/><w:jc w:val="center"/></w:pPr>{r_val}</w:p>'
            p_l = (
                f'<w:p><w:pPr><w:spacing w:before="0" w:after="{"18" if it.get("note") else "110"}"/><w:jc w:val="center"/></w:pPr>'
                f'{_single_run(it["label"], ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=17, color=theme.text_main, bold=True)}</w:p>'
            )
            p_n = (
                f'<w:p><w:pPr><w:spacing w:before="0" w:after="110"/><w:jc w:val="center"/></w:pPr>'
                f'{_single_run(it["note"], ea=theme.font_ea, ascii_f=theme.font_ascii, sz=14, color=theme.text_light)}</w:p>'
            ) if it.get("note") else ""
            lb = '<w:left w:val="none"/>' if idx == 0 else f'<w:left w:val="single" w:sz="4" w:space="0" w:color="{theme.line_subtle}"/>'
            rb = '<w:right w:val="none"/>' if idx == n - 1 else f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{theme.line_subtle}"/>'
            bdrs = f'<w:tcBorders><w:top w:val="single" w:sz="14" w:space="0" w:color="{theme.primary}"/>{lb}<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{theme.primary}"/>{rb}</w:tcBorders>'
            tcs.append(f'<w:tc><w:tcPr><w:tcW w:w="{widths[idx]}" w:type="dxa"/>{bdrs}<w:vAlign w:val="center"/></w:tcPr>{p_v}{p_l}{p_n}</w:tc>')
        return f'<w:tbl>{tbl_pr}<w:tblGrid>{grid_xml}</w:tblGrid><w:tr><w:trPr><w:cantSplit/></w:trPr>{"".join(tcs)}</w:tr></w:tbl>{_spacer(140)}'

    gap_w = 150
    avail_w = CONTENT_W_DXA - gap_w * (n - 1)
    weights = [max(_display_width(it["value"]) * 1.45, _display_width(it["label"]), 11.0) for it in items]
    card_ws = _allocate_positive_widths(weights, avail_w, min_w=1350)

    cols_xml: List[str] = []
    body_tcs: List[str] = []
    top_col = theme.primary if theme.archetype == "swiss_monograph" else theme.accent

    tbl_pr = _build_tbl_pr(
        '<w:tblW w:w="5000" w:type="pct"/>',
        '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>',
        '<w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/>',
    )

    for idx, it in enumerate(items):
        cw = card_ws[idx]
        cols_xml.append(f'<w:gridCol w:w="{cw}"/>')

        num_s, unit_s = _split_num_unit(it["value"])
        r_val = _single_run(num_s, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=48, color=theme.primary, bold=True, tracking=-14)
        if unit_s:
            r_val += _single_run(unit_s, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=18, color=theme.accent, bold=True)

        p_v = f'<w:p><w:pPr><w:spacing w:before="115" w:after="40"/><w:ind w:left="130" w:right="110"/><w:jc w:val="left"/></w:pPr>{r_val}</w:p>'
        p_l = (
            f'<w:p><w:pPr><w:spacing w:before="0" w:after="{"18" if it.get("note") else "115"}"/><w:ind w:left="130" w:right="110"/><w:jc w:val="left"/></w:pPr>'
            f'{_single_run(it["label"], ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=17, color=theme.text_main, bold=True)}</w:p>'
        )
        p_n = (
            f'<w:p><w:pPr><w:spacing w:before="0" w:after="115"/><w:ind w:left="130" w:right="110"/><w:jc w:val="left"/></w:pPr>'
            f'{_single_run(it["note"], ea=theme.font_ea, ascii_f=theme.font_ascii, sz=14, color=theme.text_light)}</w:p>'
        ) if it.get("note") else ""

        shd = f'<w:shd w:val="clear" w:color="auto" w:fill="{theme.bg_card}"/>'
        bdrs = (
            f'<w:tcBorders><w:top w:val="single" w:sz="18" w:space="0" w:color="{top_col}"/>'
            '<w:left w:val="none"/>'
            f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{theme.line_subtle}"/><w:right w:val="none"/></w:tcBorders>'
        )
        mar = '<w:tcMar><w:top w:w="130" w:type="dxa"/><w:left w:w="130" w:type="dxa"/><w:bottom w:w="130" w:type="dxa"/><w:right w:w="110" w:type="dxa"/></w:tcMar>'
        body_tcs.append(f'<w:tc><w:tcPr><w:tcW w:w="{cw}" w:type="dxa"/>{bdrs}{shd}{mar}<w:vAlign w:val="top"/></w:tcPr>{p_v}{p_l}{p_n}</w:tc>')

        if idx < n - 1:
            cols_xml.append(f'<w:gridCol w:w="{gap_w}"/>')
            gap_cell = (
                f'<w:tc><w:tcPr><w:tcW w:w="{gap_w}" w:type="dxa"/>'
                '<w:tcBorders><w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/></w:tcBorders>'
                '</w:tcPr>' + _tiny_bar_para() + '</w:tc>'
            )
            body_tcs.append(gap_cell)

    return (
        f'<w:tbl>{tbl_pr}<w:tblGrid>{"".join(cols_xml)}</w:tblGrid>'
        f'<w:tr><w:trPr><w:cantSplit/></w:trPr>{"".join(body_tcs)}</w:tr>'
        f'</w:tbl>{_spacer(140)}'
    )


def _render_kpi_section(items: List[Dict[str, str]], theme: ThemeSpec) -> str:
    """Render KPI items in chunks of up to 4 per row so many metrics stay readable."""
    chunks = [items[i : i + 4] for i in range(0, len(items), 4)]
    return "".join(_render_kpi_row(ch, theme) for ch in chunks)


def _render_section_header(sec_idx: int, raw_title: str, theme: ThemeSpec) -> List[str]:
    clean_title = _clean_cn_section_title(raw_title)
    tag = f"{sec_idx:02d}"
    out: List[str] = []
    eyebrow = f"SECTION {tag}"

    if theme.archetype == "oriental_editorial":
        out.append(
            '<w:p><w:pPr><w:keepNext/><w:spacing w:before="220" w:after="36"/></w:pPr>'
            + _single_run(f" {tag} ", ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=18, color="FFFFFF", bold=True, shading=theme.primary)
            + _single_run(f"   {eyebrow}", ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=14, color=theme.accent, bold=True, tracking=28)
            + "</w:p>"
        )
        out.append(
            f'<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:keepNext/><w:keepLines/><w:spacing w:before="0" w:after="55"/></w:pPr>'
            f'{_runs_xml(clean_title, theme, force_bold=True, size_half_pt=34, color_hex=theme.primary, heading_font=True)}</w:p>'
        )
        out.append(_two_segment_p_rule(theme.accent, theme.line_subtle, left_pct=750, left_sz=20, right_sz=6))
        out.append(_spacer(120))
    else:
        out.append(
            f'<w:p><w:pPr><w:keepNext/><w:spacing w:before="220" w:after="24"/></w:pPr>'
            f'{_single_run(eyebrow, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=14, color=theme.accent, bold=True, tracking=30)}</w:p>'
        )
        out.append(
            f'<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:keepNext/><w:keepLines/><w:spacing w:before="0" w:after="55"/></w:pPr>'
            f'{_runs_xml(clean_title, theme, force_bold=True, size_half_pt=34, color_hex=theme.primary, heading_font=True)}</w:p>'
        )
        out.append(_two_segment_p_rule(theme.accent, theme.line_subtle, left_pct=750, left_sz=22, right_sz=6))
        out.append(_spacer(125))

    return out


def _render_subsection_heading(title: str, theme: ThemeSpec) -> str:
    return (
        f'<w:p><w:pPr><w:pStyle w:val="Heading2"/><w:keepNext/><w:keepLines/>'
        f'<w:pBdr><w:left w:val="single" w:sz="16" w:space="10" w:color="{theme.accent}"/></w:pBdr>'
        f'<w:spacing w:before="155" w:after="80"/><w:ind w:left="100"/></w:pPr>'
        f'{_runs_xml(title, theme, force_bold=True, size_half_pt=21, color_hex=theme.primary, heading_font=True)}</w:p>'
    )


def _render_inline_flow_block(blk: Dict[str, Any], theme: ThemeSpec) -> List[str]:
    """Render any standalone block (heading/paragraph/bullet/ordered/quote/table/kpi/code_block)."""
    bt = blk["type"]
    if bt == "heading":
        lvl = blk.get("level", 3)
        style_id = f"Heading{min(max(lvl, 1), 3)}"
        sz = 26 if lvl == 2 else (21 if lvl == 3 else 19)
        return [
            f'<w:p><w:pPr><w:pStyle w:val="{style_id}"/><w:keepNext/><w:keepLines/><w:spacing w:before="150" w:after="75"/></w:pPr>'
            f'{_runs_xml(blk["text"], theme, force_bold=True, size_half_pt=sz, color_hex=theme.primary, heading_font=True)}</w:p>'
        ]
    if bt == "kpi":
        return [_render_kpi_section(blk["items"], theme)]
    if bt == "quote":
        return [_buffered_callout("KEY POINT · 核心摘录", blk["text"], theme), _spacer(130)]
    if bt == "table":
        return [_render_modern_table(blk["headers"], blk["rows"], theme)]
    if bt == "code_block":
        return [_render_code_block(blk["code"], blk.get("lang", ""), theme)]
    if bt == "bullet":
        ppr = '<w:pPr><w:spacing w:before="0" w:after="85" w:line="355" w:lineRule="auto"/><w:ind w:left="340" w:hanging="210"/></w:pPr>'
        b_r = _single_run("—  ", ea=theme.font_ea, ascii_f=theme.font_ascii, sz=18, color=theme.accent, bold=True)
        t_r = _runs_xml(blk["text"], theme, size_half_pt=19, color_hex=theme.text_main, auto_lead_bold=True)
        return [f"<w:p>{ppr}{b_r}{t_r}</w:p>"]
    if bt == "ordered":
        ppr = '<w:pPr><w:spacing w:before="0" w:after="85" w:line="355" w:lineRule="auto"/><w:ind w:left="380" w:hanging="240"/></w:pPr>'
        n_r = _single_run(f"{blk['num']}. ", ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=18, color=theme.accent, bold=True)
        t_r = _runs_xml(blk["text"], theme, size_half_pt=19, color_hex=theme.text_main, auto_lead_bold=True)
        return [f"<w:p>{ppr}{n_r}{t_r}</w:p>"]
    return [
        '<w:p><w:pPr><w:spacing w:before="0" w:after="130" w:line="372" w:lineRule="auto"/></w:pPr>'
        f'{_runs_xml(blk["text"], theme, size_half_pt=19, color_hex=theme.text_main)}</w:p>'
    ]


def _render_swiss_split_subsections(subs: List[Dict[str, Any]], theme: ThemeSpec) -> str:
    left_w = 2620
    gap_w = 180
    right_w = CONTENT_W_DXA - left_w - gap_w
    tbl_pr = _build_tbl_pr(
        '<w:tblW w:w="5000" w:type="pct"/>',
        (
            f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{theme.line_subtle}"/>'
            '<w:left w:val="none"/>'
            f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{theme.line_subtle}"/>'
            '<w:right w:val="none"/>'
            f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{theme.line_subtle}"/>'
            '<w:insideV w:val="none"/>'
        ),
        '<w:top w:w="135" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="135" w:type="dxa"/><w:right w:w="0" w:type="dxa"/>',
    )

    trs: List[str] = []
    for idx, sub in enumerate(subs):
        m = NUM_PREFIX_RE.match(sub["title"])
        num_str = f"{int(m.group(1)):02d}" if m else f"{idx + 1:02d}"
        title_str = m.group(2) if m else sub["title"]

        p_num = (
            '<w:p><w:pPr><w:spacing w:before="20" w:after="20"/></w:pPr>'
            f'{_single_run(num_str, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=42, color=theme.watermark, bold=True, tracking=-10)}</w:p>'
        )
        p_sub = (
            '<w:p><w:pPr><w:pStyle w:val="Heading2"/><w:spacing w:before="0" w:after="20" w:line="270" w:lineRule="auto"/></w:pPr>'
            f'{_runs_xml(title_str, theme, force_bold=True, size_half_pt=20, color_hex=theme.primary, heading_font=True)}</w:p>'
        )

        right_ps: List[str] = []
        items = sub["items"]
        if not items:
            right_ps.append(_tiny_bar_para())
        for bi, blk in enumerate(items):
            bef = "20" if bi == 0 else "0"
            aft = "20" if bi == len(items) - 1 else "85"
            if blk["type"] == "bullet":
                ppr = f'<w:pPr><w:spacing w:before="{bef}" w:after="{aft}" w:line="355" w:lineRule="auto"/><w:ind w:left="260" w:hanging="220"/></w:pPr>'
                b_r = _single_run("—  ", ea=theme.font_ea, ascii_f=theme.font_ascii, sz=18, color=theme.accent, bold=True)
                t_r = _runs_xml(blk["text"], theme, size_half_pt=18, color_hex=theme.text_main, auto_lead_bold=True)
                right_ps.append(f"<w:p>{ppr}{b_r}{t_r}</w:p>")
            elif blk["type"] == "ordered":
                ppr = f'<w:pPr><w:spacing w:before="{bef}" w:after="{aft}" w:line="355" w:lineRule="auto"/><w:ind w:left="280" w:hanging="220"/></w:pPr>'
                n_r = _single_run(f"{blk['num']}. ", ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=18, color=theme.accent, bold=True)
                t_r = _runs_xml(blk["text"], theme, size_half_pt=18, color_hex=theme.text_main, auto_lead_bold=True)
                right_ps.append(f"<w:p>{ppr}{n_r}{t_r}</w:p>")
            elif blk["type"] == "quote":
                ppr = f'<w:pPr><w:pBdr><w:left w:val="single" w:sz="12" w:space="8" w:color="{theme.accent}"/></w:pBdr><w:spacing w:before="{bef}" w:after="{aft}" w:line="340" w:lineRule="auto"/><w:ind w:left="140"/></w:pPr>'
                right_ps.append(f"<w:p>{ppr}{_runs_xml(blk['text'], theme, size_half_pt=18, color_hex=theme.text_muted, auto_lead_bold=True)}</w:p>")
            else:
                ppr = f'<w:pPr><w:spacing w:before="{bef}" w:after="{aft}" w:line="355" w:lineRule="auto"/></w:pPr>'
                right_ps.append(f"<w:p>{ppr}{_runs_xml(blk['text'], theme, size_half_pt=18, color_hex=theme.text_main)}</w:p>")

        top_bdr = f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{theme.line_subtle}"/>'
        bot_bdr = f'<w:bottom w:val="single" w:sz="{"6" if idx == len(subs) - 1 else "4"}" w:space="0" w:color="{theme.line_subtle}"/>'
        tc_bdrs = f'<w:tcBorders>{top_bdr}<w:left w:val="none"/>{bot_bdr}<w:right w:val="none"/></w:tcBorders>'

        tc1 = (
            f'<w:tc><w:tcPr><w:tcW w:w="{left_w}" w:type="dxa"/>{tc_bdrs}'
            '<w:tcMar><w:top w:w="135" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="135" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tcMar>'
            f'<w:vAlign w:val="top"/></w:tcPr>{p_num}{p_sub}</w:tc>'
        )
        tc_gap = f'<w:tc><w:tcPr><w:tcW w:w="{gap_w}" w:type="dxa"/>{tc_bdrs}</w:tcPr>{_tiny_bar_para()}</w:tc>'
        tc2 = (
            f'<w:tc><w:tcPr><w:tcW w:w="{right_w}" w:type="dxa"/>{tc_bdrs}'
            '<w:tcMar><w:top w:w="135" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="135" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tcMar>'
            f'<w:vAlign w:val="top"/></w:tcPr>{"".join(right_ps)}</w:tc>'
        )
        trs.append(f'<w:tr>{tc1}{tc_gap}{tc2}</w:tr>')

    return f'<w:tbl>{tbl_pr}<w:tblGrid><w:gridCol w:w="{left_w}"/><w:gridCol w:w="{gap_w}"/><w:gridCol w:w="{right_w}"/></w:tblGrid>{"".join(trs)}</w:tbl>{_spacer(145)}'


def _render_2x2_cards(
    cards: List[Dict[str, Any]],
    theme: ThemeSpec,
    *,
    badge_prefix: str = "",
    body_sz: int = 17,
) -> str:
    gap_w = 180
    card_w = (CONTENT_W_DXA - gap_w) // 2
    right_card_w = CONTENT_W_DXA - gap_w - card_w

    tbl_pr = _build_tbl_pr(
        '<w:tblW w:w="5000" w:type="pct"/>',
        '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>',
        '<w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/>',
    )

    def _build_card_tc(card: Dict[str, Any], w: int, c_idx: int) -> str:
        m = NUM_PREFIX_RE.match(card["title"])
        if badge_prefix:
            badge_txt = f" {badge_prefix}{c_idx + 1} "
            title_txt = card["title"]
        else:
            badge_txt = f" {int(m.group(1)):02d} " if m else f" {c_idx + 1:02d} "
            title_txt = m.group(2) if m else card["title"]

        p_head = (
            '<w:p><w:pPr><w:spacing w:before="115" w:after="70" w:line="270" w:lineRule="auto"/><w:ind w:left="110" w:right="100"/></w:pPr>'
            + _single_run(badge_txt, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=15, color="FFFFFF", bold=True, shading=theme.primary)
            + _single_run("  ", ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=18, color=theme.primary)
            + _runs_xml(title_txt, theme, force_bold=True, size_half_pt=20, color_hex=theme.primary, heading_font=True)
            + "</w:p>"
        )
        body_ps: List[str] = []
        items = card["items"]
        for bi, blk in enumerate(items):
            aft = "120" if bi == len(items) - 1 else "70"
            if blk["type"] == "bullet":
                ppr = f'<w:pPr><w:spacing w:before="0" w:after="{aft}" w:line="320" w:lineRule="auto"/><w:ind w:left="310" w:hanging="200" w:right="100"/></w:pPr>'
                b_r = _single_run("— ", ea=theme.font_ea, ascii_f=theme.font_ascii, sz=body_sz - 1, color=theme.accent, bold=True)
                t_r = _runs_xml(blk["text"], theme, size_half_pt=body_sz, color_hex=theme.text_main, auto_lead_bold=True)
                body_ps.append(f"<w:p>{ppr}{b_r}{t_r}</w:p>")
            elif blk["type"] == "ordered":
                ppr = f'<w:pPr><w:spacing w:before="0" w:after="{aft}" w:line="320" w:lineRule="auto"/><w:ind w:left="320" w:hanging="200" w:right="100"/></w:pPr>'
                n_r = _single_run(f"{blk['num']}. ", ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=body_sz, color=theme.accent, bold=True)
                t_r = _runs_xml(blk["text"], theme, size_half_pt=body_sz, color_hex=theme.text_main, auto_lead_bold=True)
                body_ps.append(f"<w:p>{ppr}{n_r}{t_r}</w:p>")
            elif blk["type"] == "quote":
                ppr = f'<w:pPr><w:pBdr><w:left w:val="single" w:sz="10" w:space="6" w:color="{theme.accent}"/></w:pBdr><w:spacing w:before="0" w:after="{aft}" w:line="310" w:lineRule="auto"/><w:ind w:left="200" w:right="100"/></w:pPr>'
                body_ps.append(f"<w:p>{ppr}{_runs_xml(blk['text'], theme, size_half_pt=body_sz, color_hex=theme.text_muted, auto_lead_bold=True)}</w:p>")
            else:
                ppr = f'<w:pPr><w:spacing w:before="0" w:after="{aft}" w:line="320" w:lineRule="auto"/><w:ind w:left="110" w:right="100"/></w:pPr>'
                body_ps.append(f"<w:p>{ppr}{_runs_xml(blk['text'], theme, size_half_pt=body_sz, color_hex=theme.text_main, auto_lead_bold=True)}</w:p>")

        bdrs = (
            f'<w:tcBorders><w:top w:val="single" w:sz="18" w:space="0" w:color="{theme.accent}"/>'
            '<w:left w:val="none"/>'
            f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{theme.line_subtle}"/><w:right w:val="none"/></w:tcBorders>'
        )
        shd = f'<w:shd w:val="clear" w:color="auto" w:fill="{theme.bg_card}"/>'
        mar = '<w:tcMar><w:top w:w="130" w:type="dxa"/><w:left w:w="145" w:type="dxa"/><w:bottom w:w="130" w:type="dxa"/><w:right w:w="140" w:type="dxa"/></w:tcMar>'
        return f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/>{bdrs}{shd}{mar}<w:vAlign w:val="top"/></w:tcPr>{p_head}{"".join(body_ps)}</w:tc>'

    gap_tc = (
        f'<w:tc><w:tcPr><w:tcW w:w="{gap_w}" w:type="dxa"/>'
        '<w:tcBorders><w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/></w:tcBorders>'
        '</w:tcPr>' + _tiny_bar_para() + '</w:tc>'
    )
    spacer_row = (
        '<w:tr><w:trPr><w:trHeight w:val="165" w:hRule="exact"/></w:trPr>'
        f'<w:tc><w:tcPr><w:tcW w:w="{card_w}" w:type="dxa"/></w:tcPr>{_tiny_bar_para()}</w:tc>'
        f'{gap_tc}'
        f'<w:tc><w:tcPr><w:tcW w:w="{right_card_w}" w:type="dxa"/></w:tcPr>{_tiny_bar_para()}</w:tc>'
        '</w:tr>'
    )

    trs: List[str] = []
    for r_start in range(0, len(cards), 2):
        if r_start > 0:
            trs.append(spacer_row)
        c1 = _build_card_tc(cards[r_start], card_w, r_start)
        c2 = _build_card_tc(cards[r_start + 1], right_card_w, r_start + 1) if r_start + 1 < len(cards) else (
            f'<w:tc><w:tcPr><w:tcW w:w="{right_card_w}" w:type="dxa"/></w:tcPr><w:p/></w:tc>'
        )
        trs.append(f'<w:tr><w:trPr><w:cantSplit/></w:trPr>{c1}{gap_tc}{c2}</w:tr>')

    return (
        f'<w:tbl>{tbl_pr}<w:tblGrid><w:gridCol w:w="{card_w}"/><w:gridCol w:w="{gap_w}"/><w:gridCol w:w="{right_card_w}"/></w:tblGrid>'
        f'{"".join(trs)}</w:tbl>{_spacer(155)}'
    )


def _render_oriental_sidebar_subsections(subs: List[Dict[str, Any]], theme: ThemeSpec) -> str:
    left_w = 1080
    gap_w = 160
    right_w = CONTENT_W_DXA - left_w - gap_w
    tbl_pr = _build_tbl_pr(
        '<w:tblW w:w="5000" w:type="pct"/>',
        (
            '<w:top w:val="none"/><w:left w:val="none"/>'
            f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{theme.line_subtle}"/>'
            '<w:right w:val="none"/>'
            f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{theme.line_subtle}"/>'
            '<w:insideV w:val="none"/>'
        ),
        '<w:top w:w="130" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="130" w:type="dxa"/><w:right w:w="0" w:type="dxa"/>',
    )

    trs: List[str] = []
    for idx, sub in enumerate(subs):
        m = NUM_PREFIX_RE.match(sub["title"])
        num_str = f"{int(m.group(1)):02d}" if m else f"{idx + 1:02d}"
        title_str = m.group(2) if m else sub["title"]

        p_num = (
            '<w:p><w:pPr><w:spacing w:before="15" w:after="0"/></w:pPr>'
            f'{_single_run(num_str, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=44, color=theme.watermark, bold=True, tracking=-12)}</w:p>'
        )

        right_ps: List[str] = [
            f'<w:p><w:pPr><w:pStyle w:val="Heading2"/><w:pBdr><w:left w:val="single" w:sz="16" w:space="10" w:color="{theme.accent}"/></w:pBdr>'
            f'<w:shd w:val="clear" w:color="auto" w:fill="{theme.bg_card}"/>'
            f'<w:spacing w:before="15" w:after="85"/><w:ind w:left="110"/></w:pPr>'
            f'{_runs_xml(title_str, theme, force_bold=True, size_half_pt=21, color_hex=theme.primary, heading_font=True)}</w:p>'
        ]
        items = sub["items"]
        for bi, blk in enumerate(items):
            aft = "20" if bi == len(items) - 1 else "85"
            if blk["type"] == "bullet":
                ppr = f'<w:pPr><w:spacing w:before="0" w:after="{aft}" w:line="375" w:lineRule="auto"/><w:ind w:left="280" w:hanging="210"/></w:pPr>'
                b_r = _single_run("●  ", ea=theme.font_ea, ascii_f=theme.font_ascii, sz=15, color=theme.accent, bold=True)
                t_r = _runs_xml(blk["text"], theme, size_half_pt=19, color_hex=theme.text_main, auto_lead_bold=True)
                right_ps.append(f"<w:p>{ppr}{b_r}{t_r}</w:p>")
            elif blk["type"] == "ordered":
                ppr = f'<w:pPr><w:spacing w:before="0" w:after="{aft}" w:line="375" w:lineRule="auto"/><w:ind w:left="300" w:hanging="220"/></w:pPr>'
                n_r = _single_run(f"{blk['num']}. ", ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=18, color=theme.accent, bold=True)
                t_r = _runs_xml(blk["text"], theme, size_half_pt=19, color_hex=theme.text_main, auto_lead_bold=True)
                right_ps.append(f"<w:p>{ppr}{n_r}{t_r}</w:p>")
            elif blk["type"] == "quote":
                ppr = f'<w:pPr><w:pBdr><w:left w:val="single" w:sz="12" w:space="8" w:color="{theme.accent}"/></w:pBdr><w:spacing w:before="0" w:after="{aft}" w:line="355" w:lineRule="auto"/><w:ind w:left="140"/></w:pPr>'
                right_ps.append(f"<w:p>{ppr}{_runs_xml(blk['text'], theme, size_half_pt=18, color_hex=theme.text_muted, auto_lead_bold=True)}</w:p>")
            else:
                ppr = f'<w:pPr><w:spacing w:before="0" w:after="{aft}" w:line="375" w:lineRule="auto"/></w:pPr>'
                right_ps.append(f"<w:p>{ppr}{_runs_xml(blk['text'], theme, size_half_pt=19, color_hex=theme.text_main)}</w:p>")

        top_bdr = '<w:top w:val="none"/>' if idx == 0 else f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{theme.line_subtle}"/>'
        bot_bdr = f'<w:bottom w:val="single" w:sz="{"6" if idx == len(subs) - 1 else "4"}" w:space="0" w:color="{theme.line_subtle}"/>'
        tc_bdrs = f'<w:tcBorders>{top_bdr}<w:left w:val="none"/>{bot_bdr}<w:right w:val="none"/></w:tcBorders>'

        tc1 = f'<w:tc><w:tcPr><w:tcW w:w="{left_w}" w:type="dxa"/>{tc_bdrs}<w:vAlign w:val="top"/></w:tcPr>{p_num}</w:tc>'
        tc_g = f'<w:tc><w:tcPr><w:tcW w:w="{gap_w}" w:type="dxa"/>{tc_bdrs}</w:tcPr>{_tiny_bar_para()}</w:tc>'
        tc2 = f'<w:tc><w:tcPr><w:tcW w:w="{right_w}" w:type="dxa"/>{tc_bdrs}<w:vAlign w:val="top"/></w:tcPr>{"".join(right_ps)}</w:tc>'
        trs.append(f'<w:tr>{tc1}{tc_g}{tc2}</w:tr>')

    return f'<w:tbl>{tbl_pr}<w:tblGrid><w:gridCol w:w="{left_w}"/><w:gridCol w:w="{gap_w}"/><w:gridCol w:w="{right_w}"/></w:tblGrid>{"".join(trs)}</w:tbl>{_spacer(150)}'


def _status_badge_and_ticks(cell_txt: str) -> Optional[Tuple[str, str, int]]:
    """Classify status text safely: negative/blocked/pending tokens beat positive tokens."""
    t = cell_txt.strip()
    if not t or _display_width(t) > 28:
        return None
    if any(k in t for k in ("未完成", "未达", "未通过", "未启动", "阻塞", "延期", "取消", "风险", "缺", "待开发", "待授权", "待验收", "待确定")):
        return ("FEF3C7", "92400E", 2)
    if any(k in t for k in ("策划完成", "待补拍")):
        return ("FEF3C7", "92400E", 3)
    if any(k in t for k in ("进行中", "部分待测", "待发表", "试点", "部分")):
        return ("EFF6FF", "1E40AF", 4)
    if any(k in t for k in ("已交付", "已发布", "已上线", "已完成", "已通过", "已达成")):
        return ("ECFDF5", "065F46", 5)
    return None


def _render_wide_table_grouped(headers: List[str], rows: List[List[str]], theme: ThemeSpec) -> str:
    """Fallback for ultra-wide tables (>8 cols): clean Field:Value cards preserving every row & cell."""
    left_w = 2400
    right_w = CONTENT_W_DXA - left_w
    tbl_pr = _build_tbl_pr(
        '<w:tblW w:w="5000" w:type="pct"/>',
        (
            f'<w:top w:val="single" w:sz="12" w:space="0" w:color="{theme.line_strong}"/>'
            '<w:left w:val="none"/>'
            f'<w:bottom w:val="single" w:sz="10" w:space="0" w:color="{theme.line_strong}"/>'
            '<w:right w:val="none"/>'
            f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{theme.line_subtle}"/>'
            '<w:insideV w:val="none"/>'
        ),
        '<w:top w:w="95" w:type="dxa"/><w:left w:w="100" w:type="dxa"/><w:bottom w:w="95" w:type="dxa"/><w:right w:w="100" w:type="dxa"/>',
    )
    trs: List[str] = []
    if not rows:
        hdr_ps = [
            '<w:p><w:pPr><w:spacing w:before="10" w:after="20" w:line="270" w:lineRule="auto"/></w:pPr>'
            + _single_run(f"列 {ci + 1}：", ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=16, color=theme.text_muted, bold=True)
            + _runs_xml(h_lbl, theme, size_half_pt=16, color_hex=theme.text_main)
            + "</w:p>"
            for ci, h_lbl in enumerate(headers)
        ] or [_tiny_bar_para()]
        tc1 = (
            f'<w:tc><w:tcPr><w:tcW w:w="{left_w}" w:type="dxa"/><w:vAlign w:val="top"/></w:tcPr>'
            '<w:p><w:pPr><w:spacing w:before="15" w:after="15"/></w:pPr>'
            f'{_single_run("表头字段", ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=17, color=theme.primary, bold=True)}</w:p></w:tc>'
        )
        tc2 = f'<w:tc><w:tcPr><w:tcW w:w="{right_w}" w:type="dxa"/><w:vAlign w:val="top"/></w:tcPr>{"".join(hdr_ps)}</w:tc>'
        trs.append(f'<w:tr><w:trPr><w:cantSplit/></w:trPr>{tc1}{tc2}</w:tr>')
    for r_idx, row in enumerate(rows):
        title_cell = f"记录 {r_idx + 1}"
        if row and row[0].strip():
            title_cell = row[0].strip()
        start_ci = 1 if (row and row[0].strip() == title_cell and len(headers) > 1) else 0
        p_rec_parts: List[str] = []
        if start_ci == 1 and headers and headers[0].strip():
            p_rec_parts.append(
                '<w:p><w:pPr><w:spacing w:before="10" w:after="10" w:line="240" w:lineRule="auto"/></w:pPr>'
                f'{_single_run(headers[0].strip(), ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=14, color=theme.text_light, bold=True)}</w:p>'
            )
        p_rec_parts.append(
            '<w:p><w:pPr><w:spacing w:before="15" w:after="15" w:line="280" w:lineRule="auto"/></w:pPr>'
            f'{_runs_xml(title_cell, theme, force_bold=True, size_half_pt=17, color_hex=theme.primary, heading_font=True)}</w:p>'
        )
        p_rec = "".join(p_rec_parts)
        kv_ps: List[str] = []
        for ci in range(start_ci, max(len(headers), len(row))):
            h_lbl = headers[ci] if ci < len(headers) else f"列 {ci + 1}"
            val = row[ci] if ci < len(row) else ""
            kv_ps.append(
                '<w:p><w:pPr><w:spacing w:before="10" w:after="25" w:line="270" w:lineRule="auto"/></w:pPr>'
                + _single_run(f"{h_lbl}：", ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=16, color=theme.text_muted, bold=True)
                + _runs_xml(val, theme, size_half_pt=16, color_hex=theme.text_main)
                + "</w:p>"
            )
        if not kv_ps:
            kv_ps.append(_tiny_bar_para())
        row_fill = theme.bg_zebra if r_idx % 2 == 1 else ""
        shd_xml = f'<w:shd w:val="clear" w:color="auto" w:fill="{row_fill}"/>' if row_fill else ""
        tc1 = f'<w:tc><w:tcPr><w:tcW w:w="{left_w}" w:type="dxa"/>{shd_xml}<w:vAlign w:val="top"/></w:tcPr>{p_rec}</w:tc>'
        tc2 = f'<w:tc><w:tcPr><w:tcW w:w="{right_w}" w:type="dxa"/>{shd_xml}<w:vAlign w:val="top"/></w:tcPr>{"".join(kv_ps)}</w:tc>'
        trs.append(f'<w:tr><w:trPr><w:cantSplit/></w:trPr>{tc1}{tc2}</w:tr>')
    return f'<w:tbl>{tbl_pr}<w:tblGrid><w:gridCol w:w="{left_w}"/><w:gridCol w:w="{right_w}"/></w:tblGrid>{"".join(trs)}</w:tbl>{_spacer(155)}'


def _compute_smart_col_widths(headers: List[str], rows: List[List[str]], total_w: int) -> List[int]:
    ncols = max([len(headers)] + [len(r) for r in rows] + [1])
    max_w = [4] * ncols
    for r in [headers] + rows:
        for ci in range(ncols):
            txt = r[ci] if ci < len(r) else ""
            max_w[ci] = max(max_w[ci], min(_display_width(txt), 54))
    weights = [max(7.0, float(w) ** 0.96) for w in max_w]
    return _allocate_positive_widths(weights, total_w, min_w=780)


def _render_modern_table(headers: List[str], rows: List[List[str]], theme: ThemeSpec) -> str:
    ncols = max([len(headers)] + [len(r) for r in rows] + [1])
    if ncols > 8:
        return _render_wide_table_grouped(headers, rows, theme)

    widths = _compute_smart_col_widths(headers, rows, CONTENT_W_DXA)
    pcts = _allocate_positive_widths([float(w) for w in widths], 5000, min_w=380)
    grid_xml = "".join(f'<w:gridCol w:w="{w}"/>' for w in widths)

    tbl_pr = _build_tbl_pr(
        '<w:tblW w:w="5000" w:type="pct"/>',
        (
            f'<w:top w:val="single" w:sz="14" w:space="0" w:color="{theme.line_strong}"/>'
            '<w:left w:val="none"/>'
            f'<w:bottom w:val="single" w:sz="12" w:space="0" w:color="{theme.line_strong}"/>'
            '<w:right w:val="none"/>'
            f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{theme.line_subtle}"/>'
            '<w:insideV w:val="none"/>'
        ),
        '<w:top w:w="120" w:type="dxa"/><w:left w:w="110" w:type="dxa"/><w:bottom w:w="120" w:type="dxa"/><w:right w:w="110" w:type="dxa"/>',
    )

    all_rows = [headers] + rows
    last_idx = len(all_rows) - 1
    tr_xmls: List[str] = []

    for r_idx, row in enumerate(all_rows):
        is_hdr = r_idx == 0
        is_last = r_idx == last_idx
        tr_pr = '<w:trPr><w:cantSplit/><w:tblHeader/></w:trPr>' if is_hdr else '<w:trPr><w:cantSplit/></w:trPr>'
        row_fill = theme.bg_th if is_hdr else (theme.bg_zebra if r_idx % 2 == 0 else "")

        cells: List[str] = []
        for c_idx in range(ncols):
            cell_txt = row[c_idx] if c_idx < len(row) else ""
            if is_hdr:
                bdrs = [
                    f'<w:top w:val="single" w:sz="14" w:space="0" w:color="{theme.line_strong}"/>',
                    '<w:left w:val="none"/>',
                    f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{theme.line_strong}"/>',
                    '<w:right w:val="none"/>',
                ]
            elif is_last:
                bdrs = [
                    f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{theme.line_subtle}"/>',
                    '<w:left w:val="none"/>',
                    f'<w:bottom w:val="single" w:sz="12" w:space="0" w:color="{theme.line_strong}"/>',
                    '<w:right w:val="none"/>',
                ]
            else:
                bdrs = [
                    f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{theme.line_subtle}"/>',
                    '<w:left w:val="none"/>',
                    f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{theme.line_subtle}"/>',
                    '<w:right w:val="none"/>',
                ]

            shd_xml = f'<w:shd w:val="clear" w:color="auto" w:fill="{row_fill}"/>' if row_fill else ""
            tc_pr = (
                f'<w:tcPr><w:tcW w:w="{pcts[c_idx]}" w:type="pct"/>'
                f'<w:tcBorders>{"".join(bdrs)}</w:tcBorders>{shd_xml}<w:vAlign w:val="center"/></w:tcPr>'
            )
            if is_hdr:
                p_inner = (
                    '<w:p><w:pPr><w:spacing w:before="20" w:after="20" w:line="280" w:lineRule="auto"/></w:pPr>'
                    f'{_runs_xml(cell_txt, theme, force_bold=True, size_half_pt=17, color_hex=theme.primary, heading_font=True)}</w:p>'
                )
            elif c_idx == ncols - 1 and _status_badge_and_ticks(cell_txt) is not None:
                s_bg, s_fg, filled = _status_badge_and_ticks(cell_txt)  # type: ignore[misc]
                dots = "●" * filled + "○" * (5 - filled)
                r_pill = _single_run(f" {cell_txt} ", ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=15, color=s_fg, bold=True, shading=s_bg)
                r_tick = _single_run(dots, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=13, color=s_fg, tracking=14)
                p_inner = (
                    f'<w:p><w:pPr><w:spacing w:before="15" w:after="24" w:line="260" w:lineRule="auto"/></w:pPr>{r_pill}</w:p>'
                    f'<w:p><w:pPr><w:spacing w:before="0" w:after="15" w:line="220" w:lineRule="auto"/></w:pPr>{r_tick}</w:p>'
                )
            else:
                is_first = c_idx == 0
                p_inner = (
                    '<w:p><w:pPr><w:spacing w:before="20" w:after="20" w:line="295" w:lineRule="auto"/></w:pPr>'
                    f'{_runs_xml(cell_txt, theme, force_bold=is_first, size_half_pt=16, color_hex=theme.primary if is_first else theme.text_main, heading_font=is_first)}</w:p>'
                )
            cells.append(f"<w:tc>{tc_pr}{p_inner}</w:tc>")
        tr_xmls.append(f"<w:tr>{tr_pr}{''.join(cells)}</w:tr>")

    return f'<w:tbl>{tbl_pr}<w:tblGrid>{grid_xml}</w:tblGrid>{"".join(tr_xmls)}</w:tbl>{_spacer(155)}'


def _render_reflection_and_plan_split(quote_txt: str, ordered_items: List[Dict[str, Any]], theme: ThemeSpec) -> str:
    left_w = 3550
    gap_w = 240
    right_w = CONTENT_W_DXA - left_w - gap_w
    tbl_pr = _build_tbl_pr(
        '<w:tblW w:w="5000" w:type="pct"/>',
        '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>',
        '<w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/>',
    )

    bar_w = 50
    buf_w = 155
    ltxt_w = left_w - bar_w - buf_w
    tc_bar = f'<w:tc><w:tcPr><w:tcW w:w="{bar_w}" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="{theme.accent}"/></w:tcPr>{_tiny_bar_para()}</w:tc>'
    tc_buf = f'<w:tc><w:tcPr><w:tcW w:w="{buf_w}" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="{theme.bg_card}"/></w:tcPr>{_tiny_bar_para()}</w:tc>'
    p_ql = (
        '<w:p><w:pPr><w:spacing w:before="115" w:after="50"/><w:ind w:right="130"/></w:pPr>'
        f'{_single_run("KEY BLOCKER · 核心反思", ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=14, color=theme.accent, bold=True, tracking=28)}</w:p>'
    )
    p_qb = (
        '<w:p><w:pPr><w:spacing w:before="0" w:after="115" w:line="340" w:lineRule="auto"/><w:ind w:right="130"/></w:pPr>'
        f'{_runs_xml(quote_txt, theme, size_half_pt=18, color_hex=theme.text_main, auto_lead_bold=True)}</w:p>'
    )
    tc_ltxt = (
        f'<w:tc><w:tcPr><w:tcW w:w="{ltxt_w}" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="{theme.bg_card}"/>'
        '<w:tcMar><w:top w:w="130" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="130" w:type="dxa"/><w:right w:w="130" w:type="dxa"/></w:tcMar>'
        f'<w:vAlign w:val="top"/></w:tcPr>{p_ql}{p_qb}</w:tc>'
    )
    tc_gap = f'<w:tc><w:tcPr><w:tcW w:w="{gap_w}" w:type="dxa"/></w:tcPr>{_tiny_bar_para()}</w:tc>'

    plan_ps: List[str] = [
        '<w:p><w:pPr><w:spacing w:before="110" w:after="75"/></w:pPr>'
        f'{_single_run("NEXT-STAGE ROADMAP · 下阶段优先级行动", ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=14, color=theme.primary, bold=True, tracking=28)}</w:p>'
    ]
    for oi, item in enumerate(ordered_items):
        aft = "110" if oi == len(ordered_items) - 1 else "80"
        bdr = f'<w:pBdr><w:bottom w:val="single" w:sz="4" w:space="6" w:color="{theme.line_subtle}"/></w:pBdr>' if oi < len(ordered_items) - 1 else ""
        ppr = f'<w:pPr>{bdr}<w:spacing w:before="0" w:after="{aft}" w:line="330" w:lineRule="auto"/></w:pPr>'
        num_disp = item["num"].zfill(2) if len(str(item["num"])) == 1 else str(item["num"])
        badge = _single_run(f" {num_disp} ", ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=15, color="FFFFFF", bold=True, shading=theme.primary)
        sp = _single_run("  ", ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=18, color=theme.primary)
        txt = _runs_xml(item["text"], theme, size_half_pt=18, color_hex=theme.text_main, auto_lead_bold=True)
        plan_ps.append(f"<w:p>{ppr}{badge}{sp}{txt}</w:p>")

    tc2_bdr = (
        f'<w:tcBorders><w:top w:val="single" w:sz="16" w:space="0" w:color="{theme.primary}"/>'
        f'<w:left w:val="none"/><w:bottom w:val="single" w:sz="6" w:space="0" w:color="{theme.line_subtle}"/><w:right w:val="none"/></w:tcBorders>'
    )
    tc2 = (
        f'<w:tc><w:tcPr><w:tcW w:w="{right_w}" w:type="dxa"/>{tc2_bdr}'
        '<w:tcMar><w:top w:w="120" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="120" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tcMar>'
        f'<w:vAlign w:val="top"/></w:tcPr>{"".join(plan_ps)}</w:tc>'
    )

    return (
        f'<w:tbl>{tbl_pr}<w:tblGrid><w:gridCol w:w="{bar_w}"/><w:gridCol w:w="{buf_w}"/><w:gridCol w:w="{ltxt_w}"/><w:gridCol w:w="{gap_w}"/><w:gridCol w:w="{right_w}"/></w:tblGrid>'
        f'<w:tr><w:trPr><w:cantSplit/></w:trPr>{tc_bar}{tc_buf}{tc_ltxt}{tc_gap}{tc2}</w:tr></w:tbl>{_spacer(145)}'
    )


def _render_fact_appendix(fact_index: List[Tuple[str, List[str]]], theme: ThemeSpec) -> List[str]:
    if not fact_index:
        return []
    out: List[str] = []
    out.append(
        f'<w:p><w:pPr><w:keepNext/><w:pBdr><w:top w:val="single" w:sz="6" w:space="10" w:color="{theme.line_subtle}"/></w:pBdr>'
        f'<w:spacing w:before="190" w:after="60"/></w:pPr>'
        f'{_single_run("事实依据索引 · FACT TRACEABILITY", ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=15, color=theme.text_muted, bold=True, tracking=26)}</w:p>'
    )
    for sec, ids in fact_index:
        formatted_ids = " · ".join(f"[{fid}]" for fid in ids)
        line_txt = f"{sec}：{formatted_ids}"
        out.append(
            '<w:p><w:pPr><w:spacing w:before="0" w:after="36" w:line="250" w:lineRule="auto"/></w:pPr>'
            f'{_single_run(line_txt, ea=theme.font_ea, ascii_f=theme.font_ascii, sz=15, color=theme.text_light)}</w:p>'
        )
    return out


def _build_header_xml(title: str, period: str, theme: ThemeSpec) -> str:
    left_w = int(CONTENT_W_DXA * 0.68)
    right_w = CONTENT_W_DXA - left_w
    tbl_pr = _build_tbl_pr(
        '<w:tblW w:w="5000" w:type="pct"/>',
        (
            '<w:top w:val="none"/><w:left w:val="none"/>'
            f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{theme.line_subtle}"/>'
            '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        ),
        '<w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="50" w:type="dxa"/><w:right w:w="0" w:type="dxa"/>',
    )
    p_l = (
        '<w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="left"/></w:pPr>'
        f'{_single_run(title, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=15, color=theme.text_light)}</w:p>'
    )
    p_r = (
        '<w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="right"/></w:pPr>'
        f'{_single_run(period or theme.footer_brand, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=15, color=theme.text_light)}</w:p>'
    )
    tc_bdr = f'<w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="{theme.line_subtle}"/></w:tcBorders>'
    row = f'<w:tr><w:tc><w:tcPr><w:tcW w:w="{left_w}" w:type="dxa"/>{tc_bdr}</w:tcPr>{p_l}</w:tc><w:tc><w:tcPr><w:tcW w:w="{right_w}" w:type="dxa"/>{tc_bdr}</w:tcPr>{p_r}</w:tc></w:tr>'
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f'<w:tbl>{tbl_pr}<w:tblGrid><w:gridCol w:w="{left_w}"/><w:gridCol w:w="{right_w}"/></w:tblGrid>{row}</w:tbl>'
        "</w:hdr>"
    )


def _field_runs(instr: str, fallback: str, theme: ThemeSpec) -> str:
    rpr = (
        f'<w:rPr><w:rFonts w:ascii="{theme.font_head_ascii}" w:eastAsia="{theme.font_head_ea}" w:hAnsi="{theme.font_head_ascii}"/>'
        f'<w:color w:val="{theme.text_light}"/><w:sz w:val="15"/><w:szCs w:val="15"/></w:rPr>'
    )
    return (
        f'<w:r>{rpr}<w:fldChar w:fldCharType="begin"/></w:r>'
        f'<w:r>{rpr}<w:instrText xml:space="preserve"> {instr} </w:instrText></w:r>'
        f'<w:r>{rpr}<w:fldChar w:fldCharType="separate"/></w:r>'
        f'<w:r>{rpr}<w:t>{_esc_xml(fallback)}</w:t></w:r>'
        f'<w:r>{rpr}<w:fldChar w:fldCharType="end"/></w:r>'
    )


def _build_footer_xml(theme: ThemeSpec) -> str:
    left_w = int(CONTENT_W_DXA * 0.65)
    right_w = CONTENT_W_DXA - left_w
    tbl_pr = _build_tbl_pr(
        '<w:tblW w:w="5000" w:type="pct"/>',
        (
            f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{theme.line_subtle}"/>'
            '<w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        ),
        '<w:top w:w="55" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/>',
    )
    p_l = (
        '<w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="left"/></w:pPr>'
        f'{_single_run(theme.footer_brand, ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=15, color=theme.text_light)}</w:p>'
    )
    p_r = (
        '<w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="right"/></w:pPr>'
        + _single_run("第 ", ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=15, color=theme.text_light)
        + _field_runs("PAGE", "1", theme)
        + _single_run(" 页 / 共 ", ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=15, color=theme.text_light)
        + _field_runs("NUMPAGES", "2", theme)
        + _single_run(" 页", ea=theme.font_head_ea, ascii_f=theme.font_head_ascii, sz=15, color=theme.text_light)
        + "</w:p>"
    )
    tc_bdr = f'<w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="{theme.line_subtle}"/></w:tcBorders>'
    row = f'<w:tr><w:tc><w:tcPr><w:tcW w:w="{left_w}" w:type="dxa"/>{tc_bdr}</w:tcPr>{p_l}</w:tc><w:tc><w:tcPr><w:tcW w:w="{right_w}" w:type="dxa"/>{tc_bdr}</w:tcPr>{p_r}</w:tc></w:tr>'
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f'<w:tbl>{tbl_pr}<w:tblGrid><w:gridCol w:w="{left_w}"/><w:gridCol w:w="{right_w}"/></w:tblGrid>{row}</w:tbl>'
        "</w:ftr>"
    )


def _render_subsection_group(subs: List[Dict[str, Any]], theme: ThemeSpec) -> List[str]:
    """Render a contiguous group of grid-eligible H3 subsections."""
    if not subs:
        return []
    if len(subs) == 1:
        out = [_render_subsection_heading(subs[0]["title"], theme)]
        for it in subs[0]["items"]:
            out.extend(_render_inline_flow_block(it, theme))
        return out
    if theme.archetype == "swiss_monograph":
        return [_render_swiss_split_subsections(subs, theme)]
    if theme.archetype == "consulting_flagship":
        return [_render_2x2_cards(subs, theme, body_sz=17)]
    return [_render_oriental_sidebar_subsections(subs, theme)]


def _render_section_children_in_order(sec_children: List[Dict[str, Any]], theme: ThemeSpec) -> List[str]:
    """
    Preserve exact source order for every block inside a section:
    - Special pair: strictly [1 quote, 1+ ordered] renders split reflection+roadmap or 2x2 action cards.
    - Contiguous runs of >=2 prose/list H3 subsections render via theme grid; single H3 or
      table/code_block-bearing H3 render inline in exact place.
    - Every non-H3 block (paragraph, bullet, ordered, quote, table, code_block, kpi) renders in place.
    """
    if (
        len(sec_children) >= 2
        and sec_children[0]["type"] == "quote"
        and all(b["type"] == "ordered" for b in sec_children[1:])
    ):
        q_txt = sec_children[0]["text"]
        ords = sec_children[1:]
        if theme.archetype == "swiss_monograph":
            return [_render_reflection_and_plan_split(q_txt, ords, theme)]
        lbl = "KEY BLOCKER · 阶段短板复盘" if theme.archetype == "consulting_flagship" else "REFLECTION · 阶段短板与复盘"
        out = [_buffered_callout(lbl, q_txt, theme), _spacer(140)]
        formatted_cards: List[Dict[str, Any]] = []
        for o in ords:
            m = re.match(r"^\*\*(.+?)\*\*[：:]\s*(.+)$", o["text"])
            if m:
                formatted_cards.append({"title": m.group(1), "items": [{"type": "paragraph", "text": m.group(2)}]})
            else:
                formatted_cards.append({"title": "行动项", "items": [{"type": "paragraph", "text": o["text"]}]})
        bp = "P" if theme.archetype == "consulting_flagship" else "STEP 0"
        out.append(_render_2x2_cards(formatted_cards, theme, badge_prefix=bp, body_sz=17))
        return out

    out: List[str] = []
    prose_sub_buf: List[Dict[str, Any]] = []

    def _flush_subs() -> None:
        nonlocal prose_sub_buf
        if prose_sub_buf:
            out.extend(_render_subsection_group(prose_sub_buf, theme))
            prose_sub_buf = []

    ci = 0
    while ci < len(sec_children):
        ch = sec_children[ci]
        if ch["type"] == "heading" and ch["level"] >= 3:
            sub_title = ch["text"]
            ci += 1
            sub_items: List[Dict[str, Any]] = []
            while ci < len(sec_children) and sec_children[ci]["type"] != "heading":
                sub_items.append(sec_children[ci])
                ci += 1
            has_heavy = any(it["type"] in ("table", "code_block", "kpi") for it in sub_items)
            if has_heavy:
                _flush_subs()
                out.append(_render_subsection_heading(sub_title, theme))
                for it in sub_items:
                    out.extend(_render_inline_flow_block(it, theme))
            else:
                prose_sub_buf.append({"title": sub_title, "items": sub_items})
        else:
            _flush_subs()
            out.extend(_render_inline_flow_block(ch, theme))
            ci += 1

    _flush_subs()
    return out


def render_editorial_docx_from_parsed(doc: Dict[str, Any], theme_id: str = "swiss_monograph") -> bytes:
    if theme_id not in THEMES:
        raise ValueError(f"Unknown Word editorial theme '{theme_id}'; allowed: {sorted(THEMES.keys())}")
    theme = THEMES[theme_id]
    meta = dict(doc.get("meta") or {})
    blocks = list(doc.get("blocks") or [])
    fact_index = list(doc.get("fact_index") or [])

    title = meta.get("title") or "年度工作总结"
    period = meta.get("period") or ""

    idx = 0
    if idx < len(blocks) and blocks[idx]["type"] == "heading" and blocks[idx]["level"] == 1:
        if blocks[idx]["text"].strip() == title.strip():
            idx += 1

    lead_paras: List[str] = []
    while idx < len(blocks) and blocks[idx]["type"] == "paragraph":
        lead_paras.append(blocks[idx]["text"])
        idx += 1

    body_xml: List[str] = _render_masthead(meta, lead_paras, theme)
    sec_counter = 0

    while idx < len(blocks):
        blk = blocks[idx]
        if blk["type"] == "heading" and blk["level"] <= 2:
            sec_counter += 1
            body_xml.extend(_render_section_header(sec_counter, blk["text"], theme))
            idx += 1
            sec_children: List[Dict[str, Any]] = []
            while idx < len(blocks) and not (blocks[idx]["type"] == "heading" and blocks[idx]["level"] <= 2):
                sec_children.append(blocks[idx])
                idx += 1
            body_xml.extend(_render_section_children_in_order(sec_children, theme))
        else:
            body_xml.extend(_render_inline_flow_block(blk, theme))
            idx += 1

    body_xml.extend(_render_fact_appendix(fact_index, theme))

    if not body_xml:
        body_xml.append("<w:p><w:r><w:t></w:t></w:r></w:p>")
    # Ensure body ends cleanly on a paragraph before sectPr
    if not body_xml[-1].endswith("</w:p>"):
        body_xml.append(_spacer(20))

    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f"<w:body>{''.join(body_xml)}"
        "<w:sectPr>"
        '<w:headerReference w:type="default" r:id="rId4"/>'
        '<w:footerReference w:type="default" r:id="rId5"/>'
        f'<w:pgSz w:w="{PAGE_W_DXA}" w:h="{PAGE_H_DXA}"/>'
        f'<w:pgMar w:top="{MARGIN_TB_DXA}" w:right="{MARGIN_LR_DXA}" w:bottom="{MARGIN_TB_DXA}" w:left="{MARGIN_LR_DXA}" w:header="720" w:footer="720" w:gutter="0"/>'
        "<w:titlePg/>"
        "</w:sectPr>"
        "</w:body></w:document>"
    )

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:docDefaults><w:rPrDefault><w:rPr>'
        f'<w:rFonts w:ascii="{theme.font_ascii}" w:eastAsia="{theme.font_ea}" w:hAnsi="{theme.font_ascii}"/>'
        f'<w:color w:val="{theme.text_main}"/><w:sz w:val="19"/><w:szCs w:val="19"/>'
        '<w:lang w:val="en-US" w:eastAsia="zh-CN"/>'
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
        '<w:evenAndOddHeaders w:val="0"/>'
        '<w:characterSpacingControl w:val="doNotCompress"/>'
        '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>'
        "</w:settings>"
    )

    alt_map = {
        "PingFang SC": "微软雅黑",
        "Songti SC": "宋体",
        "Georgia": "Times New Roman",
        "Menlo": "Consolas",
    }
    font_names = list(dict.fromkeys([
        theme.font_ea, theme.font_ascii, theme.font_head_ea, theme.font_head_ascii,
        theme.font_mono, "微软雅黑", "宋体", "Consolas",
    ]))
    font_entries_list: List[str] = []
    for fn in font_names:
        alt = alt_map.get(fn)
        alt_xml = f'<w:altName w:val="{_esc_xml(alt)}"/>' if alt else ""
        font_entries_list.append(
            f'<w:font w:name="{_esc_xml(fn)}">{alt_xml}<w:charset w:val="86"/><w:family w:val="auto"/><w:pitch w:val="variable"/></w:font>'
        )
    font_table_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{"".join(font_entries_list)}</w:fonts>'
    )

    app_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
        "<Application>wanglaosi-yearend-writer</Application>"
        "<DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop><LinksUpToDate>false</LinksUpToDate>"
        "<SharedDoc>false</SharedDoc><HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0000</AppVersion>"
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
        '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>'
        '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-package.extended-properties+xml"/>'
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
        '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>'
        '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>'
        "</Relationships>"
    )

    core_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" '
        'xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        f"<dc:title>{_esc_xml(title)}</dc:title>"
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
        _zip_writestr_det(zf, "word/header1.xml", _build_header_xml(title, period, theme).encode("utf-8"))
        _zip_writestr_det(zf, "word/footer1.xml", _build_footer_xml(theme).encode("utf-8"))
        _zip_writestr_det(zf, "word/_rels/document.xml.rels", doc_rels_xml.encode("utf-8"))
    return buf.getvalue()
