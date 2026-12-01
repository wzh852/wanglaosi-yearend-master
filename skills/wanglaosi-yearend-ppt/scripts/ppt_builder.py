#!/usr/bin/env python3
"""
Pure-Python, zero-dependency, AGPL-3.0-licensed presentation builder for wanglaosi-yearend-ppt.

Built-in flagship visual themes (`dashi_research_light`, `dashi_atlas_dark`, `dashi_cobalt_magazine`)
incorporate and adapt color systems and visual styling concepts from `chuspeeism/dashi-ppt-skill`
(`theme07`, `theme06`, `theme09`, licensed under GNU AGPL-3.0: https://github.com/chuspeeism/dashi-ppt-skill),
adapted on 2026-11-29 into native ECMA-376 OOXML + HTML rendering on top of 8 theme-agnostic
golden-zone centering layout rules and 12 controlled composition archetypes.

Generates:
1. Native editable ECMA-376 .pptx (strictly compliant with Microsoft PowerPoint — zero repair warnings:
   full slideMaster txStyles, slideLayout clrMapOvr, notesMaster notesStyle + placeholders,
   notesSlide sldImg/body + clrMapOvr, presentation defaultTextStyle, viewProps, docProps/app.xml,
   editable text boxes, rich lead-in typography, three-line tables, native charts + xlsx styles).
2. Self-contained single-file HTML presenter preview matching all 12 controlled layouts
   (keyboard arrows, ESC overview grid, and 'P' presenter view with timer + speaker notes).
3. Deterministic CJK overflow / layout QA and strict OOXML package XML/rels verification.
"""

from __future__ import annotations

import html
import io
import json
import math
import re
import secrets
import zipfile
import xml.etree.ElementTree as ET
from typing import Any, Dict, List, Optional, Tuple
from xml.sax.saxutils import escape as xml_escape

SLIDE_W = 12192000  # 13.333 in (16:9 widescreen)
SLIDE_H = 6858000   # 7.5 in
FIXED_ZIP_DT = (2026, 1, 1, 0, 0, 0)

FONT_LATIN = "PingFang SC"
FONT_EA = "微软雅黑"

FLAGSHIP_THEMES: Tuple[str, ...] = (
    "dashi_research_light",
    "dashi_atlas_dark",
    "dashi_cobalt_magazine",
)
CLASSIC_THEMES: Tuple[str, ...] = (
    "workplace_clean",
    "gov_formal",
    "executive_dark",
)
DEFAULT_COMPAT_THEME = "dashi_research_light"


def pick_random_flagship_theme() -> str:
    """Pick one flagship PPT theme uniformly at random using stdlib secrets."""
    return secrets.choice(FLAGSHIP_THEMES)

def _wcag_luminance(hex_color: str) -> float:
    """Compute W3C WCAG 2.2 relative luminance (0.0 .. 1.0)."""
    h = str(hex_color or "").strip().lstrip("#")
    if len(h) != 6:
        return 0.0
    try:
        vals = [int(h[i:i + 2], 16) / 255.0 for i in (0, 2, 4)]
    except ValueError:
        return 0.0
    lin = [c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4 for c in vals]
    return 0.2126 * lin[0] + 0.7152 * lin[1] + 0.0722 * lin[2]


def _wcag_contrast_ratio(hex_a: str, hex_b: str) -> float:
    """Compute W3C WCAG 2.2 contrast ratio between two hex colors (1.0 .. 21.0)."""
    la = _wcag_luminance(hex_a)
    lb = _wcag_luminance(hex_b)
    hi, lo = (la, lb) if la >= lb else (lb, la)
    return (hi + 0.05) / (lo + 0.05)


def _contrast_on(hex_color: str, dark_hex: str = "0E110B", light_hex: str = "FFFFFF") -> str:
    """Choose dark_hex or light_hex maximizing W3C WCAG 2.2 contrast ratio on hex_color."""
    return dark_hex if _wcag_contrast_ratio(hex_color, dark_hex) >= _wcag_contrast_ratio(hex_color, light_hex) else light_hex


def _readable_fg(cand_hex: str, bg_hex: str, pal: Dict[str, str]) -> str:
    """Return cand_hex when WCAG AA (>=4.5:1) holds on bg_hex, else fallback to accent/primary."""
    if _wcag_contrast_ratio(cand_hex, bg_hex) >= 4.5:
        return cand_hex
    if _wcag_contrast_ratio(pal["accent"], bg_hex) >= 4.5:
        return pal["accent"]
    return pal["primary"]


THEMES: Dict[str, Dict[str, str]] = {
    "dashi_research_light": {
        "name": "冷白调研风（Dashi theme07 适配）",
        "skin": "dashi_research",
        "bg": "FAFAF6",
        "surface": "FFFFFF",
        "surface_tint": "F2F5EC",
        "accent_soft": "E9FBC6",
        "border": "E3E6DC",
        "divider": "D6D9CE",
        "primary": "0E110B",
        "accent": "396E08",
        "accent_vivid": "86D62B",
        "accent2": "34B24A",
        "warn_accent": "9A4E04",
        "warn_soft": "FEF3C7",
        "text": "1A1E16",
        "muted": "5E6358",
        "cover_bg": "0E110B",
        "cover_panel": "1E2419",
        "cover_text": "FAFAF6",
        "cover_muted": "B7BBB0",
        "cover_accent": "86D62B",
        "shadow_color": "0E110B",
    },
    "dashi_atlas_dark": {
        "name": "深色图谱风（Dashi theme06 适配）",
        "skin": "dashi_atlas",
        "bg": "0C0C0C",
        "surface": "141414",
        "surface_tint": "1C1C1A",
        "accent_soft": "1D2411",
        "border": "2B2B26",
        "divider": "34342F",
        "primary": "F6F6F3",
        "accent": "C8F135",
        "accent_vivid": "D2FB30",
        "accent2": "3CA0FF",
        "warn_accent": "FF5A3C",
        "warn_soft": "2A1612",
        "text": "E6E6DF",
        "muted": "9A9A92",
        "cover_bg": "0A0A0A",
        "cover_panel": "1B1D16",
        "cover_text": "F6F6F3",
        "cover_muted": "9A9A92",
        "cover_accent": "C8F135",
        "shadow_color": "000000",
    },
    "dashi_cobalt_magazine": {
        "name": "深蓝杂志风（Dashi theme09 适配）",
        "skin": "dashi_cobalt",
        "bg": "050B22",
        "surface": "0F1E4A",
        "surface_tint": "162B66",
        "accent_soft": "173673",
        "border": "2950AD",
        "divider": "213C82",
        "primary": "FFFFFF",
        "accent": "46E3C6",
        "accent_vivid": "4A86FF",
        "accent2": "9F7BFF",
        "warn_accent": "FFB27A",
        "warn_soft": "292038",
        "text": "E4EEFF",
        "muted": "8FAEE8",
        "cover_bg": "040B24",
        "cover_panel": "142B6E",
        "cover_text": "FFFFFF",
        "cover_muted": "A8C3F5",
        "cover_accent": "46E3C6",
        "shadow_color": "000000",
    },
    "workplace_clean": {
        "name": "普通职场清爽网格",
        "bg": "F8FAFC",
        "surface": "FFFFFF",
        "surface_tint": "F1F5F9",
        "accent_soft": "E8F0FE",
        "border": "E2E8F0",
        "divider": "CBD5E1",
        "primary": "1B365D",
        "accent": "2563EB",
        "accent2": "0F766E",
        "warn_accent": "9A4E04",
        "warn_soft": "FEF3C7",
        "text": "0F172A",
        "muted": "475569",
        "cover_bg": "0F2540",
        "cover_panel": "183558",
        "cover_text": "F8FAFC",
        "cover_muted": "CBD5E1",
        "cover_accent": "60A5FA",
        "shadow_color": "0F172A",
    },
    "gov_formal": {
        "name": "机关国企规范体",
        "bg": "FAF8F5",
        "surface": "FFFFFF",
        "surface_tint": "F4EFE9",
        "accent_soft": "F8E8EA",
        "border": "E7E0D8",
        "divider": "D6CEC4",
        "primary": "8B1E24",
        "accent": "1E3A5F",
        "accent2": "9A6B2F",
        "warn_accent": "9A3412",
        "warn_soft": "FEF2F2",
        "text": "1C1917",
        "muted": "57534E",
        "cover_bg": "7C1921",
        "cover_panel": "91232C",
        "cover_text": "FFFBEB",
        "cover_muted": "FDE68A",
        "cover_accent": "F59E0B",
        "shadow_color": "1C1917",
    },
    "executive_dark": {
        "name": "管理层大屏深邃风",
        "bg": "0B1220",
        "surface": "162033",
        "surface_tint": "1E293B",
        "accent_soft": "17324F",
        "border": "293548",
        "divider": "334155",
        "primary": "F8FAFC",
        "accent": "38BDF8",
        "accent2": "34D399",
        "warn_accent": "F59E0B",
        "warn_soft": "272017",
        "text": "E2E8F0",
        "muted": "94A3B8",
        "cover_bg": "070C17",
        "cover_panel": "111B2E",
        "cover_text": "F8FAFC",
        "cover_muted": "CBD5E1",
        "cover_accent": "38BDF8",
        "shadow_color": "000000",
    },
}

ALLOWED_LAYOUTS = (
    "cover",
    "section_divider",
    "statement",
    "overview_kpi",
    "project_cards",
    "split_focus",
    "timeline_steps",
    "quadrant_grid",
    "ledger_list",
    "data_chart",
    "comparison_table",
    "reflection_plan",
)

_LEADIN_RE = re.compile(r"^([^：:\n]{2,18})([：:])\s*(.+)$", re.DOTALL)
_FACT_TAG_INLINE_RE = re.compile(r"\s*\[(?:F-\d{3,})\]")
_FACT_ID_RE = re.compile(r"\[(F-\d{3,})\]")


def _visual_len(text: str) -> int:
    """Count Chinese/fullwidth chars as 2 halfwidth units for overflow estimation."""
    total = 0
    for ch in str(text or ""):
        total += 2 if ord(ch) > 127 else 1
    return total


def _clean_display_text(text: Any, collected_cites: Optional[List[str]] = None) -> str:
    """Strip inline [F-xxx] tags from visible slide copy and hoist IDs to footer citations."""
    raw = str(text or "")
    if collected_cites is not None:
        for fid in _FACT_ID_RE.findall(raw):
            if fid not in collected_cites:
                collected_cites.append(fid)
    cleaned = _FACT_TAG_INLINE_RE.sub("", raw)
    cleaned = re.sub(r"[ \t]+([，。；：、）\)\]])", r"\1", cleaned)
    cleaned = re.sub(r"[ \t]{2,}", " ", cleaned)
    return "\n".join(line.strip() for line in cleaned.split("\n")).strip()


def _est_para_lines(text: str, box_w_emu: int, size_pt: float) -> int:
    """Estimate wrapped visual line count inside a text box of width box_w_emu."""
    box_w_pt = max(box_w_emu / 12700.0, 24.0)
    units_per_line = max(12.0, (box_w_pt * 1.88) / max(size_pt, 8.0))
    total = 0
    for ln in (str(text or "").split("\n") or [""]):
        vl = max(1, _visual_len(ln))
        total += max(1, math.ceil(vl / units_per_line))
    return max(1, total)


def _est_paras_height_emu(paras: List[Dict[str, Any]], box_w_emu: int) -> int:
    """Estimate total paragraph block height in EMU for optical vertical centering."""
    total_pt = 0.0
    n = len(paras)
    for i, p in enumerate(paras):
        runs = p.get("runs")
        if isinstance(runs, list) and runs:
            txt = "".join(str(r.get("text", "")) for r in runs)
            sz = max(float(r.get("size_pt", p.get("size_pt", 14))) for r in runs)
        else:
            txt = str(p.get("text", ""))
            sz = float(p.get("size_pt", 14))
        ls = float(p.get("line_spacing", 1.25))
        sa = float(p.get("space_after_pt", 6)) if i < n - 1 else 0.0
        n_lines = _est_para_lines(txt, box_w_emu, sz)
        total_pt += n_lines * sz * ls + sa
    return int(round(total_pt * 12700))


def _golden_center_y(zone_top: int, zone_h: int, block_h: int, optical_lift: float = 0.04) -> int:
    """Place a measured block at the optical vertical center (slightly above geometric center)."""
    slack = max(0, zone_h - block_h)
    return zone_top + int(slack * max(0.0, 0.5 - optical_lift))


def _fit_box_height(needed_h: int, min_h: int, max_h: int) -> int:
    if min_h >= max_h:
        return max_h
    return max(min_h, min(max_h, needed_h))


def _content_title_layout(
    title_str: str,
    pal: Dict[str, str],
    cw: int = SLIDE_W - 2 * 609600,
) -> Tuple[int, float, int]:
    """Return shared (box_w, size_pt, box_h) for content-slide titles across validation and rendering."""
    skin = pal.get("skin", "")
    box_w = cw - (520000 if skin == "dashi_cobalt" else 0)
    box_h = 670000
    clean_t = _clean_display_text(title_str)
    if _visual_len(clean_t) <= 52 and _est_para_lines(clean_t, box_w, 25.5) == 1:
        size_pt = 25.5
    elif _est_paras_height_emu(
        [{"text": clean_t, "size_pt": 23.0, "line_spacing": 1.18, "space_after_pt": 0}],
        box_w,
    ) <= box_h:
        size_pt = 23.0
    else:
        size_pt = 21.5
    return box_w, size_pt, box_h


def validate_deck(deck: Any) -> Dict[str, Any]:
    """Deterministic content, CJK overflow, and chart-validity QA gate before build."""
    errors: List[str] = []
    warnings: List[str] = []

    if not isinstance(deck, dict):
        return {"ok": False, "errors": ["deck must be a JSON object"], "warnings": []}

    theme = str(deck.get("theme", "dashi_research_light"))
    if theme not in THEMES:
        errors.append(f"Unsupported theme '{theme}'; allowed: {sorted(THEMES.keys())}")
    pal = THEMES.get(theme, THEMES["dashi_research_light"])

    slides = deck.get("slides")
    if not isinstance(slides, list) or not slides:
        errors.append("deck.slides must be a non-empty list")
        return {"ok": False, "errors": errors, "warnings": warnings}

    for idx, sl in enumerate(slides, 1):
        prefix = f"Slide {idx}"
        if not isinstance(sl, dict):
            errors.append(f"{prefix}: slide entry must be an object")
            continue
        layout = str(sl.get("layout", "")).strip()
        if layout not in ALLOWED_LAYOUTS:
            errors.append(f"{prefix}: invalid layout '{layout}'; allowed: {ALLOWED_LAYOUTS}")
            continue
        title = str(sl.get("title") or sl.get("quote") or "").strip()
        if not title:
            errors.append(f"{prefix}: missing required 'title'")
        elif layout in ("cover", "section_divider"):
            if _visual_len(title) > 64:
                errors.append(
                    f"{prefix}: 标题过长可能出框 (visual_len={_visual_len(title)}), 请精简或拆页，禁止删除限定词"
                )
        elif layout == "statement":
            if _visual_len(title) > 90:
                errors.append(
                    f"{prefix}: 标题过长可能出框 (visual_len={_visual_len(title)}), 请精简或拆页，禁止删除限定词"
                )
        else:
            t_w, t_pt, t_h = _content_title_layout(title, pal)
            t_max = 68 if pal.get("skin") == "dashi_cobalt" else 74
            est_h = _est_paras_height_emu(
                [{"text": _clean_display_text(title), "size_pt": t_pt, "line_spacing": 1.18, "space_after_pt": 0}],
                t_w,
            )
            if _visual_len(title) > t_max or est_h > t_h:
                errors.append(
                    f"{prefix}: 标题过长或高度超出主题标题框 ({_visual_len(title)}>{t_max} 或 {est_h}>{t_h} EMU), 请精简或拆页，禁止删除限定词"
                )

        bullets = sl.get("bullets") or []
        if bullets:
            if not isinstance(bullets, list):
                errors.append(f"{prefix}: bullets must be a list")
            else:
                max_b = 3 if layout in ("overview_kpi", "data_chart") else 6
                if len(bullets) > max_b:
                    errors.append(f"{prefix}: 要点条数过多 ({len(bullets)}>{max_b})，请拆分为两页避免拥挤")
                for b_i, b in enumerate(bullets, 1):
                    if _visual_len(str(b)) > 150:
                        errors.append(f"{prefix} bullet #{b_i}: 单条过长可能溢出文本框 ({_visual_len(str(b))} 单位)，请拆条")

        takeaway = str(sl.get("takeaway") or "").strip()
        if takeaway and _visual_len(takeaway) > 130:
            errors.append(f"{prefix}: takeaway 过长 ({_visual_len(takeaway)} 单位 > 130)，请浓缩为一句话结论")

        if layout == "section_divider":
            pass

        elif layout == "statement":
            stmt_txt = str(sl.get("quote") or sl.get("title") or "").strip()
            if _visual_len(stmt_txt) > 90:
                errors.append(f"{prefix}: statement 正文过长 ({_visual_len(stmt_txt)} 单位 > 90)，建议浓缩为核心金句")

        elif layout == "ledger_list":
            items = sl.get("items") or []
            if not isinstance(items, list) or len(items) < 2 or len(items) > 5:
                errors.append(f"{prefix}: ledger_list 必须提供 2~5 条横向清单项 (got {len(items) if isinstance(items, list) else 0})")
            for it_i, it in enumerate(items, 1):
                if not isinstance(it, dict) or not str(it.get("label") or it.get("title") or "").strip():
                    errors.append(f"{prefix} ledger item #{it_i}: 必须包含 label 或 title")
                elif _visual_len(str(it.get("detail") or "")) > 170:
                    errors.append(f"{prefix} ledger item #{it_i}: detail 过长 ({_visual_len(str(it.get('detail') or ''))} 单位)")

        elif layout == "overview_kpi":
            kpis = sl.get("kpis") or []
            if len(kpis) > 4:
                errors.append(f"{prefix}: overview_kpi 最多放 4 张指标卡 (got {len(kpis)})")
            if not kpis and not bullets:
                errors.append(f"{prefix}: overview_kpi 需要至少提供 kpis 或 bullets")

        elif layout == "project_cards":
            cards = sl.get("cards") or []
            if len(cards) > 3:
                errors.append(f"{prefix}: project_cards 每页最多 3 张卡片 (got {len(cards)})，建议拆页")
            if not cards and not bullets:
                errors.append(f"{prefix}: project_cards 需要至少提供 cards 或 bullets")
            for c_i, card in enumerate(cards, 1):
                pts = (card or {}).get("points") or []
                if len(pts) > 4:
                    errors.append(f"{prefix} card #{c_i}: 每张项目卡最多 4 条要点 (got {len(pts)})")

        elif layout == "split_focus":
            lp = sl.get("left_panel")
            items = sl.get("items") or []
            if not isinstance(lp, dict) or not str(lp.get("headline") or "").strip():
                errors.append(f"{prefix}: split_focus 必须提供 left_panel.headline")
            if not isinstance(items, list) or not items:
                errors.append(f"{prefix}: split_focus 必须提供非空 items 列表")
            elif len(items) > 4:
                errors.append(f"{prefix}: split_focus 右侧最多 4 条分块 (got {len(items)})")
            for it_i, it in enumerate(items, 1):
                if not isinstance(it, dict) or not str(it.get("title") or "").strip():
                    errors.append(f"{prefix} item #{it_i}: 必须包含 title")
                elif _visual_len(str(it.get("detail") or "")) > 170:
                    errors.append(f"{prefix} item #{it_i}: detail 过长 ({_visual_len(str(it.get('detail') or ''))} 单位)")

        elif layout == "timeline_steps":
            steps = sl.get("steps") or []
            if not isinstance(steps, list) or len(steps) < 2 or len(steps) > 4:
                errors.append(f"{prefix}: timeline_steps 必须提供 2~4 个阶段 (got {len(steps) if isinstance(steps, list) else 0})")
            for st_i, st in enumerate(steps, 1):
                if not isinstance(st, dict) or not str(st.get("heading") or "").strip():
                    errors.append(f"{prefix} step #{st_i}: 必须包含 heading")
                pts = st.get("points") or []
                if len(pts) > 4:
                    errors.append(f"{prefix} step #{st_i}: 每阶段最多 4 条要点 (got {len(pts)})")

        elif layout == "quadrant_grid":
            quads = sl.get("quadrants") or []
            if not isinstance(quads, list) or len(quads) < 2 or len(quads) > 4:
                errors.append(f"{prefix}: quadrant_grid 必须提供 2~4 个板块 (got {len(quads) if isinstance(quads, list) else 0})")
            for q_i, q in enumerate(quads, 1):
                if not isinstance(q, dict) or not str(q.get("heading") or "").strip():
                    errors.append(f"{prefix} quadrant #{q_i}: 必须包含 heading")
                pts = q.get("points") or []
                if len(pts) > 3:
                    errors.append(f"{prefix} quadrant #{q_i}: 每个象限最多 3 条要点 (got {len(pts)})")

        elif layout == "data_chart":
            ch = sl.get("chart")
            if not isinstance(ch, dict):
                errors.append(f"{prefix}: data_chart 版式必须提供 chart 对象")
            else:
                cats = ch.get("categories") or []
                vals = ch.get("values") or []
                if not isinstance(cats, list) or not isinstance(vals, list) or len(cats) != len(vals):
                    errors.append(f"{prefix}: chart.categories 与 chart.values 长度必须一致")
                elif len(cats) < 2:
                    errors.append(f"{prefix}: DATA_CHART_INSUFFICIENT_POINTS — 必须存在至少 2 组同口径可比数据才能出图，请改用 project_cards")
                else:
                    for v in vals:
                        if not isinstance(v, (int, float)) or isinstance(v, bool):
                            errors.append(f"{prefix}: chart.values 必须为数字 (got {v!r})")
                            break

        elif layout == "comparison_table":
            tbl = sl.get("table")
            if not isinstance(tbl, dict) or not (tbl.get("headers") and tbl.get("rows")):
                errors.append(f"{prefix}: comparison_table 必须提供非空 table.headers 与 table.rows")
            else:
                if len(tbl["headers"]) > 6:
                    errors.append(f"{prefix}: 表格列数过多 ({len(tbl['headers'])}>6) 会导致窄列断行错乱")
                if len(tbl["rows"]) > 7:
                    errors.append(f"{prefix}: 表格行数过多 ({len(tbl['rows'])}>7)，请拆分页面")

        elif layout == "reflection_plan":
            lb = sl.get("left_block") or {}
            rb = sl.get("right_block") or {}
            l_items = lb.get("items") or []
            r_items = rb.get("items") or []
            if not (l_items or r_items or bullets):
                errors.append(f"{prefix}: reflection_plan 需要至少提供 left_block/right_block 或 bullets")
            for bname, items in (("left_block", l_items), ("right_block", r_items)):
                if len(items) > 5:
                    errors.append(f"{prefix} {bname}: 条目过多 ({len(items)}>5) 会溢出固定栏，请精简或拆页")
                for i_idx, it in enumerate(items, 1):
                    if _visual_len(str(it)) > 150:
                        errors.append(f"{prefix} {bname} #{i_idx}: 单条过长可能溢出文本框 ({_visual_len(str(it))} 单位)")

        if not str(sl.get("notes", "")).strip():
            warnings.append(f"{prefix}: 未附带演讲者备注 notes")

    return {"ok": len(errors) == 0, "errors": errors, "warnings": warnings}


def _zip_writestr_det(zf: zipfile.ZipFile, name: str, data: bytes) -> None:
    zi = zipfile.ZipInfo(filename=name, date_time=FIXED_ZIP_DT)
    zi.compress_type = zipfile.ZIP_DEFLATED
    zi.external_attr = 0o644 << 16
    zf.writestr(zi, data)


def _shadow_xml(pal: Dict[str, str], enabled: bool) -> str:
    if not enabled:
        return "<a:effectLst/>"
    scol = pal.get("shadow_color", "0F172A")
    return (
        '<a:effectLst><a:outerShdw blurRad="101600" dist="38100" dir="5400000" algn="tl" rotWithShape="0">'
        f'<a:srgbClr val="{scol}"><a:alpha val="9000"/></a:srgbClr>'
        '</a:outerShdw></a:effectLst>'
    )


def _shape_rect(
    sp_id: int,
    name: str,
    x: int,
    y: int,
    cx: int,
    cy: int,
    fill_hex: Optional[str] = None,
    border_hex: Optional[str] = None,
    border_w_emu: int = 6350,
    rounded: bool = False,
    shadow: bool = False,
    pal: Optional[Dict[str, str]] = None,
    adjust_val: Optional[int] = None,
) -> str:
    """Emit a pure geometric <p:sp> shape (NO txBox='1' and NO empty txBody) for clean PowerPoint OOXML."""
    prst = "roundRect" if rounded else "rect"
    av_xml = (
        f'<a:avLst><a:gd name="adj" fmla="val {adjust_val}"/></a:avLst>'
        if (rounded and adjust_val is not None)
        else "<a:avLst/>"
    )
    fill_xml = f'<a:solidFill><a:srgbClr val="{fill_hex}"/></a:solidFill>' if fill_hex else "<a:noFill/>"
    ln_xml = (
        f'<a:ln w="{border_w_emu}"><a:solidFill><a:srgbClr val="{border_hex}"/></a:solidFill></a:ln>'
        if border_hex else '<a:ln><a:noFill/></a:ln>'
    )
    eff_xml = _shadow_xml(pal or {"shadow_color": "0F172A"}, shadow)
    return (
        f'<p:sp><p:nvSpPr><p:cNvPr id="{sp_id}" name="{xml_escape(name)}"/>'
        '<p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        f'<a:prstGeom prst="{prst}">{av_xml}</a:prstGeom>{fill_xml}{ln_xml}{eff_xml}</p:spPr></p:sp>'
    )


def _run_xml(
    text: str,
    size_pt: float,
    bold: bool,
    color_hex: str,
) -> str:
    sz = int(round(size_pt * 100))
    b_attr = "1" if bold else "0"
    sp_attr = ' xml:space="preserve"' if text != text.strip() else ""
    return (
        f'<a:r><a:rPr lang="zh-CN" altLang="en-US" sz="{sz}" b="{b_attr}" dirty="0">'
        f'<a:solidFill><a:srgbClr val="{color_hex}"/></a:solidFill>'
        f'<a:latin typeface="{FONT_LATIN}"/><a:ea typeface="{FONT_EA}"/>'
        f'</a:rPr><a:t{sp_attr}>{xml_escape(text)}</a:t></a:r>'
    )


def _shape_text_box(
    sp_id: int,
    name: str,
    x: int,
    y: int,
    cx: int,
    cy: int,
    paragraphs: List[Dict[str, Any]],
    fill_hex: Optional[str] = None,
    border_hex: Optional[str] = None,
    border_w_emu: int = 6350,
    margin_emu: int = 100000,
    margin_x: Optional[int] = None,
    margin_y: Optional[int] = None,
    valign: str = "t",
    rounded: bool = False,
    shadow: bool = False,
    pal: Optional[Dict[str, str]] = None,
) -> str:
    prst = "roundRect" if rounded else "rect"
    fill_xml = f'<a:solidFill><a:srgbClr val="{fill_hex}"/></a:solidFill>' if fill_hex else "<a:noFill/>"
    ln_xml = (
        f'<a:ln w="{border_w_emu}"><a:solidFill><a:srgbClr val="{border_hex}"/></a:solidFill></a:ln>'
        if border_hex else '<a:ln><a:noFill/></a:ln>'
    )
    eff_xml = _shadow_xml(pal or {"shadow_color": "0F172A"}, shadow)
    l_ins = margin_x if margin_x is not None else margin_emu
    r_ins = margin_x if margin_x is not None else margin_emu
    t_ins = margin_y if margin_y is not None else margin_emu
    b_ins = margin_y if margin_y is not None else margin_emu

    p_xmls: List[str] = []
    for p in paragraphs:
        align = str(p.get("align", "l"))
        spc_after = int(round(float(p.get("space_after_pt", 6)) * 100))
        ln_spc_pct = int(round(float(p.get("line_spacing", 1.25)) * 100000))
        runs_spec = p.get("runs")
        inner_xml: List[str] = []
        if isinstance(runs_spec, list) and runs_spec:
            for r_sp in runs_spec:
                r_txt = str(r_sp.get("text", ""))
                r_sz = float(r_sp.get("size_pt", p.get("size_pt", 14)))
                r_bold = bool(r_sp.get("bold", False))
                r_col = str(r_sp.get("color", p.get("color", "0F172A")))
                lines = r_txt.split("\n") or [""]
                for li, ln in enumerate(lines):
                    if li > 0:
                        inner_xml.append("<a:br/>")
                    inner_xml.append(_run_xml(ln, r_sz, r_bold, r_col))
        else:
            txt = str(p.get("text", ""))
            sz = float(p.get("size_pt", 15))
            bold = bool(p.get("bold", False))
            col = str(p.get("color", "0F172A"))
            lines = txt.split("\n") or [""]
            for li, ln in enumerate(lines):
                if li > 0:
                    inner_xml.append("<a:br/>")
                inner_xml.append(_run_xml(ln, sz, bold, col))

        # CT_TextParagraphProperties order: lnSpc -> spcBef -> spcAft
        p_xmls.append(
            f'<a:p><a:pPr algn="{align}"><a:lnSpc><a:spcPct val="{ln_spc_pct}"/></a:lnSpc>'
            f'<a:spcAft><a:spcPts val="{spc_after}"/></a:spcAft></a:pPr>'
            f"{''.join(inner_xml)}</a:p>"
        )
    if not p_xmls:
        p_xmls.append('<a:p><a:endParaRPr lang="zh-CN"/></a:p>')

    return (
        f'<p:sp><p:nvSpPr><p:cNvPr id="{sp_id}" name="{xml_escape(name)}"/>'
        '<p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        f'<a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>{fill_xml}{ln_xml}{eff_xml}</p:spPr>'
        f'<p:txBody><a:bodyPr wrap="square" lIns="{l_ins}" tIns="{t_ins}" rIns="{r_ins}" bIns="{b_ins}" anchor="{valign}"/>'
        f'<a:lstStyle/>{"".join(p_xmls)}</p:txBody></p:sp>'
    )


def _rich_bullet_para(
    text: str,
    size_pt: float,
    pal: Dict[str, str],
    prefix_token: str = "",
    prefix_color: Optional[str] = None,
    space_after_pt: float = 8,
    line_spacing: float = 1.32,
) -> Dict[str, Any]:
    """Format a bullet/numbered item with automatic bold lead-in before Chinese/ASCII colon."""
    runs: List[Dict[str, Any]] = []
    if prefix_token:
        runs.append({
            "text": prefix_token,
            "size_pt": size_pt,
            "bold": True,
            "color": prefix_color or pal["accent"],
        })
    s = str(text or "").strip()
    m = _LEADIN_RE.match(s)
    if m:
        lead, sep, body = m.group(1), m.group(2), m.group(3)
        runs.append({"text": f"{lead}{sep} ", "size_pt": size_pt, "bold": True, "color": pal["primary"]})
        runs.append({"text": body, "size_pt": size_pt, "bold": False, "color": pal["text"]})
    else:
        runs.append({"text": s, "size_pt": size_pt, "bold": False, "color": pal["text"]})
    return {"runs": runs, "space_after_pt": space_after_pt, "line_spacing": line_spacing}


def _table_row_heights(
    headers: List[str],
    rows: List[List[str]],
    cx: int,
    max_cy: int,
) -> List[int]:
    """Compute per-row heights for Three-Line Table based on wrapped line count, scaled only if exceeding max_cy."""
    ncols = max([len(headers)] + [len(r) for r in rows] + [1])
    col_w = max(400000, cx // ncols)
    inner_w = max(250000, col_w - 228600)
    heights: List[int] = []
    for r_i, row in enumerate([headers] + rows):
        max_lines = 1
        for c_i in range(ncols):
            txt = str(row[c_i]) if c_i < len(row) else ""
            if txt.strip():
                max_lines = max(max_lines, _est_para_lines(txt, inner_w, 12.5))
        base = 470000 if r_i == 0 else max(460000, min(780000, max_lines * 215000 + 180000))
        heights.append(base)
    tot = sum(heights)
    if tot > max_cy and tot > 0:
        scale = max_cy / float(tot)
        heights = [max(340000, int(h * scale)) for h in heights]
    return heights


def _table_graphic_frame(
    sp_id: int,
    name: str,
    x: int,
    y: int,
    cx: int,
    cy: int,
    headers: List[str],
    rows: List[List[str]],
    pal: Dict[str, str],
    row_heights: Optional[List[int]] = None,
) -> str:
    """Emit an executive Three-Line Table (三线表): bold header, horizontal hairlines only, no vertical grid lines."""
    ncols = max([len(headers)] + [len(r) for r in rows] + [1])
    col_w = cx // ncols
    all_rows = [headers] + rows
    if not row_heights or len(row_heights) != len(all_rows):
        row_heights = _table_row_heights(headers, rows, cx, cy)
    grid_cols = "".join(f'<a:gridCol w="{col_w}"/>' for _ in range(ncols))

    # Center short metric/status columns; left-align first column & descriptive multi-line columns
    col_aligns: List[str] = []
    for c_i in range(ncols):
        if c_i == 0:
            col_aligns.append("l")
        else:
            max_vl = max((_visual_len(str(r[c_i])) if c_i < len(r) else 0) for r in rows) if rows else 0
            col_aligns.append("ctr" if max_vl <= 16 else "l")

    tr_xmls: List[str] = []
    n_total = len(all_rows)
    for r_i, row in enumerate(all_rows):
        is_hdr = r_i == 0
        is_last = r_i == n_total - 1
        rh = row_heights[r_i]
        tcs: List[str] = []
        for c_i in range(ncols):
            txt = str(row[c_i]) if c_i < len(row) else ""
            bg = pal["primary"] if is_hdr else (pal["surface_tint"] if r_i % 2 == 0 else pal["surface"])
            fg = _contrast_on(pal["primary"], pal["cover_bg"], "FFFFFF") if is_hdr else (pal["primary"] if c_i == 0 else pal["text"])
            bold = "1" if (is_hdr or c_i == 0) else "0"
            algn = col_aligns[c_i]
            top_ln = f'<a:lnT w="25400"><a:solidFill><a:srgbClr val="{pal["primary"]}"/></a:solidFill></a:lnT>' if is_hdr else '<a:lnT><a:noFill/></a:lnT>'
            bot_w = "25400" if (is_hdr or is_last) else "6350"
            bot_col = pal["primary"] if (is_hdr or is_last) else pal["divider"]
            bot_ln = f'<a:lnB w="{bot_w}"><a:solidFill><a:srgbClr val="{bot_col}"/></a:solidFill></a:lnB>'
            tcs.append(
                f'<a:tc><a:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p>'
                f'<a:pPr algn="{algn}"><a:lnSpc><a:spcPct val="120000"/></a:lnSpc></a:pPr>'
                f'<a:r><a:rPr lang="zh-CN" altLang="en-US" sz="1250" b="{bold}" dirty="0">'
                f'<a:solidFill><a:srgbClr val="{fg}"/></a:solidFill>'
                f'<a:latin typeface="{FONT_LATIN}"/><a:ea typeface="{FONT_EA}"/></a:rPr>'
                f'<a:t>{xml_escape(txt)}</a:t></a:r></a:p></a:txBody>'
                f'<a:tcPr marL="114300" marR="114300" marT="63500" marB="63500" anchor="ctr">'
                '<a:lnL><a:noFill/></a:lnL>'
                '<a:lnR><a:noFill/></a:lnR>'
                f'{top_ln}{bot_ln}'
                f'<a:solidFill><a:srgbClr val="{bg}"/></a:solidFill>'
                '</a:tcPr></a:tc>'
            )
        tr_xmls.append(f'<a:tr h="{rh}">{"".join(tcs)}</a:tr>')

    total_h = sum(row_heights)
    return (
        f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{sp_id}" name="{xml_escape(name)}"/>'
        '<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>'
        f'<p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{total_h}"/></p:xfrm>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
        f'<a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>{grid_cols}</a:tblGrid>{"".join(tr_xmls)}</a:tbl>'
        '</a:graphicData></a:graphic></p:graphicFrame>'
    )


def _format_chart_num(val: Any) -> str:
    """Format numeric chart value faithfully without 6-digit scientific notation truncation."""
    if isinstance(val, int) and not isinstance(val, bool):
        return str(val)
    if isinstance(val, float):
        if val.is_integer():
            return str(int(val))
        return repr(val)
    return str(val)


def _embedded_chart_xlsx_bytes(series_name: str, categories: List[str], values: List[Any]) -> bytes:
    """Build a valid ECMA-376 .xlsx workbook (with xl/styles.xml) so PowerPoint 'Edit Data' works cleanly."""
    rows_xml: List[str] = [
        f'<row r="1"><c r="A1" t="inlineStr"><is><t>类别</t></is></c>'
        f'<c r="B1" t="inlineStr"><is><t>{xml_escape(series_name)}</t></is></c></row>'
    ]
    for idx, (cat, val) in enumerate(zip(categories, values), 2):
        rows_xml.append(
            f'<row r="{idx}"><c r="A{idx}" t="inlineStr"><is><t>{xml_escape(str(cat))}</t></is></c>'
            f'<c r="B{idx}"><v>{xml_escape(_format_chart_num(val))}</v></c></row>'
        )
    min_styles = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
        '</styleSheet>'
    )
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        _zip_writestr_det(
            zf,
            "[Content_Types].xml",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
                '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                "</Types>"
            ).encode("utf-8"),
        )
        _zip_writestr_det(
            zf,
            "_rels/.rels",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
                "</Relationships>"
            ).encode("utf-8"),
        )
        _zip_writestr_det(
            zf,
            "xl/workbook.xml",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>'
            ).encode("utf-8"),
        )
        _zip_writestr_det(
            zf,
            "xl/_rels/workbook.xml.rels",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
                '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
                "</Relationships>"
            ).encode("utf-8"),
        )
        _zip_writestr_det(zf, "xl/styles.xml", min_styles.encode("utf-8"))
        _zip_writestr_det(
            zf,
            "xl/worksheets/sheet1.xml",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                f'<sheetData>{"".join(rows_xml)}</sheetData></worksheet>'
            ).encode("utf-8"),
        )
    return buf.getvalue()


def _chart_xml_bytes(chart: Dict[str, Any], pal: Dict[str, str], ext_data_rid: Optional[str] = "rId1") -> bytes:
    """Build native editable ECMA-376 <c:chartSpace> column chart with clean styling and direct value labels."""
    ctitle = str(chart.get("title", "核心指标对比"))
    sname = str(chart.get("series_name", chart.get("unit") or "数值"))
    cats = [str(c) for c in (chart.get("categories") or [])]
    vals = list(chart.get("values") or [])

    cat_pts = "".join(f'<c:pt idx="{i}"><c:v>{xml_escape(c)}</c:v></c:pt>' for i, c in enumerate(cats))
    val_pts = "".join(f'<c:pt idx="{i}"><c:v>{xml_escape(_format_chart_num(v))}</c:v></c:pt>' for i, v in enumerate(vals))
    n = len(cats)
    ext_xml = f'<c:externalData r:id="{ext_data_rid}"><c:autoUpdate val="0"/></c:externalData>' if ext_data_rid else ""

    xml_str = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<c:date1904 val="0"/><c:lang val="zh-CN"/><c:roundedCorners val="0"/>'
        '<c:chart>'
        f'<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN" sz="1350" b="1">'
        f'<a:solidFill><a:srgbClr val="{pal["primary"]}"/></a:solidFill>'
        f'<a:latin typeface="{FONT_LATIN}"/><a:ea typeface="{FONT_EA}"/></a:rPr>'
        f'<a:t>{xml_escape(ctitle)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>'
        '<c:autoTitleDeleted val="0"/>'
        '<c:plotArea><c:layout/>'
        '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>'
        '<c:ser><c:idx val="0"/><c:order val="0"/>'
        f'<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>{xml_escape(sname)}</c:v></c:pt></c:strCache></c:strRef></c:tx>'
        f'<c:spPr><a:solidFill><a:srgbClr val="{pal["accent"]}"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr>'
        '<c:invertIfNegative val="0"/>'
        '<c:dLbls><c:dLblPos val="outEnd"/><c:showLegendKey val="0"/><c:showVal val="1"/>'
        '<c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>'
        f'<c:cat><c:strRef><c:f>Sheet1!$A$2:$A${n+1}</c:f><c:strCache><c:ptCount val="{n}"/>{cat_pts}</c:strCache></c:strRef></c:cat>'
        f'<c:val><c:numRef><c:f>Sheet1!$B$2:$B${n+1}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="{n}"/>{val_pts}</c:numCache></c:numRef></c:val>'
        '</c:ser>'
        '<c:gapWidth val="120"/>'
        '<c:axId val="1001"/><c:axId val="1002"/>'
        '</c:barChart>'
        '<c:catAx><c:axId val="1001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>'
        '<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>'
        f'<c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="{pal["divider"]}"/></a:solidFill></a:ln></c:spPr>'
        f'<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1050"><a:solidFill><a:srgbClr val="{pal["muted"]}"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="zh-CN"/></a:p></c:txPr>'
        '<c:crossAx val="1002"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/></c:catAx>'
        '<c:valAx><c:axId val="1002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/>'
        f'<c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="{pal["border"]}"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>'
        '<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>'
        '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>'
        f'<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1000"><a:solidFill><a:srgbClr val="{pal["muted"]}"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="zh-CN"/></a:p></c:txPr>'
        '<c:crossAx val="1001"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>'
        '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>'
        '</c:plotArea>'
        '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>'
        '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/>'
        '</c:chart>'
        '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>'
        f'{ext_xml}</c:chartSpace>'
    )
    return xml_str.encode("utf-8")


def _chart_graphic_frame(sp_id: int, name: str, rel_id: str, x: int, y: int, cx: int, cy: int) -> str:
    return (
        f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{sp_id}" name="{xml_escape(name)}"/>'
        '<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
        f'<p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></p:xfrm>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
        '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        f'r:id="{rel_id}"/></a:graphicData></a:graphic></p:graphicFrame>'
    )


def _kpi_val_font_pt(val_str: str) -> float:
    vl = _visual_len(val_str)
    if vl <= 7:
        return 32.0
    if vl <= 11:
        return 26.0
    if vl <= 15:
        return 22.0
    return 18.5


def _append_theme_chrome(
    shapes: List[str],
    nid_fn: Any,
    pal: Dict[str, str],
    layout: str,
    slide_idx: int,
    total_slides: int,
    is_hero: bool,
) -> None:
    """Append subtle theme-specific signature OOXML geometry strictly behind foreground text."""
    skin = pal.get("skin", "")
    mx = 609600
    cw = SLIDE_W - 2 * mx
    if not skin:
        return
    if skin == "dashi_research":
        if is_hero:
            # Signature lime highlight strip along right edge + thin footer barcode hint
            shapes.append(_shape_rect(nid_fn(), "SkinSideStripe", SLIDE_W - 140000, 0, 140000, SLIDE_H, fill_hex=pal["cover_accent"], pal=pal))
            shapes.append(_shape_rect(nid_fn(), "SkinTopGlow", mx, 250000, 1800000, 46000, fill_hex=pal["cover_accent"], pal=pal))
        else:
            # Top-right soft lime wash accent & signature micro-barcode left of PageNum
            shapes.append(_shape_rect(nid_fn(), "SkinWashRight", SLIDE_W - mx - 1900000, 265000, 1900000, 52000, fill_hex=pal["accent_soft"], pal=pal))
            shapes.append(_shape_rect(nid_fn(), "SkinVividMark", SLIDE_W - mx - 520000, 265000, 520000, 52000, fill_hex=pal["accent_vivid"], pal=pal))
            bar_cols = ["86D62B", "34B24A", "D6D9CE", "86D62B", "EFA63A", "E8443B", "0E110B", "86D62B", "34B24A", "D6D9CE"]
            bx = SLIDE_W - mx - 1100000 - 720000
            for bi, bcol in enumerate(bar_cols):
                bw = 38000 if bi % 3 == 0 else 22000
                shapes.append(_shape_rect(nid_fn(), f"SkinBar_{bi}", bx, 6425000, bw, 115000, fill_hex=bcol, pal=pal))
                bx += bw + 26000
    elif skin == "dashi_atlas":
        # Subtle architectural perimeter frame lines + vivid chartreuse corner brackets
        frame_x = mx - 140000
        frame_y = 180000
        frame_w = cw + 280000
        frame_h = SLIDE_H - 340000
        fcol = pal["cover_panel"] if is_hero else pal["divider"]
        shapes.append(_shape_rect(nid_fn(), "AtlasTop", frame_x, frame_y, frame_w, 12700, fill_hex=fcol, pal=pal))
        shapes.append(_shape_rect(nid_fn(), "AtlasBot", frame_x, frame_y + frame_h, frame_w, 12700, fill_hex=fcol, pal=pal))
        shapes.append(_shape_rect(nid_fn(), "AtlasLeft", frame_x, frame_y, 12700, frame_h, fill_hex=fcol, pal=pal))
        shapes.append(_shape_rect(nid_fn(), "AtlasRight", frame_x + frame_w, frame_y, 12700, frame_h, fill_hex=fcol, pal=pal))
        shapes.append(_shape_rect(nid_fn(), "AtlasCornerH", frame_x, frame_y, 520000, 32000, fill_hex=pal["accent"], pal=pal))
        shapes.append(_shape_rect(nid_fn(), "AtlasCornerV", frame_x, frame_y, 32000, 360000, fill_hex=pal["accent"], pal=pal))
    elif skin == "dashi_cobalt":
        # Editorial cobalt depth plane + signature rounded square badge + mint accent rule
        badge_fill = pal["accent_vivid"] if is_hero else pal["surface_tint"]
        shapes.append(_shape_rect(
            nid_fn(), "CobaltDepthBand", SLIDE_W - 2600000, 0, 2600000, SLIDE_H,
            fill_hex=pal["cover_panel"] if is_hero else "071133", pal=pal,
        ))
        shapes.append(_shape_rect(
            nid_fn(), "CobaltBadge", SLIDE_W - mx - 380000, 240000, 380000, 380000,
            fill_hex=badge_fill, border_hex=pal["accent"], rounded=True, pal=pal, adjust_val=18000,
        ))


def _build_single_slide_xml(
    sl: Dict[str, Any],
    slide_idx: int,
    total_slides: int,
    pal: Dict[str, str],
    chart_rel_id: Optional[str],
) -> str:
    layout = sl["layout"]
    variant = str(sl.get("variant") or "").strip().lower()
    if layout == "cover":
        bg_hex = pal["bg"] if variant == "light" else pal["cover_bg"]
    elif layout == "section_divider":
        bg_hex = pal["bg"] if variant == "light" else pal["cover_bg"]
    elif layout == "statement":
        bg_hex = pal["cover_bg"] if variant == "dark" else pal["bg"]
    else:
        bg_hex = pal["bg"]

    shapes: List[str] = []
    next_id = 2

    def _nid() -> int:
        nonlocal next_id
        v = next_id
        next_id += 1
        return v

    auto_cites: List[str] = []
    for c in (sl.get("citations") or []):
        cs = str(c).strip().strip("[]")
        if cs and cs not in auto_cites:
            auto_cites.append(cs)

    def _txt(val: Any) -> str:
        return _clean_display_text(val, auto_cites)

    mx = 609600
    cw = SLIDE_W - 2 * mx  # 10972800 EMU
    is_hero_canvas = layout in ("cover", "section_divider") or (layout == "statement" and variant == "dark")
    _append_theme_chrome(shapes, _nid, pal, layout, slide_idx, total_slides, is_hero_canvas)

    # Full-canvas centered hero / divider / statement archetypes (Rule #1, #2, #5)
    if layout == "cover":
        is_light = variant == "light"
        fg_main = pal["primary"] if is_light else pal["cover_text"]
        fg_muted = pal["muted"] if is_light else pal["cover_muted"]
        fg_acc = pal["accent"] if is_light else pal["cover_accent"]
        line_col = pal["divider"] if is_light else pal["cover_panel"]

        # Quiet structural top/bottom hairlines (no noisy floating blobs)
        shapes.append(_shape_rect(_nid(), "CoverTopHairline", mx, 420000, cw, 12700, fill_hex=line_col, pal=pal))
        shapes.append(_shape_rect(_nid(), "CoverBotHairline", mx, SLIDE_H - 420000, cw, 12700, fill_hex=line_col, pal=pal))

        kicker = _txt(sl.get("kicker") or "阶段工作述职汇报")
        title_str = _txt(sl.get("title", ""))
        sub = _txt(sl.get("subtitle", ""))

        box_w = 9200000
        box_x = (SLIDE_W - box_w) // 2
        title_pt = 36.0 if _visual_len(title_str) > 46 else 42.0
        title_h = max(680000, _est_paras_height_emu(
            [{"text": title_str, "size_pt": title_pt, "line_spacing": 1.24, "space_after_pt": 0}],
            box_w,
        ) + 120000)
        sub_h = max(380000, _est_paras_height_emu(
            [{"text": sub, "size_pt": 16.5, "line_spacing": 1.45, "space_after_pt": 0}],
            box_w,
        ) + 60000) if sub else 0

        kicker_h = 340000
        rule_h = 32000
        gap_kr = 200000
        gap_tr = 240000
        gap_rs = 240000 if sub else 0
        total_h = kicker_h + gap_kr + title_h + gap_tr + rule_h + gap_rs + sub_h
        cy_cur = _golden_center_y(440000, SLIDE_H - 880000, total_h, optical_lift=0.05)

        shapes.append(_shape_text_box(
            _nid(), "Kicker", box_x, cy_cur, box_w, kicker_h,
            [{"text": kicker, "size_pt": 13.5, "bold": True, "color": fg_acc, "align": "ctr", "space_after_pt": 0, "line_spacing": 1.1}],
            margin_emu=0, valign="ctr",
        ))
        cy_cur += kicker_h + gap_kr
        shapes.append(_shape_text_box(
            _nid(), "CoverTitle", box_x, cy_cur, box_w, title_h,
            [{"text": title_str, "size_pt": title_pt, "bold": True, "color": fg_main, "align": "ctr", "line_spacing": 1.24, "space_after_pt": 0}],
            margin_emu=0, valign="ctr",
        ))
        cy_cur += title_h + gap_tr
        rule_w = 1280000
        shapes.append(_shape_rect(_nid(), "CoverRule", (SLIDE_W - rule_w) // 2, cy_cur, rule_w, rule_h, fill_hex=fg_acc, pal=pal))
        cy_cur += rule_h + gap_rs
        if sub:
            shapes.append(_shape_text_box(
                _nid(), "Subtitle", box_x, cy_cur, box_w, sub_h,
                [{"text": sub, "size_pt": 16.5, "bold": False, "color": fg_muted, "align": "ctr", "line_spacing": 1.45, "space_after_pt": 0}],
                margin_emu=0, valign="ctr",
            ))

    elif layout == "section_divider":
        is_light = variant == "light"
        fg_main = pal["primary"] if is_light else pal["cover_text"]
        fg_muted = pal["muted"] if is_light else pal["cover_muted"]
        fg_acc = pal["accent"] if is_light else pal["cover_accent"]
        line_col = pal["divider"] if is_light else pal["cover_panel"]

        shapes.append(_shape_rect(_nid(), "SecTopHair", mx, 420000, cw, 12700, fill_hex=line_col, pal=pal))
        shapes.append(_shape_rect(_nid(), "SecBotHair", mx, SLIDE_H - 420000, cw, 12700, fill_hex=line_col, pal=pal))

        sec_num = _txt(sl.get("section_num") or f"{slide_idx:02d}")
        kicker = _txt(sl.get("kicker") or "SECTION FOCUS")
        title_str = _txt(sl.get("title", ""))
        sub = _txt(sl.get("subtitle", ""))

        box_w = 8800000
        box_x = (SLIDE_W - box_w) // 2
        num_h = 920000
        title_pt = 30.0 if _visual_len(title_str) > 42 else 34.0
        title_h = max(560000, _est_paras_height_emu(
            [{"text": title_str, "size_pt": title_pt, "line_spacing": 1.24, "space_after_pt": 0}],
            box_w,
        ) + 90000)
        sub_h = max(360000, _est_paras_height_emu(
            [{"text": sub, "size_pt": 15.0, "line_spacing": 1.45, "space_after_pt": 0}],
            box_w,
        ) + 60000) if sub else 0
        total_h = num_h + 120000 + 260000 + 180000 + title_h + 180000 + 32000 + (180000 + sub_h if sub else 0)
        cy_cur = _golden_center_y(440000, SLIDE_H - 880000, total_h, optical_lift=0.05)

        shapes.append(_shape_text_box(
            _nid(), "SectionNum", box_x, cy_cur, box_w, num_h,
            [{"text": sec_num, "size_pt": 60, "bold": True, "color": fg_acc, "align": "ctr", "space_after_pt": 0, "line_spacing": 1.0}],
            margin_emu=0, valign="ctr",
        ))
        cy_cur += num_h + 120000
        shapes.append(_shape_text_box(
            _nid(), "Kicker", box_x, cy_cur, box_w, 260000,
            [{"text": kicker, "size_pt": 11.5, "bold": True, "color": fg_muted, "align": "ctr", "space_after_pt": 0, "line_spacing": 1.1}],
            margin_emu=0, valign="ctr",
        ))
        cy_cur += 260000 + 180000
        shapes.append(_shape_text_box(
            _nid(), "SectionTitle", box_x, cy_cur, box_w, title_h,
            [{"text": title_str, "size_pt": title_pt, "bold": True, "color": fg_main, "align": "ctr", "space_after_pt": 0, "line_spacing": 1.24}],
            margin_emu=0, valign="ctr",
        ))
        cy_cur += title_h + 180000
        shapes.append(_shape_rect(_nid(), "SectionRule", (SLIDE_W - 1100000) // 2, cy_cur, 1100000, 32000, fill_hex=fg_acc, pal=pal))
        if sub:
            cy_cur += 32000 + 180000
            shapes.append(_shape_text_box(
                _nid(), "SectionSub", box_x, cy_cur, box_w, sub_h,
                [{"text": sub, "size_pt": 15.0, "bold": False, "color": fg_muted, "align": "ctr", "space_after_pt": 0, "line_spacing": 1.45}],
                margin_emu=0, valign="ctr",
            ))

    elif layout == "statement":
        is_dark = variant == "dark"
        fg_main = pal["cover_text"] if is_dark else pal["primary"]
        fg_muted = pal["cover_muted"] if is_dark else pal["muted"]
        fg_acc = pal["cover_accent"] if is_dark else pal["accent"]
        line_col = pal["cover_panel"] if is_dark else pal["divider"]

        kicker = _txt(sl.get("kicker") or "CORE CONCLUSION")
        h_stat = _txt(sl.get("highlight_stat") or "")
        stmt_str = _txt(sl.get("quote") or sl.get("title") or "")
        sub = _txt(sl.get("subtitle", ""))

        box_w = 9400000
        box_x = (SLIDE_W - box_w) // 2
        kicker_h = 280000
        stat_h = 680000 if h_stat else 0
        stmt_pt = 28.0 if _visual_len(stmt_str) > 54 else 32.0
        stmt_h = max(560000, _est_paras_height_emu(
            [{"text": stmt_str, "size_pt": stmt_pt, "line_spacing": 1.32, "space_after_pt": 0}],
            box_w,
        ) + 90000)
        sub_h = max(360000, _est_paras_height_emu(
            [{"text": sub, "size_pt": 14.5, "line_spacing": 1.45, "space_after_pt": 0}],
            box_w,
        ) + 60000) if sub else 0

        total_h = (
            kicker_h
            + (180000 + stat_h if h_stat else 0)
            + 200000 + stmt_h + 220000 + 32000
            + (220000 + sub_h if sub else 0)
        )
        cy_cur = _golden_center_y(480000, SLIDE_H - 1140000, total_h, optical_lift=0.05)

        shapes.append(_shape_text_box(
            _nid(), "Kicker", box_x, cy_cur, box_w, kicker_h,
            [{"text": kicker, "size_pt": 11.5, "bold": True, "color": fg_acc, "align": "ctr", "space_after_pt": 0, "line_spacing": 1.1}],
            margin_emu=0, valign="ctr",
        ))
        cy_cur += kicker_h
        if h_stat:
            cy_cur += 180000
            shapes.append(_shape_text_box(
                _nid(), "StatementStat", box_x, cy_cur, box_w, stat_h,
                [{"text": h_stat, "size_pt": 44, "bold": True, "color": fg_acc, "align": "ctr", "space_after_pt": 0, "line_spacing": 1.05}],
                margin_emu=0, valign="ctr",
            ))
            cy_cur += stat_h
        cy_cur += 200000
        shapes.append(_shape_text_box(
            _nid(), "StatementTitle", box_x, cy_cur, box_w, stmt_h,
            [{"text": stmt_str, "size_pt": stmt_pt, "bold": True, "color": fg_main, "align": "ctr", "space_after_pt": 0, "line_spacing": 1.32}],
            margin_emu=0, valign="ctr",
        ))
        cy_cur += stmt_h + 220000
        shapes.append(_shape_rect(_nid(), "StatementRule", (SLIDE_W - 1200000) // 2, cy_cur, 1200000, 32000, fill_hex=fg_acc, pal=pal))
        if sub:
            cy_cur += 32000 + 220000
            shapes.append(_shape_text_box(
                _nid(), "StatementSub", box_x, cy_cur, box_w, sub_h,
                [{"text": sub, "size_pt": 14.5, "bold": False, "color": fg_muted, "align": "ctr", "space_after_pt": 0, "line_spacing": 1.45}],
                margin_emu=0, valign="ctr",
            ))

        # Quiet bottom rule + footer (strip auto_cites into footer, never cover clutter)
        shapes.append(_shape_rect(_nid(), "StmtFootDivider", mx, 6220000, cw, 12700, fill_hex=line_col, pal=pal))
        if auto_cites:
            shapes.append(_shape_text_box(
                _nid(), "FooterCite", mx, 6310000, 9600000, 300000,
                [{"text": "事实依据：" + " ".join(auto_cites), "size_pt": 9.5, "bold": False, "color": fg_muted, "space_after_pt": 0, "line_spacing": 1.1}],
                margin_emu=0, valign="ctr",
            ))
        shapes.append(_shape_text_box(
            _nid(), "PageNum", SLIDE_W - mx - 1100000, 6310000, 1100000, 300000,
            [{"text": f"{slide_idx:02d} / {total_slides:02d}", "size_pt": 10, "bold": True, "color": fg_muted, "align": "r", "space_after_pt": 0, "line_spacing": 1.1}],
            margin_emu=0, valign="ctr",
        ))

    else:
        # Clean consistent content master header + 1px hairline motif
        skin = pal.get("skin", "")
        raw_kicker = _txt(sl.get("kicker") or f"SECTION {slide_idx:02d}")
        if skin == "dashi_atlas":
            kicker = f"[{slide_idx:02d}] {raw_kicker} _"
        elif skin == "dashi_cobalt":
            kicker = f"{slide_idx:02d}  ──  {raw_kicker}"
        else:
            kicker = raw_kicker
        kdot_col = pal.get("accent_vivid", pal["accent"])
        shapes.append(_shape_rect(_nid(), "KickerDot", mx, 305000, 44000, 150000, fill_hex=kdot_col, pal=pal))
        shapes.append(_shape_text_box(
            _nid(), "Kicker", mx + 92000, 250000, 8200000, 260000,
            [{"text": kicker, "size_pt": 10.5, "bold": True, "color": pal["accent"], "space_after_pt": 0}],
            margin_emu=0, valign="ctr",
        ))
        title_str = _txt(sl.get("title", ""))
        title_w, title_pt, title_h = _content_title_layout(title_str, pal, cw)
        shapes.append(_shape_text_box(
            _nid(), "Title", mx, 500000, title_w, title_h,
            [{"text": title_str, "size_pt": title_pt, "bold": True, "color": pal["primary"], "line_spacing": 1.18, "space_after_pt": 0}],
            margin_emu=0, valign="ctr",
        ))
        shapes.append(_shape_rect(_nid(), "HeaderDivider", mx, 1215000, cw, 12700, fill_hex=pal["divider"], pal=pal))
        if skin == "dashi_cobalt":
            shapes.append(_shape_rect(_nid(), "HeaderDividerGlow", mx, 1210000, 1400000, 25400, fill_hex=pal["accent"], pal=pal))

        takeaway = _txt(sl.get("takeaway") or "")
        y_top = 1365000
        y_bottom = 5470000 if takeaway else 6120000
        avail_h = y_bottom - y_top

        if takeaway:
            ty = 5585000
            th = 520000
            shapes.append(_shape_rect(_nid(), "TakeawayBg", mx, ty, cw, th, fill_hex=pal["accent_soft"], rounded=True, adjust_val=12000, pal=pal))
            shapes.append(_shape_rect(_nid(), "TakeawayBar", mx, ty, 48000, th, fill_hex=pal["accent"], pal=pal))
            shapes.append(_shape_text_box(
                _nid(), "TakeawayText", mx + 120000, ty, cw - 180000, th,
                [_rich_bullet_para(takeaway, 12.5, pal, prefix_token="核心结论：", prefix_color=pal["accent"], space_after_pt=0, line_spacing=1.22)],
                margin_x=20000, margin_y=15000, valign="ctr",
            ))

        if layout == "overview_kpi":
            kpis = sl.get("kpis") or []
            bullets = sl.get("bullets") or []
            kpi_h = 0
            sum_h = 0
            sum_paras: List[Dict[str, Any]] = []
            kpi_paras_list: List[Tuple[List[Dict[str, Any]], str]] = []

            if kpis:
                gap = 0
                n_k = len(kpis)
                col_w = cw // n_k
                max_kpi_txt_h = 0
                for ki, kpi in enumerate(kpis):
                    top_col = pal["accent"] if ki % 2 == 0 else pal["primary"]
                    lbl = _txt(kpi.get("label", ""))
                    val_str = _txt(kpi.get("value", ""))
                    note = _txt(kpi.get("note", ""))
                    val_pt = _kpi_val_font_pt(val_str)
                    k_paras = [
                        {"text": lbl, "size_pt": 11.5, "bold": True, "color": pal["muted"], "align": "ctr", "space_after_pt": 6, "line_spacing": 1.2},
                        {"text": val_str, "size_pt": val_pt, "bold": True, "color": top_col, "align": "ctr", "space_after_pt": 7, "line_spacing": 1.1},
                    ]
                    if note:
                        k_paras.append({"text": note, "size_pt": 10.5, "bold": False, "color": pal["muted"], "align": "ctr", "space_after_pt": 0, "line_spacing": 1.32})
                    kpi_paras_list.append((k_paras, top_col))
                    max_kpi_txt_h = max(max_kpi_txt_h, _est_paras_height_emu(k_paras, max(400000, col_w - 260000)))
                kpi_h = _fit_box_height(max_kpi_txt_h + 360000, 1460000, 2100000 if not bullets else 1780000)

            if bullets:
                sum_paras = [
                    {"text": "本阶段核心进展与判断", "size_pt": 13.5, "bold": True, "color": pal["primary"], "space_after_pt": 10, "line_spacing": 1.2}
                ]
                for bi, b in enumerate(bullets, 1):
                    sum_paras.append(_rich_bullet_para(
                        _txt(b), 13.8, pal, prefix_token=f"{bi:02d}  ", prefix_color=pal["accent"], space_after_pt=9, line_spacing=1.35
                    ))
                est_sum_h = _est_paras_height_emu(sum_paras, cw - 420000) + 340000
                max_sum_h = avail_h - (kpi_h + 240000 if kpis else 0)
                sum_h = _fit_box_height(est_sum_h, min(1450000, max_sum_h), max_sum_h)

            mid_gap = 240000 if (kpis and bullets) else 0
            total_block_h = kpi_h + mid_gap + sum_h
            start_y = _golden_center_y(y_top, avail_h, total_block_h)

            if kpis:
                n_k = len(kpis)
                col_w = cw // n_k
                for ki, (k_paras, top_col) in enumerate(kpi_paras_list):
                    kx = mx + ki * col_w
                    dash_w = 420000
                    shapes.append(_shape_rect(_nid(), f"KPI_Dash_{ki+1}", kx + (col_w - dash_w) // 2, start_y + 40000, dash_w, 34000, fill_hex=top_col, pal=pal))
                    shapes.append(_shape_text_box(
                        _nid(), f"KPI_{ki+1}", kx + 100000, start_y + 100000, col_w - 200000, kpi_h - 140000,
                        k_paras, margin_x=40000, margin_y=40000, valign="ctr",
                    ))
                    if ki > 0:
                        shapes.append(_shape_rect(_nid(), f"KPI_Sep_{ki}", kx, start_y + 160000, 12700, kpi_h - 320000, fill_hex=pal["divider"], pal=pal))
                shapes.append(_shape_rect(_nid(), "KPI_BotHair", mx, start_y + kpi_h, cw, 12700, fill_hex=pal["divider"], pal=pal))

            if bullets:
                y_b = start_y + kpi_h + mid_gap
                shapes.append(_shape_rect(
                    _nid(), "OverviewSummaryBg", mx, y_b, cw, sum_h,
                    fill_hex=pal["surface_tint"], rounded=True, pal=pal, adjust_val=2500,
                ))
                shapes.append(_shape_rect(_nid(), "OverviewLeftBar", mx, y_b + 70000, 44000, sum_h - 140000, fill_hex=pal["primary"], pal=pal))
                shapes.append(_shape_text_box(
                    _nid(), "OverviewBullets", mx + 120000, y_b + 60000, cw - 200000, sum_h - 120000,
                    sum_paras, margin_x=110000, margin_y=90000, valign="ctr",
                ))

        elif layout == "project_cards":
            cards = sl.get("cards") or []
            if cards:
                gap = 220000
                n_c = len(cards)
                card_w = (cw - gap * (n_c - 1)) // n_c
                bar_colors = [pal["primary"], pal["accent"], pal["accent2"]]
                pt_sz = 12.5 if n_c == 3 else 13.5

                card_specs = []
                max_card_h = 0
                for ci, card in enumerate(cards):
                    top_col = bar_colors[ci % len(bar_colors)]
                    heading = _txt(card.get("heading", ""))
                    role_tag = _txt(card.get("role_tag") or "")
                    paras = [
                        _rich_bullet_para(_txt(pt), pt_sz, pal, prefix_token="▸ ", prefix_color=top_col, space_after_pt=9, line_spacing=1.35)
                        for pt in (card.get("points") or [])
                    ]
                    head_h = 420000 + (340000 if role_tag else 0) + 180000
                    body_need = _est_paras_height_emu(paras, max(400000, card_w - 320000)) + 260000
                    max_card_h = max(max_card_h, head_h + body_need + 180000)
                    card_specs.append((heading, role_tag, paras, top_col))

                card_h = _fit_box_height(max_card_h, min(2500000, avail_h), avail_h)
                cy0 = _golden_center_y(y_top, avail_h, card_h)

                for ci, (heading, role_tag, paras, top_col) in enumerate(card_specs):
                    cx_pos = mx + ci * (card_w + gap)
                    shapes.append(_shape_rect(
                        _nid(), f"CardBg_{ci+1}", cx_pos, cy0, card_w, card_h,
                        fill_hex=pal["surface"], border_hex=pal["border"], rounded=True, pal=pal, adjust_val=2500,
                    ))
                    shapes.append(_shape_rect(_nid(), f"CardTop_{ci+1}", cx_pos + 16000, cy0, card_w - 32000, 44000, fill_hex=top_col, pal=pal))
                    shapes.append(_shape_text_box(
                        _nid(), f"CardNum_{ci+1}", cx_pos + card_w - 760000, cy0 + 110000, 620000, 340000,
                        [{"text": f"{ci+1:02d}", "size_pt": 18, "bold": True, "color": pal["divider"], "align": "r", "space_after_pt": 0, "line_spacing": 1.0}],
                        margin_emu=0, valign="t",
                    ))
                    shapes.append(_shape_text_box(
                        _nid(), f"CardTitle_{ci+1}", cx_pos + 160000, cy0 + 130000, card_w - 780000, 420000,
                        [{"text": heading, "size_pt": 16, "bold": True, "color": pal["primary"], "space_after_pt": 0, "line_spacing": 1.2}],
                        margin_emu=0, valign="t",
                    ))
                    cur_y = cy0 + 575000
                    if role_tag:
                        pill_w = min(card_w - 320000, max(1250000, _visual_len(role_tag) * 76000 + 260000))
                        shapes.append(_shape_text_box(
                            _nid(), f"CardRole_{ci+1}", cx_pos + 160000, cur_y, pill_w, 260000,
                            [{"text": role_tag, "size_pt": 10.5, "bold": True, "color": pal["accent"], "align": "ctr", "space_after_pt": 0, "line_spacing": 1.0}],
                            fill_hex=pal["accent_soft"], rounded=True, margin_x=50000, margin_y=15000, valign="ctr", pal=pal,
                        ))
                        cur_y += 335000
                    shapes.append(_shape_rect(_nid(), f"CardSep_{ci+1}", cx_pos + 160000, cur_y, card_w - 320000, 12700, fill_hex=pal["divider"], pal=pal))
                    cur_y += 95000
                    shapes.append(_shape_text_box(
                        _nid(), f"CardBody_{ci+1}", cx_pos + 150000, cur_y, card_w - 300000, (cy0 + card_h) - cur_y - 100000,
                        paras, margin_x=10000, margin_y=10000, valign="t",
                    ))
            else:
                bullets = sl.get("bullets") or []
                paras = [
                    _rich_bullet_para(_txt(b), 14.2, pal, prefix_token=f"{bi:02d}  ", prefix_color=pal["accent"], space_after_pt=12, line_spacing=1.38)
                    for bi, b in enumerate(bullets, 1)
                ]
                panel_h = _fit_box_height(_est_paras_height_emu(paras, cw - 440000) + 380000, min(2000000, avail_h), avail_h)
                py0 = _golden_center_y(y_top, avail_h, panel_h)
                shapes.append(_shape_rect(
                    _nid(), "BodyPanelBg", mx, py0, cw, panel_h,
                    fill_hex=pal["surface_tint"], rounded=True, pal=pal, adjust_val=2500,
                ))
                shapes.append(_shape_rect(_nid(), "BodyPanelBar", mx, py0 + 70000, 44000, panel_h - 140000, fill_hex=pal["primary"], pal=pal))
                shapes.append(_shape_text_box(
                    _nid(), "BodyBullets", mx + 140000, py0 + 100000, cw - 280000, panel_h - 200000,
                    paras, margin_x=80000, margin_y=40000, valign="ctr",
                ))

        elif layout == "split_focus":
            lp = sl.get("left_panel") or {}
            items = sl.get("items") or []
            left_w = 3980000
            right_x = mx + left_w + 280000
            right_w = cw - left_w - 280000

            n_it = max(len(items), 1)
            row_gap = 150000
            max_row_cap = (avail_h - row_gap * (n_it - 1)) // n_it

            badge = _txt(lp.get("badge") or "")
            stat = _txt(lp.get("stat") or "")
            headline = _txt(lp.get("headline", ""))
            summary = _txt(lp.get("summary") or "")

            # Measure right rows compactly so left anchor & right rows share an optically centered height
            row_specs = []
            max_item_need = 760000
            for ii, it in enumerate(items):
                it_title = _txt(it.get("title", ""))
                tag = _txt(it.get("tag") or "")
                detail = _txt(it.get("detail") or "")
                d_para = _rich_bullet_para(detail, 12.5, pal, space_after_pt=0, line_spacing=1.35) if detail else None
                d_h = _est_paras_height_emu([d_para], right_w - 770000) if d_para else 0
                need_h = 460000 + d_h + 190000
                max_item_need = max(max_item_need, need_h)
                row_specs.append((it_title, tag, d_para))

            # Also consider left panel minimum height so left summary never clips
            left_inner_w = left_w - 440000
            head_h = max(460000, _est_paras_height_emu([{"text": headline, "size_pt": 20, "line_spacing": 1.24, "space_after_pt": 0}], left_inner_w) + 40000)
            sum_h = (_est_paras_height_emu([{"text": summary, "size_pt": 13, "line_spacing": 1.42, "space_after_pt": 0}], left_inner_w) + 60000) if summary else 0
            left_stack_h = (280000 if badge else 0) + (560000 if stat else 0) + head_h + 190000 + sum_h
            min_row_from_left = max(760000, (left_stack_h + 360000 - row_gap * (n_it - 1)) // n_it)

            row_h = _fit_box_height(max(max_item_need, min_row_from_left), min(820000, max_row_cap), max_row_cap)
            total_h = n_it * row_h + (n_it - 1) * row_gap
            sy0 = _golden_center_y(y_top, avail_h, total_h)

            # Left dark anchor panel + optically vertically centered inner stack
            shapes.append(_shape_rect(
                _nid(), "SplitAnchorBg", mx, sy0, left_w, total_h,
                fill_hex=pal["cover_bg"], rounded=True, pal=pal, adjust_val=3000,
            ))
            shapes.append(_shape_rect(_nid(), "SplitAnchorTop", mx + 16000, sy0, left_w - 32000, 48000, fill_hex=pal["cover_accent"], pal=pal))
            ay = _golden_center_y(sy0 + 80000, total_h - 140000, min(left_stack_h, total_h - 200000), optical_lift=0.03)
            if badge:
                shapes.append(_shape_text_box(
                    _nid(), "SplitBadge", mx + 220000, ay, left_inner_w, 240000,
                    [{"text": badge, "size_pt": 11, "bold": True, "color": pal["cover_accent"], "space_after_pt": 0, "line_spacing": 1.1}],
                    margin_emu=0, valign="ctr",
                ))
                ay += 280000
            if stat:
                stat_pt = _kpi_val_font_pt(stat)
                shapes.append(_shape_text_box(
                    _nid(), "SplitStat", mx + 220000, ay, left_inner_w, 520000,
                    [{"text": stat, "size_pt": stat_pt, "bold": True, "color": pal["cover_accent"], "space_after_pt": 0, "line_spacing": 1.08}],
                    margin_emu=0, valign="ctr",
                ))
                ay += 560000
            shapes.append(_shape_text_box(
                _nid(), "SplitHeadline", mx + 220000, ay, left_inner_w, head_h,
                [{"text": headline, "size_pt": 20, "bold": True, "color": pal["cover_text"], "space_after_pt": 0, "line_spacing": 1.24}],
                margin_emu=0, valign="t",
            ))
            ay += head_h + 70000
            shapes.append(_shape_rect(_nid(), "SplitAnchorRule", mx + 220000, ay, 1100000, 28000, fill_hex=pal["cover_accent"], pal=pal))
            ay += 120000
            if summary:
                shapes.append(_shape_text_box(
                    _nid(), "SplitSummary", mx + 220000, ay, left_inner_w, max(280000, (sy0 + total_h) - ay - 120000),
                    [{"text": summary, "size_pt": 13, "bold": False, "color": pal["cover_muted"], "space_after_pt": 0, "line_spacing": 1.42}],
                    margin_emu=0, valign="t",
                ))

            for ii, (it_title, tag, d_para) in enumerate(row_specs):
                ry = sy0 + ii * (row_h + row_gap)
                shapes.append(_shape_rect(
                    _nid(), f"SplitRowBg_{ii+1}", right_x, ry, right_w, row_h,
                    fill_hex=pal["surface"], border_hex=pal["border"], rounded=True, pal=pal, adjust_val=3000,
                ))
                shapes.append(_shape_text_box(
                    _nid(), f"SplitRowIdx_{ii+1}", right_x + 140000, ry + 115000, 360000, 320000,
                    [{"text": f"{ii+1:02d}", "size_pt": 13, "bold": True, "color": pal["accent"], "align": "ctr", "space_after_pt": 0, "line_spacing": 1.0}],
                    fill_hex=pal["accent_soft"], rounded=True, margin_emu=0, valign="ctr", pal=pal,
                ))
                title_w = right_w - 720000 - (1420000 if tag else 120000)
                shapes.append(_shape_text_box(
                    _nid(), f"SplitRowTitle_{ii+1}", right_x + 590000, ry + 110000, title_w, 330000,
                    [{"text": it_title, "size_pt": 15, "bold": True, "color": pal["primary"], "space_after_pt": 0, "line_spacing": 1.15}],
                    margin_emu=0, valign="ctr",
                ))
                if tag:
                    pill_w = min(1380000, max(960000, _visual_len(tag) * 68000 + 240000))
                    shapes.append(_shape_text_box(
                        _nid(), f"SplitRowTag_{ii+1}", right_x + right_w - pill_w - 150000, ry + 140000, pill_w, 260000,
                        [{"text": tag, "size_pt": 10, "bold": True, "color": pal["accent"], "align": "ctr", "space_after_pt": 0, "line_spacing": 1.0}],
                        fill_hex=pal["accent_soft"], rounded=True, margin_x=30000, margin_y=10000, valign="ctr", pal=pal,
                    ))
                if d_para:
                    shapes.append(_shape_text_box(
                        _nid(), f"SplitRowDetail_{ii+1}", right_x + 590000, ry + 445000, right_w - 740000, max(260000, row_h - 510000),
                        [d_para], margin_emu=0, valign="t",
                    ))

        elif layout == "timeline_steps":
            steps = sl.get("steps") or []
            n_st = len(steps)
            gap = 180000
            col_w = (cw - gap * (n_st - 1)) // n_st
            node_sz = 340000
            phase_h = 280000
            step_colors = [pal["primary"], pal["accent"], pal["accent2"], pal["primary"]]
            pt_sz = 11.5 if n_st >= 4 else 12.5

            step_specs = []
            max_card_need = 0
            for si, st in enumerate(steps):
                scol = step_colors[si % len(step_colors)]
                phase = _txt(st.get("phase") or f"阶段 {si+1}")
                status = _txt(st.get("status") or "")
                body_fg = _readable_fg(scol, pal["surface"], pal)
                paras = [
                    {"text": _txt(st.get("heading", "")), "size_pt": 15, "bold": True, "color": pal["primary"], "space_after_pt": 8, "line_spacing": 1.22}
                ]
                if status:
                    paras.append({"text": f"状态：{status}", "size_pt": 10.5, "bold": True, "color": body_fg, "space_after_pt": 8, "line_spacing": 1.15})
                pts = st.get("points") or ([st["detail"]] if st.get("detail") else [])
                for pt in pts:
                    paras.append(_rich_bullet_para(_txt(pt), pt_sz, pal, prefix_token="▸ ", prefix_color=body_fg, space_after_pt=7, line_spacing=1.32))
                need_h = _est_paras_height_emu(paras, max(360000, col_w - 280000)) + 280000
                max_card_need = max(max_card_need, need_h)
                step_specs.append((scol, phase, paras))

            head_track_h = phase_h + 120000 + node_sz + 170000
            max_card_cap = avail_h - head_track_h
            card_h = _fit_box_height(max_card_need, min(1850000, max_card_cap), max_card_cap)
            total_assembly_h = head_track_h + card_h
            ty0 = _golden_center_y(y_top, avail_h, total_assembly_h)
            track_y = ty0 + phase_h + 120000
            card_top = track_y + node_sz + 170000

            if n_st >= 2:
                x_start = mx + col_w // 2
                x_end = mx + (n_st - 1) * (col_w + gap) + col_w // 2
                shapes.append(_shape_rect(
                    _nid(), "TimelineTrack", x_start, track_y + node_sz // 2 - 12700, x_end - x_start, 25400,
                    fill_hex=pal["divider"], pal=pal,
                ))

            for si, (scol, phase, paras) in enumerate(step_specs):
                sx = mx + si * (col_w + gap)
                phase_fg = _readable_fg(scol, pal["surface_tint"], pal)
                shapes.append(_shape_text_box(
                    _nid(), f"StepPhase_{si+1}", sx + 80000, ty0, col_w - 160000, phase_h,
                    [{"text": phase, "size_pt": 11, "bold": True, "color": phase_fg, "align": "ctr", "space_after_pt": 0, "line_spacing": 1.1}],
                    fill_hex=pal["surface_tint"], rounded=True, margin_x=40000, margin_y=15000, valign="ctr", pal=pal,
                ))
                node_x = sx + (col_w - node_sz) // 2
                dark_ink = pal["cover_bg"] if _wcag_luminance(pal["cover_bg"]) < 0.05 else "0F172A"
                node_fg = _contrast_on(scol, dark_ink, "FFFFFF")
                shapes.append(_shape_text_box(
                    _nid(), f"StepNode_{si+1}", node_x, track_y, node_sz, node_sz,
                    [{"text": f"{si+1:02d}", "size_pt": 13, "bold": True, "color": node_fg, "align": "ctr", "space_after_pt": 0, "line_spacing": 1.0}],
                    fill_hex=scol, rounded=True, margin_emu=0, valign="ctr", pal=pal,
                ))
                shapes.append(_shape_rect(
                    _nid(), f"StepCardBg_{si+1}", sx, card_top, col_w, card_h,
                    fill_hex=pal["surface"], border_hex=pal["border"], rounded=True, pal=pal, adjust_val=2500,
                ))
                shapes.append(_shape_rect(_nid(), f"StepTopBar_{si+1}", sx + 15000, card_top, col_w - 30000, 44000, fill_hex=scol, pal=pal))
                shapes.append(_shape_text_box(
                    _nid(), f"StepBody_{si+1}", sx + 120000, card_top + 110000, col_w - 240000, card_h - 190000,
                    paras, margin_x=25000, margin_y=20000, valign="t",
                ))

        elif layout == "quadrant_grid":
            quads = sl.get("quadrants") or []
            col_gap = 220000
            n_rows = 2 if len(quads) > 2 else 1
            row_gap = 170000 if n_rows == 2 else 0
            q_w = (cw - col_gap) // 2
            max_q_h = (avail_h - row_gap * (n_rows - 1)) // n_rows
            q_colors = [pal["primary"], pal["accent"], pal["accent2"], pal["warn_accent"]]
            body_y_off = 605000 if n_rows == 2 else 700000

            q_specs = []
            max_q_need = 0
            for qi, q in enumerate(quads):
                qcol = q_colors[qi % len(q_colors)]
                qtag = _txt(q.get("tag") or f"板块 {qi+1:02d}")
                metric = _txt(q.get("metric") or "")
                heading = _txt(q.get("heading", ""))
                pts = q.get("points") or ([q["detail"]] if q.get("detail") else [])
                clean_pts = [_txt(pt) for pt in pts]
                paras_probe = [
                    _rich_bullet_para(pt, 11.5 if n_rows == 2 else 12.5, pal, prefix_token="▸ ", prefix_color=qcol, space_after_pt=4.5, line_spacing=1.25)
                    for pt in clean_pts
                ]
                need_q_h = body_y_off + _est_paras_height_emu(paras_probe, q_w - 300000) + 180000
                max_q_need = max(max_q_need, need_q_h)
                q_specs.append((qcol, qtag, metric, heading, clean_pts))

            q_h = _fit_box_height(max_q_need, min(1620000, max_q_h), max_q_h)
            total_grid_h = n_rows * q_h + (n_rows - 1) * row_gap
            gy0 = _golden_center_y(y_top, avail_h, total_grid_h)
            body_h = q_h - body_y_off - 75000
            body_h_pt = body_h / 12700.0

            for qi, (qcol, qtag, metric, heading, clean_pts) in enumerate(q_specs):
                row_i, col_i = divmod(qi, 2)
                qx = mx + col_i * (q_w + col_gap)
                qy = gy0 + row_i * (q_h + row_gap)
                shapes.append(_shape_rect(
                    _nid(), f"QuadBg_{qi+1}", qx, qy, q_w, q_h,
                    fill_hex=pal["surface"], border_hex=pal["border"], rounded=True, pal=pal, adjust_val=2500,
                ))
                shapes.append(_shape_rect(_nid(), f"QuadBar_{qi+1}", qx, qy + 50000, 44000, q_h - 100000, fill_hex=qcol, pal=pal))
                tag_y = qy + (72000 if n_rows == 2 else 95000)
                met_y = qy + (64000 if n_rows == 2 else 85000)
                ttl_y = qy + (280000 if n_rows == 2 else 340000)
                tag_fg = _readable_fg(qcol, pal["surface"], pal)
                shapes.append(_shape_text_box(
                    _nid(), f"QuadTag_{qi+1}", qx + 150000, tag_y, q_w - 1900000, 220000,
                    [{"text": qtag, "size_pt": 10.5, "bold": True, "color": tag_fg, "space_after_pt": 0, "line_spacing": 1.1}],
                    margin_emu=0, valign="ctr",
                ))
                if metric:
                    shapes.append(_shape_text_box(
                        _nid(), f"QuadMetric_{qi+1}", qx + q_w - 1720000, met_y, 1540000, 250000,
                        [{"text": metric, "size_pt": 13.0, "bold": True, "color": tag_fg, "align": "r", "space_after_pt": 0, "line_spacing": 1.0}],
                        margin_emu=0, valign="ctr",
                    ))
                shapes.append(_shape_text_box(
                    _nid(), f"QuadTitle_{qi+1}", qx + 150000, ttl_y, q_w - 300000, 310000,
                    [{"text": heading, "size_pt": 14.5 if n_rows == 2 else 15.5, "bold": True, "color": pal["primary"], "space_after_pt": 0, "line_spacing": 1.15}],
                    margin_emu=0, valign="t",
                ))
                q_pt, q_sp, q_ls = (12.2, 6.0, 1.28) if n_rows == 1 else (11.5, 4.5, 1.25)
                if n_rows == 2:
                    est_115 = sum(max(1, (int(_visual_len(p) + 3) + 57) // 58) for p in clean_pts)
                    if est_115 * 11.5 * 1.25 + max(0, len(clean_pts) - 1) * 4.5 > body_h_pt * 0.85:
                        q_pt, q_sp, q_ls = 10.5, 3.0, 1.18
                    est_105 = sum(max(1, (int(_visual_len(p) + 3) + 63) // 64) for p in clean_pts)
                    if est_105 * 10.5 * 1.18 + max(0, len(clean_pts) - 1) * 3.0 > body_h_pt * 0.88:
                        q_pt, q_sp, q_ls = 9.8, 2.2, 1.14
                paras = [
                    _rich_bullet_para(pt, q_pt, pal, prefix_token="▸ ", prefix_color=qcol, space_after_pt=q_sp, line_spacing=q_ls)
                    for pt in clean_pts
                ]
                shapes.append(_shape_text_box(
                    _nid(), f"QuadBody_{qi+1}", qx + 150000, qy + body_y_off, q_w - 300000, body_h,
                    paras, margin_emu=0, valign="t",
                ))

        elif layout == "ledger_list":
            items = sl.get("items") or []
            left_col_w = 3100000
            right_x = mx + left_col_w + 260000
            right_w = cw - left_col_w - 260000
            row_specs = []
            row_heights: List[int] = []
            for ii, it in enumerate(items, 1):
                lbl = _txt(it.get("label") or it.get("title") or "")
                met = _txt(it.get("metric") or "")
                dtl = _txt(it.get("detail") or "")
                l_paras = [
                    {"text": f"{ii:02d}  {lbl}", "size_pt": 14.5, "bold": True, "color": pal["primary"], "space_after_pt": 3 if met else 0, "line_spacing": 1.2}
                ]
                if met:
                    l_paras.append({"text": met, "size_pt": 12.0, "bold": True, "color": pal["accent"], "space_after_pt": 0, "line_spacing": 1.15})
                r_paras = [_rich_bullet_para(dtl, 13.5, pal, space_after_pt=0, line_spacing=1.35)] if dtl else [
                    {"text": "", "size_pt": 13.5, "color": pal["text"], "space_after_pt": 0}
                ]
                need_h = max(_est_paras_height_emu(l_paras, left_col_w - 100000), _est_paras_height_emu(r_paras, right_w)) + 260000
                row_heights.append(max(620000, need_h))
                row_specs.append((l_paras, r_paras))

            tot_h = sum(row_heights)
            if tot_h > avail_h and tot_h > 0:
                sc = avail_h / float(tot_h)
                row_heights = [max(500000, int(h * sc)) for h in row_heights]
                tot_h = sum(row_heights)

            ly = _golden_center_y(y_top, avail_h, tot_h)
            for ii, ((l_paras, r_paras), rh) in enumerate(zip(row_specs, row_heights)):
                shapes.append(_shape_rect(_nid(), f"LedgerHairTop_{ii+1}", mx, ly, cw, 12700, fill_hex=pal["divider"], pal=pal))
                shapes.append(_shape_text_box(
                    _nid(), f"LedgerLeft_{ii+1}", mx + 60000, ly + 50000, left_col_w - 100000, rh - 100000,
                    l_paras, margin_emu=0, valign="ctr",
                ))
                shapes.append(_shape_text_box(
                    _nid(), f"LedgerRight_{ii+1}", right_x, ly + 50000, right_w - 40000, rh - 100000,
                    r_paras, margin_emu=0, valign="ctr",
                ))
                ly += rh
            shapes.append(_shape_rect(_nid(), "LedgerHairBot", mx, ly, cw, 12700, fill_hex=pal["divider"], pal=pal))

        elif layout == "data_chart":
            chart_w = 6580000
            side_x = mx + chart_w + 240000
            side_w = cw - chart_w - 240000
            panel_h = min(avail_h, 4380000)
            dy0 = _golden_center_y(y_top, avail_h, panel_h)

            shapes.append(_shape_rect(
                _nid(), "ChartCardBg", mx, dy0, chart_w, panel_h,
                fill_hex=pal["surface"], border_hex=pal["border"], rounded=True, pal=pal, adjust_val=2500,
            ))
            if chart_rel_id:
                shapes.append(_chart_graphic_frame(
                    _nid(), "MetricChart", chart_rel_id, mx + 120000, dy0 + 120000, chart_w - 240000, panel_h - 240000
                ))
            shapes.append(_shape_rect(
                _nid(), "ChartSideBg", side_x, dy0, side_w, panel_h,
                fill_hex=pal["surface_tint"], rounded=True, pal=pal, adjust_val=2500,
            ))
            shapes.append(_shape_rect(_nid(), "ChartSideTop", side_x + 16000, dy0, side_w - 32000, 44000, fill_hex=pal["accent"], pal=pal))
            bullets = sl.get("bullets") or []
            paras: List[Dict[str, Any]] = []
            h_stat = _txt(sl.get("highlight_stat") or "")
            h_lbl = _txt(sl.get("highlight_label") or "")
            if h_stat:
                paras.append({"text": h_stat, "size_pt": _kpi_val_font_pt(h_stat), "bold": True, "color": pal["accent"], "space_after_pt": 2, "line_spacing": 1.1})
                if h_lbl:
                    paras.append({"text": h_lbl, "size_pt": 11, "bold": True, "color": pal["muted"], "space_after_pt": 12, "line_spacing": 1.2})
            paras.append({"text": "关键口径与结论", "size_pt": 14.5, "bold": True, "color": pal["primary"], "space_after_pt": 10, "line_spacing": 1.2})
            for bi, b in enumerate(bullets, 1):
                paras.append(_rich_bullet_para(_txt(b), 13.0, pal, prefix_token=f"{bi:02d}  ", prefix_color=pal["accent"], space_after_pt=10, line_spacing=1.35))
            est_side_h = _est_paras_height_emu(paras, side_w - 320000)
            side_valign = "ctr" if est_side_h < (panel_h - 280000) * 0.80 else "t"
            shapes.append(_shape_text_box(
                _nid(), "ChartTakeaways", side_x + 120000, dy0 + 130000, side_w - 240000, panel_h - 260000,
                paras, margin_x=40000, margin_y=40000, valign=side_valign,
            ))

        elif layout == "comparison_table":
            tbl = sl.get("table") or {}
            clean_headers = [_txt(h) for h in (tbl.get("headers") or [])]
            clean_rows = [[_txt(c) for c in (r or [])] for r in (tbl.get("rows") or [])]
            r_heights = _table_row_heights(clean_headers, clean_rows, cw, avail_h)
            tbl_h = sum(r_heights)
            ty0 = _golden_center_y(y_top, avail_h, tbl_h)
            shapes.append(_table_graphic_frame(
                _nid(), "DataTable", mx, ty0, cw, tbl_h,
                clean_headers, clean_rows, pal, row_heights=r_heights,
            ))

        elif layout == "reflection_plan":
            lb = sl.get("left_block") or {"heading": "真实不足与复盘", "items": sl.get("bullets") or []}
            rb = sl.get("right_block") or {"heading": "下阶段重点规划", "items": []}
            col_w = (cw - 320000) // 2
            rx = mx + col_w + 320000

            warn_fg = _readable_fg(pal["warn_accent"], pal["warn_soft"], pal)
            l_paras = [
                {"text": "复盘视角 · 短板与卡点", "size_pt": 10.5, "bold": True, "color": warn_fg, "space_after_pt": 4, "line_spacing": 1.1},
                {"text": _txt(lb.get("heading", "")), "size_pt": 17.5, "bold": True, "color": pal["primary"], "space_after_pt": 14, "line_spacing": 1.2},
            ]
            for ii, it in enumerate(lb.get("items") or [], 1):
                l_paras.append(_rich_bullet_para(_txt(it), 13.5, pal, prefix_token=f"{ii:02d}  ", prefix_color=warn_fg, space_after_pt=12, line_spacing=1.38))

            act_fg = _readable_fg(pal["accent"], pal["surface"], pal)
            r_paras = [
                {"text": "行动视角 · 收口与落地", "size_pt": 10.5, "bold": True, "color": act_fg, "space_after_pt": 4, "line_spacing": 1.1},
                {"text": _txt(rb.get("heading", "")), "size_pt": 17.5, "bold": True, "color": pal["primary"], "space_after_pt": 14, "line_spacing": 1.2},
            ]
            for ii, it in enumerate(rb.get("items") or [], 1):
                r_paras.append(_rich_bullet_para(_txt(it), 13.5, pal, prefix_token=f"{ii:02d}  ", prefix_color=act_fg, space_after_pt=12, line_spacing=1.38))

            need_col_h = max(
                _est_paras_height_emu(l_paras, col_w - 380000),
                _est_paras_height_emu(r_paras, col_w - 380000),
            ) + 680000
            col_h = _fit_box_height(need_col_h, min(2600000, avail_h), avail_h)
            ry0 = _golden_center_y(y_top, avail_h, col_h)

            shapes.append(_shape_rect(
                _nid(), "ReflectBg_1", mx, ry0, col_w, col_h,
                fill_hex=pal["warn_soft"], border_hex=pal["border"], rounded=True, pal=pal, adjust_val=2500,
            ))
            shapes.append(_shape_rect(_nid(), "ReflectTop_1", mx + 16000, ry0, col_w - 32000, 44000, fill_hex=pal["warn_accent"], pal=pal))
            shapes.append(_shape_text_box(
                _nid(), "ReflectBlock_1", mx + 140000, ry0 + 120000, col_w - 280000, col_h - 240000,
                l_paras, margin_x=40000, margin_y=30000, valign="t",
            ))

            shapes.append(_shape_text_box(
                _nid(), "ReflectArrow", mx + col_w + 30000, ry0 + col_h // 2 - 130000, 260000, 260000,
                [{"text": "→", "size_pt": 16, "bold": True, "color": pal["accent"], "align": "ctr", "space_after_pt": 0, "line_spacing": 1.0}],
                fill_hex=pal["accent_soft"], rounded=True, margin_emu=0, valign="ctr", pal=pal,
            ))

            shapes.append(_shape_rect(
                _nid(), "ReflectBg_2", rx, ry0, col_w, col_h,
                fill_hex=pal["surface"], border_hex=pal["border"], rounded=True, pal=pal, adjust_val=2500,
            ))
            shapes.append(_shape_rect(_nid(), "ReflectTop_2", rx + 16000, ry0, col_w - 32000, 44000, fill_hex=pal["accent"], pal=pal))
            shapes.append(_shape_text_box(
                _nid(), "ReflectBlock_2", rx + 140000, ry0 + 120000, col_w - 280000, col_h - 240000,
                r_paras, margin_x=40000, margin_y=30000, valign="t",
            ))

        # Fixed bottom footer on content slides only (reserve space right of FooterCite for optional theme barcode)
        if auto_cites:
            shapes.append(_shape_text_box(
                _nid(), "FooterCite", mx, 6320000, 8800000, 320000,
                [{"text": "事实依据：" + " ".join(auto_cites), "size_pt": 9.5, "bold": False, "color": pal["muted"], "space_after_pt": 0, "line_spacing": 1.1}],
                margin_emu=0, valign="ctr",
            ))
        shapes.append(_shape_text_box(
            _nid(), "PageNum", SLIDE_W - mx - 1100000, 6320000, 1100000, 320000,
            [{"text": f"{slide_idx:02d} / {total_slides:02d}", "size_pt": 10, "bold": True, "color": pal["muted"], "align": "r", "space_after_pt": 0, "line_spacing": 1.1}],
            margin_emu=0, valign="ctr",
        ))

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        f'<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="{bg_hex}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
        '<p:spTree>'
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        f'{"".join(shapes)}'
        '</p:spTree></p:cSld>'
        '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'
    )


def _notes_slide_xml(notes_text: str) -> str:
    """Emit a Microsoft PowerPoint compliant notesSlide with sldImg + body placeholders and clrMapOvr."""
    paras = []
    for line in (notes_text or "").splitlines():
        sp_attr = ' xml:space="preserve"' if line != line.strip() else ""
        paras.append(
            f'<a:p><a:r><a:rPr lang="zh-CN" altLang="en-US" sz="1200"/>'
            f'<a:t{sp_attr}>{xml_escape(line)}</a:t></a:r></a:p>'
        )
    if not paras:
        paras.append('<a:p><a:endParaRPr lang="zh-CN" altLang="en-US"/></a:p>')
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:cSld><p:spTree>'
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/>'
        '<p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr>'
        '<p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>'
        '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/>'
        '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
        '<p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/>'
        f'<p:txBody><a:bodyPr/><a:lstStyle/>{"".join(paras)}</p:txBody></p:sp>'
        '</p:spTree></p:cSld>'
        '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>'
    )


def _lvl_ppr_list(sz: int = 1800, base_indent: int = 457200, clr_val: str = "tx1", typeface: str = "+mn") -> str:
    lvls: List[str] = []
    for lv in range(1, 10):
        mar_l = (lv - 1) * base_indent
        lvls.append(
            f'<a:lvl{lv}pPr marL="{mar_l}" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1">'
            f'<a:defRPr sz="{sz}" kern="1200"><a:solidFill><a:schemeClr val="{clr_val}"/></a:solidFill>'
            f'<a:latin typeface="{typeface}-lt"/><a:ea typeface="{typeface}-ea"/><a:cs typeface="{typeface}-cs"/></a:defRPr>'
            f'</a:lvl{lv}pPr>'
        )
    return "".join(lvls)


def _theme_xml(pal: Dict[str, str], name: str = "WangLaosiTheme") -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="{xml_escape(name)}">'
        '<a:themeElements><a:clrScheme name="WangLaosi">'
        f'<a:dk1><a:srgbClr val="{pal["text"]}"/></a:dk1><a:lt1><a:srgbClr val="{pal["bg"]}"/></a:lt1>'
        f'<a:dk2><a:srgbClr val="{pal["primary"]}"/></a:dk2><a:lt2><a:srgbClr val="{pal["surface"]}"/></a:lt2>'
        f'<a:accent1><a:srgbClr val="{pal["accent"]}"/></a:accent1><a:accent2><a:srgbClr val="{pal["primary"]}"/></a:accent2>'
        f'<a:accent3><a:srgbClr val="{pal["accent2"]}"/></a:accent3><a:accent4><a:srgbClr val="{pal["warn_accent"]}"/></a:accent4>'
        '<a:accent5><a:srgbClr val="6366F1"/></a:accent5><a:accent6><a:srgbClr val="64748B"/></a:accent6>'
        f'<a:hlink><a:srgbClr val="{pal["accent"]}"/></a:hlink><a:folHlink><a:srgbClr val="{pal["muted"]}"/></a:folHlink>'
        '</a:clrScheme>'
        '<a:fontScheme name="WangLaosiFonts">'
        f'<a:majorFont><a:latin typeface="{FONT_LATIN}"/><a:ea typeface="{FONT_EA}"/><a:cs typeface=""/></a:majorFont>'
        f'<a:minorFont><a:latin typeface="{FONT_LATIN}"/><a:ea typeface="{FONT_EA}"/><a:cs typeface=""/></a:minorFont>'
        '</a:fontScheme>'
        '<a:fmtScheme name="WangLaosiFmt">'
        '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
        '<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
        '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
        '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>'
        '</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>'
    )


def _notes_theme_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="NotesTheme">'
        '<a:themeElements><a:clrScheme name="Office">'
        '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
        '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
        '<a:dk2><a:srgbClr val="1E293B"/></a:dk2><a:lt2><a:srgbClr val="F8FAFC"/></a:lt2>'
        '<a:accent1><a:srgbClr val="2563EB"/></a:accent1><a:accent2><a:srgbClr val="0D9488"/></a:accent2>'
        '<a:accent3><a:srgbClr val="D97706"/></a:accent3><a:accent4><a:srgbClr val="6366F1"/></a:accent4>'
        '<a:accent5><a:srgbClr val="475569"/></a:accent5><a:accent6><a:srgbClr val="64748B"/></a:accent6>'
        '<a:hlink><a:srgbClr val="2563EB"/></a:hlink><a:folHlink><a:srgbClr val="475569"/></a:folHlink>'
        '</a:clrScheme>'
        '<a:fontScheme name="Office">'
        f'<a:majorFont><a:latin typeface="{FONT_LATIN}"/><a:ea typeface="{FONT_EA}"/><a:cs typeface=""/></a:majorFont>'
        f'<a:minorFont><a:latin typeface="{FONT_LATIN}"/><a:ea typeface="{FONT_EA}"/><a:cs typeface=""/></a:minorFont>'
        '</a:fontScheme>'
        '<a:fmtScheme name="Office">'
        '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
        '<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
        '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
        '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>'
        '</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>'
    )


def _doc_app_xml(title: str, slide_titles: List[str], notes_count: int) -> str:
    n_slides = len(slide_titles)
    total_parts = 1 + n_slides
    titles_xml = '<vt:lpstr>WangLaosiTheme</vt:lpstr>' + "".join(
        f"<vt:lpstr>{xml_escape(t[:120] or f'幻灯片 {i}')}</vt:lpstr>" for i, t in enumerate(slide_titles, 1)
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
        'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
        '<TotalTime>0</TotalTime>'
        '<Application>Microsoft Macintosh PowerPoint</Application>'
        '<PresentationFormat>宽屏</PresentationFormat>'
        f'<Slides>{n_slides}</Slides><Notes>{notes_count}</Notes><HiddenSlides>0</HiddenSlides><MMClips>0</MMClips>'
        '<ScaleCrop>false</ScaleCrop>'
        '<HeadingPairs><vt:vector size="4" baseType="variant">'
        '<vt:variant><vt:lpstr>主题</vt:lpstr></vt:variant><vt:variant><vt:i4>1</vt:i4></vt:variant>'
        f'<vt:variant><vt:lpstr>幻灯片标题</vt:lpstr></vt:variant><vt:variant><vt:i4>{n_slides}</vt:i4></vt:variant>'
        '</vt:vector></HeadingPairs>'
        f'<TitlesOfParts><vt:vector size="{total_parts}" baseType="lpstr">{titles_xml}</vt:vector></TitlesOfParts>'
        '<Company></Company><LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc>'
        '<HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0000</AppVersion>'
        '</Properties>'
    )


def verify_ooxml_package(pptx_bytes: bytes) -> None:
    """Verify every XML part parses cleanly and every relationship target exists inside the archive."""
    with zipfile.ZipFile(io.BytesIO(pptx_bytes), "r") as zf:
        names = set(zf.namelist())
        for req in ("[Content_Types].xml", "_rels/.rels", "ppt/presentation.xml", "docProps/app.xml"):
            if req not in names:
                raise ValueError(f"OOXML_MISSING_PART: {req}")
        ct_root = ET.fromstring(zf.read("[Content_Types].xml"))
        for ov in ct_root:
            if ov.tag.endswith("}Override"):
                pname = ov.attrib.get("PartName", "").lstrip("/")
                if pname and pname not in names:
                    raise ValueError(f"OOXML_MISSING_OVERRIDE_TARGET: {pname}")
        for name in sorted(names):
            if name.endswith((".xml", ".rels")):
                root = ET.fromstring(zf.read(name))
                if name.endswith(".rels"):
                    if name == "_rels/.rels":
                        base_parts: List[str] = []
                    else:
                        dir_p = name.rsplit("/_rels/", 1)[0]
                        base_parts = [p for p in dir_p.split("/") if p]
                    for rel in root:
                        tgt = rel.attrib.get("Target", "")
                        if not tgt or rel.attrib.get("TargetMode") == "External":
                            continue
                        cur = list(base_parts)
                        for seg in tgt.split("/"):
                            if seg == "" or seg == ".":
                                continue
                            if seg == "..":
                                if not cur:
                                    raise ValueError(f"OOXML_REL_ESCAPES_ROOT: {name} -> {tgt}")
                                cur.pop()
                            else:
                                cur.append(seg)
                        resolved = "/".join(cur)
                        if resolved not in names:
                            raise ValueError(f"OOXML_BROKEN_REL: {name} -> {resolved}")


def build_pptx_bytes(deck: Dict[str, Any]) -> bytes:
    """Build deterministic, Microsoft PowerPoint compliant native editable .pptx bytes from validated deck.json."""
    theme_id = str(deck.get("theme", "dashi_research_light"))
    pal = THEMES[theme_id]
    meta = deck.get("meta") or {}
    title = str(meta.get("title") or deck["slides"][0].get("title") or "年度述职报告")

    overrides: List[Tuple[str, str]] = [
        ("/ppt/presentation.xml", "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"),
        ("/ppt/slideMasters/slideMaster1.xml", "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"),
        ("/ppt/slideLayouts/slideLayout1.xml", "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"),
        ("/ppt/notesMasters/notesMaster1.xml", "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"),
        ("/ppt/theme/theme1.xml", "application/vnd.openxmlformats-officedocument.theme+xml"),
        ("/ppt/theme/theme2.xml", "application/vnd.openxmlformats-officedocument.theme+xml"),
        ("/ppt/presProps.xml", "application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"),
        ("/ppt/viewProps.xml", "application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"),
        ("/ppt/tableStyles.xml", "application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"),
        ("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml"),
        ("/docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml"),
    ]

    pres_rels: List[str] = [
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>',
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster" Target="notesMasters/notesMaster1.xml"/>',
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>',
        '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>',
        '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>',
        '<Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>',
    ]
    next_pres_rid = 7
    sld_id_lst: List[str] = []
    slide_titles: List[str] = []
    chart_counter = 0
    notes_count = 0
    total_slides = len(deck["slides"])

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for s_idx, sl in enumerate(deck["slides"], 1):
            slide_titles.append(str(sl.get("title") or f"幻灯片 {s_idx}"))
            slide_rels = [
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
            ]
            next_s_rid = 2
            chart_rel_id: Optional[str] = None
            if sl.get("layout") == "data_chart" and isinstance(sl.get("chart"), dict):
                chart_counter += 1
                chart_rel_id = f"rId{next_s_rid}"
                next_s_rid += 1
                ch_obj = sl["chart"]
                sname_ch = str(ch_obj.get("series_name", ch_obj.get("unit") or "数值"))
                chart_part = f"ppt/charts/chart{chart_counter}.xml"
                emb_part = f"ppt/embeddings/Microsoft_Excel_Worksheet{chart_counter}.xlsx"
                _zip_writestr_det(
                    zf,
                    emb_part,
                    _embedded_chart_xlsx_bytes(sname_ch, [str(c) for c in (ch_obj.get("categories") or [])], list(ch_obj.get("values") or [])),
                )
                _zip_writestr_det(
                    zf,
                    f"ppt/charts/_rels/chart{chart_counter}.xml.rels",
                    (
                        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                        f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/Microsoft_Excel_Worksheet{chart_counter}.xlsx"/>'
                        '</Relationships>'
                    ).encode("utf-8"),
                )
                _zip_writestr_det(zf, chart_part, _chart_xml_bytes(ch_obj, pal, ext_data_rid="rId1"))
                overrides.append((f"/{chart_part}", "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"))
                slide_rels.append(
                    f'<Relationship Id="{chart_rel_id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart{chart_counter}.xml"/>'
                )

            notes_txt = str(sl.get("notes") or "").strip()
            if sl.get("layout") in ("cover", "section_divider"):
                raw_cites = [f"[{str(c).strip().strip('[]')}]" for c in (sl.get("citations") or []) if str(c).strip()]
                inline_cites = [f"[{fid}]" for fid in re.findall(r"\b(F-\d{3,})\b", json.dumps(sl, ensure_ascii=False))]
                c_list = list(dict.fromkeys(raw_cites + inline_cites))
                missing_c = [c for c in c_list if c not in notes_txt]
                if missing_c:
                    suffix = "事实依据：" + " ".join(missing_c)
                    notes_txt = f"{notes_txt}\n{suffix}".strip() if notes_txt else suffix
            if notes_txt:
                notes_count += 1
                notes_rid = f"rId{next_s_rid}"
                next_s_rid += 1
                notes_part = f"ppt/notesSlides/notesSlide{s_idx}.xml"
                notes_rels_part = f"ppt/notesSlides/_rels/notesSlide{s_idx}.xml.rels"
                _zip_writestr_det(zf, notes_part, _notes_slide_xml(notes_txt).encode("utf-8"))
                _zip_writestr_det(
                    zf,
                    notes_rels_part,
                    (
                        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                        f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide{s_idx}.xml"/>'
                        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster" Target="../notesMasters/notesMaster1.xml"/>'
                        '</Relationships>'
                    ).encode("utf-8"),
                )
                overrides.append((f"/{notes_part}", "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"))
                slide_rels.append(
                    f'<Relationship Id="{notes_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide{s_idx}.xml"/>'
                )

            slide_part = f"ppt/slides/slide{s_idx}.xml"
            _zip_writestr_det(zf, slide_part, _build_single_slide_xml(sl, s_idx, total_slides, pal, chart_rel_id).encode("utf-8"))
            _zip_writestr_det(
                zf,
                f"ppt/slides/_rels/slide{s_idx}.xml.rels",
                (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{"".join(slide_rels)}</Relationships>'
                ).encode("utf-8"),
            )
            overrides.append((f"/{slide_part}", "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"))

            prid = f"rId{next_pres_rid}"
            next_pres_rid += 1
            pres_rels.append(
                f'<Relationship Id="{prid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{s_idx}.xml"/>'
            )
            sld_id_lst.append(f'<p:sldId id="{255 + s_idx}" r:id="{prid}"/>')

        # Package root relationships + core & app properties
        _zip_writestr_det(
            zf,
            "_rels/.rels",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
                '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
                '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
                '</Relationships>'
            ).encode("utf-8"),
        )
        _zip_writestr_det(
            zf,
            "docProps/core.xml",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
                'xmlns:dc="http://purl.org/dc/elements/1.1/" '
                'xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
                f"<dc:title>{xml_escape(title)}</dc:title>"
                "<dc:creator>wanglaosi-yearend-ppt</dc:creator>"
                '<dcterms:created xsi:type="dcterms:W3CDTF">2026-01-01T00:00:00Z</dcterms:created>'
                '<dcterms:modified xsi:type="dcterms:W3CDTF">2026-01-01T00:00:00Z</dcterms:modified>'
                "</cp:coreProperties>"
            ).encode("utf-8"),
        )
        _zip_writestr_det(zf, "docProps/app.xml", _doc_app_xml(title, slide_titles, notes_count).encode("utf-8"))

        _zip_writestr_det(
            zf,
            "ppt/presentation.xml",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" firstSlideNum="1">'
                '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
                '<p:notesMasterIdLst><p:notesMasterId r:id="rId2"/></p:notesMasterIdLst>'
                f'<p:sldIdLst>{"".join(sld_id_lst)}</p:sldIdLst>'
                f'<p:sldSz cx="{SLIDE_W}" cy="{SLIDE_H}"/><p:notesSz cx="6858000" cy="9144000"/>'
                f'<p:defaultTextStyle><a:defPPr><a:defRPr lang="zh-CN" altLang="en-US"/></a:defPPr>{_lvl_ppr_list(1800, 457200)}</p:defaultTextStyle>'
                '</p:presentation>'
            ).encode("utf-8"),
        )
        _zip_writestr_det(
            zf,
            "ppt/_rels/presentation.xml.rels",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{"".join(pres_rels)}</Relationships>'
            ).encode("utf-8"),
        )
        _zip_writestr_det(zf, "ppt/theme/theme1.xml", _theme_xml(pal, "WangLaosiTheme").encode("utf-8"))
        _zip_writestr_det(zf, "ppt/theme/theme2.xml", _notes_theme_xml().encode("utf-8"))
        _zip_writestr_det(
            zf,
            "ppt/slideMasters/slideMaster1.xml",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
                '<p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>'
                '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>'
                '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
                '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
                '<p:hf sldNum="0" hdr="0" ftr="0" dt="0"/>'
                f'<p:txStyles><p:titleStyle>{_lvl_ppr_list(4000, 457200, typeface="+mj")}</p:titleStyle>'
                f'<p:bodyStyle>{_lvl_ppr_list(1800, 457200)}</p:bodyStyle>'
                f'<p:otherStyle>{_lvl_ppr_list(1600, 457200)}</p:otherStyle></p:txStyles>'
                '</p:sldMaster>'
            ).encode("utf-8"),
        )
        _zip_writestr_det(
            zf,
            "ppt/slideMasters/_rels/slideMaster1.xml.rels",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
                '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
                '</Relationships>'
            ).encode("utf-8"),
        )
        _zip_writestr_det(
            zf,
            "ppt/slideLayouts/slideLayout1.xml",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">'
                '<p:cSld name="Blank"><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>'
                '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>'
                '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>'
            ).encode("utf-8"),
        )
        _zip_writestr_det(
            zf,
            "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
                '</Relationships>'
            ).encode("utf-8"),
        )
        _zip_writestr_det(
            zf,
            "ppt/notesMasters/notesMaster1.xml",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<p:notesMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
                '<p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>'
                '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
                '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/>'
                '<p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr>'
                '<p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr>'
                '<p:spPr><a:xfrm><a:off x="685800" y="1143000"/><a:ext cx="5486400" cy="3086100"/></a:xfrm>'
                '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp>'
                '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/>'
                '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
                '<p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
                '<p:spPr><a:xfrm><a:off x="685800" y="4457700"/><a:ext cx="5486400" cy="4000500"/></a:xfrm>'
                '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
                '<p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"/>'
                '<a:lstStyle/><a:p><a:endParaRPr lang="zh-CN" altLang="en-US"/></a:p></p:txBody></p:sp>'
                '</p:spTree></p:cSld>'
                '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
                f'<p:notesStyle>{_lvl_ppr_list(1200, 457200)}</p:notesStyle>'
                '</p:notesMaster>'
            ).encode("utf-8"),
        )
        _zip_writestr_det(
            zf,
            "ppt/notesMasters/_rels/notesMaster1.xml.rels",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme2.xml"/>'
                '</Relationships>'
            ).encode("utf-8"),
        )
        _zip_writestr_det(
            zf,
            "ppt/presProps.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentationPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>'.encode("utf-8"),
        )
        _zip_writestr_det(
            zf,
            "ppt/viewProps.xml",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<p:viewPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" lastView="sldView">'
                '<p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94661"/></p:normalViewPr>'
                '<p:slideViewPr><p:cSldViewPr snapToGrid="0" snapToObjects="1"><p:cViewPr varScale="1">'
                '<p:scale><a:sx n="100" d="100"/><a:sy n="100" d="100"/></p:scale><p:origin x="0" y="0"/></p:cViewPr>'
                '<p:guideLst/></p:cSldViewPr></p:slideViewPr>'
                '<p:notesTextViewPr><p:cViewPr><p:scale><a:sx n="1" d="1"/><a:sy n="1" d="1"/></p:scale><p:origin x="0" y="0"/></p:cViewPr></p:notesTextViewPr>'
                '<p:gridSpacing cx="76200" cy="76200"/></p:viewPr>'
            ).encode("utf-8"),
        )
        _zip_writestr_det(
            zf,
            "ppt/tableStyles.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>'.encode("utf-8"),
        )
        ov_xml = "".join(f'<Override PartName="{p}" ContentType="{ct}"/>' for p, ct in overrides)
        _zip_writestr_det(
            zf,
            "[Content_Types].xml",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>'
                f"{ov_xml}</Types>"
            ).encode("utf-8"),
        )

    out_bytes = buf.getvalue()
    verify_ooxml_package(out_bytes)
    return out_bytes


def build_html_preview_bytes(deck: Dict[str, Any]) -> bytes:
    """Single-file offline HTML presenter preview consuming the exact same deck.json across all 12 layouts."""
    theme_id = str(deck.get("theme", "dashi_research_light"))
    pal = THEMES[theme_id]
    skin = pal.get("skin", "classic")
    dark_ink = pal["cover_bg"] if _wcag_luminance(pal["cover_bg"]) < 0.05 else "0F172A"
    on_primary = _contrast_on(pal["primary"], dark_ink, "FFFFFF")
    on_accent = _contrast_on(pal["accent"], dark_ink, "FFFFFF")
    on_accent2 = _contrast_on(pal["accent2"], dark_ink, "FFFFFF")
    on_warn = _contrast_on(pal["warn_accent"], dark_ink, "FFFFFF")
    accent_vivid = pal.get("accent_vivid", pal["accent"])
    meta = deck.get("meta") or {}
    title = _clean_display_text(meta.get("title") or deck["slides"][0].get("title") or "述职汇报预览")
    safe_deck_json = json.dumps(deck, ensure_ascii=False, sort_keys=True).replace("</", "<\\/")

    html_doc = f"""<!DOCTYPE html>
<html lang="zh-CN" data-skin="{html.escape(skin)}">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{html.escape(title)} · 汇报预览</title>
<style>
  :root {{
    --bg: #{pal["bg"]}; --surface: #{pal["surface"]}; --tint: #{pal["surface_tint"]};
    --accent-soft: #{pal["accent_soft"]}; --border: #{pal["border"]}; --divider: #{pal["divider"]};
    --primary: #{pal["primary"]}; --accent: #{pal["accent"]}; --accent-vivid: #{accent_vivid}; --accent2: #{pal["accent2"]};
    --on-primary: #{on_primary}; --on-accent: #{on_accent}; --on-accent2: #{on_accent2}; --on-warn: #{on_warn};
    --warn: #{pal["warn_accent"]}; --warn-soft: #{pal["warn_soft"]};
    --text: #{pal["text"]}; --muted: #{pal["muted"]};
    --cover-bg: #{pal["cover_bg"]}; --cover-panel: #{pal["cover_panel"]};
    --cover-text: #{pal["cover_text"]}; --cover-muted: #{pal["cover_muted"]}; --cover-accent: #{pal["cover_accent"]};
  }}
  * {{ box-sizing: border-box; }}
  body {{ margin: 0; font-family: -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif; background: #090d16; color: var(--text); height: 100vh; display: flex; flex-direction: column; }}
  .topbar {{ display: flex; justify-content: space-between; align-items: center; padding: 10px 20px; background: #111827; color: #e5e7eb; font-size: 13px; border-bottom: 1px solid #1f2937; }}
  .topbar button {{ background: #1f2937; color: #f9fafb; border: 1px solid #374151; border-radius: 6px; padding: 5px 12px; cursor: pointer; margin-left: 6px; }}
  .stage {{ flex: 1; display: flex; align-items: center; justify-content: center; padding: 20px; overflow: hidden; }}
  .slide {{ width: min(92vw, 1120px); aspect-ratio: 16 / 9; background: var(--bg); border-radius: 12px; box-shadow: 0 24px 60px rgba(0,0,0,0.45); padding: 26px 48px 22px; position: relative; overflow-y: auto; display: flex; flex-direction: column; }}
  html[data-skin="dashi_research"] .slide:not(.hero-dark)::after {{ content: ""; position: absolute; top: 18px; right: 48px; width: 128px; height: 4px; background: linear-gradient(90deg, var(--accent-soft) 0%, var(--accent-vivid) 100%); border-radius: 2px; }}
  html[data-skin="dashi_research"] .slide.hero-dark::after {{ content: ""; position: absolute; top: 0; right: 0; bottom: 0; width: 10px; background: var(--cover-accent); }}
  html[data-skin="dashi_atlas"] .slide {{ border: 1px solid var(--divider); background-image: linear-gradient(rgba(255,255,255,0.025) 1px, transparent 1px), linear-gradient(90deg, rgba(255,255,255,0.025) 1px, transparent 1px); background-size: 36px 36px; }}
  html[data-skin="dashi_atlas"] .slide::before {{ content: ""; position: absolute; top: 10px; left: 10px; width: 32px; height: 22px; border-top: 3px solid var(--accent); border-left: 3px solid var(--accent); pointer-events: none; }}
  html[data-skin="dashi_cobalt"] .slide {{ background-image: radial-gradient(circle at 88% 18%, rgba(74, 134, 255, 0.22), transparent 44%), radial-gradient(circle at 14% 86%, rgba(70, 227, 198, 0.12), transparent 42%); }}
  html[data-skin="dashi_cobalt"] .slide::before {{ content: ""; position: absolute; top: 18px; right: 48px; width: 28px; height: 28px; border-radius: 7px; background: linear-gradient(135deg, rgba(74,134,255,0.35), rgba(70,227,198,0.22)); border: 1px solid rgba(70,227,198,0.55); pointer-events: none; }}
  .slide.hero-dark {{ background-color: var(--cover-bg); color: var(--cover-text); justify-content: center; align-items: center; text-align: center; padding: 48px 72px; overflow: hidden; }}
  .slide.hero-light {{ background-color: var(--bg); color: var(--primary); justify-content: center; align-items: center; text-align: center; padding: 48px 72px; overflow: hidden; }}
  .hero-hair {{ position: absolute; left: 48px; right: 48px; height: 1px; background: var(--divider); opacity: 0.35; }}
  .hero-hair.top {{ top: 34px; }} .hero-hair.bot {{ bottom: 34px; }}
  .kicker {{ display: flex; align-items: center; gap: 8px; font-size: 11px; font-weight: 700; color: var(--accent); letter-spacing: 0.06em; margin-bottom: 6px; }}
  .kicker::before {{ content: ""; width: 4px; height: 12px; background: var(--accent-vivid); border-radius: 2px; }}
  .title {{ font-size: 25px; font-weight: 700; color: var(--primary); margin: 0; line-height: 1.25; padding-bottom: 11px; border-bottom: 1px solid var(--divider); }}
  .golden-zone {{ flex: 1; display: flex; flex-direction: column; justify-content: center; gap: 14px; padding: 10px 0 6px; }}
  .kpi-strip {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); border-bottom: 1px solid var(--divider); padding: 10px 0 16px; }}
  .kpi-cell {{ text-align: center; padding: 6px 14px; position: relative; }}
  .kpi-cell + .kpi-cell {{ border-left: 1px solid var(--divider); }}
  .kpi-dash {{ width: 38px; height: 3px; background: var(--accent-vivid); margin: 0 auto 10px; }}
  .kpi-val {{ font-size: 28px; font-weight: 800; color: var(--accent); margin: 6px 0; line-height: 1.15; }}
  .grid {{ display: grid; gap: 16px; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); }}
  .quad-grid {{ display: grid; gap: 14px; grid-template-columns: repeat(2, 1fr); }}
  .card {{ background: var(--surface); border: 1px solid var(--border); border-radius: 8px; padding: 16px 18px; position: relative; overflow: hidden; }}
  .card-top {{ position: absolute; top: 0; left: 0; right: 0; height: 3.5px; background: var(--accent-vivid); }}
  .card-left {{ position: absolute; top: 8px; bottom: 8px; left: 0; width: 3.5px; background: var(--accent-vivid); border-radius: 2px; }}
  .pill {{ display: inline-block; background: var(--accent-soft); color: var(--accent); font-size: 11px; font-weight: 700; padding: 3px 10px; border-radius: 999px; margin: 6px 0 8px; }}
  .summary-panel {{ background: var(--tint); border-radius: 8px; border-left: 4px solid var(--primary); padding: 14px 20px; line-height: 1.6; }}
  .split {{ display: grid; grid-template-columns: 0.36fr 0.64fr; gap: 18px; align-items: stretch; }}
  .split-anchor {{ background: var(--cover-bg); color: var(--cover-text); border-radius: 8px; padding: 22px; border-top: 4px solid var(--cover-accent); display: flex; flex-direction: column; justify-content: center; }}
  .split-row {{ background: var(--surface); border: 1px solid var(--border); border-radius: 8px; padding: 11px 15px; display: flex; gap: 12px; align-items: flex-start; }}
  .num-badge {{ background: var(--accent-soft); color: var(--accent); font-weight: 800; font-size: 12px; padding: 5px 8px; border-radius: 8px; flex-shrink: 0; }}
  .steps {{ display: grid; gap: 14px; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); }}
  .step-node {{ width: 30px; height: 30px; border-radius: 50%; background: var(--accent); color: var(--on-accent); font-weight: 800; font-size: 12px; display: flex; align-items: center; justify-content: center; margin: 8px auto; }}
  .ledger-row {{ display: grid; grid-template-columns: 0.30fr 0.70fr; gap: 18px; align-items: center; padding: 12px 6px; border-top: 1px solid var(--divider); }}
  .ledger-row:last-child {{ border-bottom: 1px solid var(--divider); }}
  .takeaway {{ background: var(--accent-soft); border-left: 4px solid var(--accent); border-radius: 8px; padding: 9px 14px; font-size: 13px; }}
  table {{ width: 100%; border-collapse: collapse; background: var(--surface); border-top: 2px solid var(--primary); border-bottom: 2px solid var(--primary); }}
  th, td {{ border-bottom: 1px solid var(--divider); border-left: none; border-right: none; padding: 10px 12px; text-align: left; font-size: 13px; }}
  th {{ background: var(--primary); color: var(--on-primary); }}
  ul {{ margin: 6px 0 0; padding-left: 18px; font-size: 13px; line-height: 1.58; }}
  li {{ margin-bottom: 4px; }}
  .footer {{ padding-top: 8px; font-size: 10.5px; color: var(--muted); display: flex; justify-content: space-between; align-items: center; gap: 12px; }}
  .skin-barcode {{ display: inline-flex; gap: 2px; align-items: center; height: 10px; }}
  .skin-barcode span {{ display: inline-block; width: 3px; height: 10px; border-radius: 1px; }}
  .presenter {{ display: none; position: fixed; inset: 44px 0 0 0; background: #0f172a; color: #f8fafc; padding: 20px; grid-template-columns: 1.2fr 1fr; gap: 20px; z-index: 20; }}
  .presenter.open {{ display: grid; }}
  .presenter .kicker {{ color: #93c5fd; }}
  .presenter .kicker::before {{ background: #60a5fa; }}
  .overview {{ display: none; position: fixed; inset: 44px 0 0 0; background: rgba(15,23,42,0.96); padding: 24px; grid-template-columns: repeat(auto-fill, minmax(240px, 1fr)); gap: 16px; overflow-y: auto; z-index: 30; }}
  .overview.open {{ display: grid; }}
  .thumb {{ background: var(--bg); color: var(--text); border: 2px solid var(--border); border-radius: 8px; padding: 14px; cursor: pointer; }}
</style>
</head>
<body>
<div class="topbar">
  <div><strong>{html.escape(title)}</strong> · <span id="counter">1 / 1</span></div>
  <div>
    <button onclick="prevSlide()">← 上一页</button>
    <button onclick="nextSlide()">下一页 →</button>
    <button onclick="toggleOverview()">宫格总览 (ESC)</button>
    <button onclick="togglePresenter()">演讲者模式 (P)</button>
  </div>
</div>
<div class="stage"><div id="slideBox" class="slide"></div></div>
<div id="presenter" class="presenter">
  <div class="card" style="background:#1e293b;border-color:#334155;color:#f8fafc;">
    <div class="kicker">演讲者计时 &amp; 当前页备注</div>
    <div id="timer" style="font-size:28px;font-weight:700;margin:8px 0;">00:00</div>
    <div id="notesBox" style="white-space:pre-wrap;line-height:1.8;font-size:15px;"></div>
  </div>
  <div class="card" style="background:#1e293b;border-color:#334155;color:#f8fafc;">
    <div class="kicker">下一页预览</div>
    <div id="nextPreview" style="font-size:18px;font-weight:700;margin-top:8px;"></div>
  </div>
</div>
<div id="overview" class="overview"></div>
<script>
const DECK = {safe_deck_json};
let idx = 0; let sec = 0; let timerStarted = false;
function esc(s) {{ return String(s ?? '').replace(/[&<>"]/g, c => ({{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}}[c])); }}
function stripF(s, bag) {{
  const raw = String(s ?? '');
  const re = /\\[(F-\\d{{3,}})\\]/g;
  let m; while ((m = re.exec(raw)) !== null) {{ if (bag && !bag.includes(m[1])) bag.push(m[1]); }}
  return raw.replace(/\\s*\\[(?:F-\\d{{3,}})\\]/g, '').replace(/[ \\t]+([，。；：、）\\)\\]])/g, '$1').trim();
}}
function leadHtml(s, bag) {{
  const t = stripF(s, bag);
  const m = t.match(/^([^：:\\n]{{2,18}})([：:])\\s*(.+)$/);
  if (!m) return esc(t);
  return '<strong style="color:var(--primary)">' + esc(m[1] + m[2]) + '</strong> ' + esc(m[3]);
}}
function renderSlide() {{
  const s = DECK.slides[idx];
  const box = document.getElementById('slideBox');
  const cites = Array.isArray(s.citations) ? [...s.citations] : [];
  const L = s.layout;
  const v = (s.variant || '').toLowerCase();
  document.getElementById('counter').textContent = (idx + 1) + ' / ' + DECK.slides.length;
  let inner = '';
  if (L === 'cover' || L === 'section_divider') {{
    const isLight = v === 'light';
    box.className = 'slide ' + (isLight ? 'hero-light' : 'hero-dark');
    inner += '<div class="hero-hair top"></div><div class="hero-hair bot"></div>';
    if (L === 'section_divider') {{
      const num = esc(stripF(s.section_num || String(idx + 1).padStart(2, '0'), cites));
      inner += '<div style="font-size:60px;font-weight:800;color:' + (isLight ? 'var(--accent)' : 'var(--cover-accent)') + ';line-height:1;">' + num + '</div>';
      inner += '<div style="font-size:12px;font-weight:700;letter-spacing:0.08em;color:' + (isLight ? 'var(--muted)' : 'var(--cover-muted)') + ';margin:10px 0 14px;">' + esc(stripF(s.kicker || 'SECTION FOCUS', cites)) + '</div>';
      inner += '<h1 style="font-size:34px;margin:0;line-height:1.25;max-width:82%;">' + esc(stripF(s.title, cites)) + '</h1>';
    }} else {{
      inner += '<div style="font-size:14px;font-weight:700;letter-spacing:0.08em;color:' + (isLight ? 'var(--accent)' : 'var(--cover-accent)') + ';margin-bottom:16px;">' + esc(stripF(s.kicker || '阶段工作述职汇报', cites)) + '</div>';
      inner += '<h1 style="font-size:40px;margin:0;line-height:1.25;max-width:84%;white-space:pre-line;">' + esc(stripF(s.title, cites)) + '</h1>';
    }}
    inner += '<div style="width:96px;height:3px;background:' + (isLight ? 'var(--accent)' : 'var(--cover-accent)') + ';margin:20px auto;"></div>';
    if (s.subtitle) inner += '<p style="font-size:16px;color:' + (isLight ? 'var(--muted)' : 'var(--cover-muted)') + ';max-width:78%;line-height:1.5;margin:0;">' + esc(stripF(s.subtitle, cites)) + '</p>';
  }} else if (L === 'statement') {{
    const isDark = v === 'dark';
    box.className = 'slide ' + (isDark ? 'hero-dark' : 'hero-light');
    inner += '<div style="flex:1;display:flex;flex-direction:column;justify-content:center;align-items:center;width:100%;">';
    inner += '<div style="font-size:12px;font-weight:700;letter-spacing:0.08em;color:' + (isDark ? 'var(--cover-accent)' : 'var(--accent)') + ';margin-bottom:14px;">' + esc(stripF(s.kicker || 'CORE CONCLUSION', cites)) + '</div>';
    if (s.highlight_stat) inner += '<div style="font-size:44px;font-weight:800;color:' + (isDark ? 'var(--cover-accent)' : 'var(--accent)') + ';margin-bottom:14px;">' + esc(stripF(s.highlight_stat, cites)) + '</div>';
    inner += '<h1 style="font-size:30px;margin:0;line-height:1.32;max-width:86%;">' + esc(stripF(s.quote || s.title, cites)) + '</h1>';
    inner += '<div style="width:96px;height:3px;background:' + (isDark ? 'var(--cover-accent)' : 'var(--accent)') + ';margin:20px auto;"></div>';
    if (s.subtitle) inner += '<p style="font-size:14.5px;color:' + (isDark ? 'var(--cover-muted)' : 'var(--muted)') + ';max-width:78%;line-height:1.5;margin:0;">' + esc(stripF(s.subtitle, cites)) + '</p>';
    inner += '</div>';
    inner += '<div class="footer" style="width:100%;border-top:1px solid ' + (isDark ? 'var(--cover-panel)' : 'var(--divider)') + ';color:' + (isDark ? 'var(--cover-muted)' : 'var(--muted)') + ';"><span>' + (cites.length ? '事实依据：' + esc(cites.join(' ')) : '') + '</span><span><strong>' + String(idx + 1).padStart(2, '0') + ' / ' + String(DECK.slides.length).padStart(2, '0') + '</strong></span></div>';
  }} else {{
    box.className = 'slide';
    const skinName = document.documentElement.getAttribute('data-skin') || 'classic';
    const rawK = stripF(s.kicker || ('SECTION ' + String(idx + 1).padStart(2, '0')), cites);
    const kTxt = skinName === 'dashi_atlas'
      ? ('[' + String(idx + 1).padStart(2, '0') + '] ' + rawK + ' _')
      : (skinName === 'dashi_cobalt' ? (String(idx + 1).padStart(2, '0') + '  ──  ' + rawK) : rawK);
    inner += '<div class="kicker">' + esc(kTxt) + '</div><h1 class="title">' + esc(stripF(s.title, cites)) + '</h1>';
    inner += '<div class="golden-zone">';
    if (s.kpis && s.kpis.length) {{
      inner += '<div class="kpi-strip">' + s.kpis.map(k => '<div class="kpi-cell"><div class="kpi-dash"></div><div style="font-size:12px;font-weight:700;color:var(--muted)">' + esc(stripF(k.label, cites)) + '</div><div class="kpi-val">' + esc(stripF(k.value, cites)) + '</div><div style="font-size:11px;color:var(--muted)">' + esc(stripF(k.note, cites)) + '</div></div>').join('') + '</div>';
    }}
    if (s.cards && s.cards.length) {{
      inner += '<div class="grid">' + s.cards.map((c, ci) => '<div class="card"><div class="card-top"></div><div style="display:flex;justify-content:space-between;align-items:center;"><div style="font-weight:700;font-size:16px;color:var(--primary)">' + esc(stripF(c.heading, cites)) + '</div><span style="font-size:18px;font-weight:800;color:var(--divider)">0' + (ci+1) + '</span></div>' + (c.role_tag ? '<div class="pill">' + esc(stripF(c.role_tag, cites)) + '</div>' : '') + '<ul>' + (c.points || []).map(p => '<li>' + leadHtml(p, cites) + '</li>').join('') + '</ul></div>').join('') + '</div>';
    }}
    if (L === 'split_focus' && s.left_panel) {{
      const lp = s.left_panel;
      inner += '<div class="split"><div class="split-anchor">' + (lp.badge ? '<div style="font-size:11px;font-weight:700;color:var(--cover-accent);margin-bottom:8px;">' + esc(stripF(lp.badge, cites)) + '</div>' : '') + (lp.stat ? '<div style="font-size:30px;font-weight:800;color:var(--cover-accent);margin-bottom:8px;">' + esc(stripF(lp.stat, cites)) + '</div>' : '') + '<div style="font-size:20px;font-weight:700;line-height:1.25;">' + esc(stripF(lp.headline, cites)) + '</div><div style="width:64px;height:2px;background:var(--cover-accent);margin:12px 0;"></div><div style="font-size:13px;color:var(--cover-muted);line-height:1.5;">' + esc(stripF(lp.summary || '', cites)) + '</div></div>';
      inner += '<div style="display:flex;flex-direction:column;gap:10px;justify-content:center;">' + (s.items || []).map((it, ii) => '<div class="split-row"><div class="num-badge">' + String(ii+1).padStart(2,'0') + '</div><div style="flex:1"><div style="display:flex;justify-content:space-between;align-items:center;"><strong style="font-size:15px;color:var(--primary)">' + esc(stripF(it.title, cites)) + '</strong>' + (it.tag ? '<span class="pill" style="margin:0">' + esc(stripF(it.tag, cites)) + '</span>' : '') + '</div><div style="font-size:12.5px;margin-top:4px;line-height:1.45;">' + leadHtml(it.detail || '', cites) + '</div></div></div>').join('') + '</div></div>';
    }}
    if (L === 'ledger_list' && s.items) {{
      inner += '<div>' + s.items.map((it, ii) => '<div class="ledger-row"><div><strong style="font-size:14.5px;color:var(--primary)"><span style="color:var(--accent);margin-right:8px;">' + String(ii+1).padStart(2,'0') + '</span>' + esc(stripF(it.label || it.title, cites)) + '</strong>' + (it.metric ? '<div style="font-size:12px;font-weight:700;color:var(--accent);margin-top:4px;">' + esc(stripF(it.metric, cites)) + '</div>' : '') + '</div><div style="font-size:13.5px;line-height:1.5;">' + leadHtml(it.detail || '', cites) + '</div></div>').join('') + '</div>';
    }}
    if (L === 'timeline_steps' && s.steps) {{
      const sCols = [
        ['var(--primary)', 'var(--on-primary)'],
        ['var(--accent)', 'var(--on-accent)'],
        ['var(--accent2)', 'var(--on-accent2)'],
        ['var(--primary)', 'var(--on-primary)']
      ];
      inner += '<div class="steps">' + s.steps.map((st, si) => {{
        const pair = sCols[si % sCols.length];
        return '<div style="display:flex;flex-direction:column;"><div style="text-align:center;font-size:11px;font-weight:700;color:var(--accent);background:var(--tint);padding:4px 8px;border-radius:999px;">' + esc(stripF(st.phase || ('阶段 ' + (si+1)), cites)) + '</div><div class="step-node" style="background:' + pair[0] + ';color:' + pair[1] + ';">' + String(si+1).padStart(2,'0') + '</div><div class="card" style="flex:1"><div class="card-top" style="background:' + pair[0] + ';"></div><div style="font-weight:700;font-size:15px;color:var(--primary);margin-bottom:6px;">' + esc(stripF(st.heading, cites)) + '</div>' + (st.status ? '<div style="font-size:11px;color:var(--accent);font-weight:700;margin-bottom:6px;">状态：' + esc(stripF(st.status, cites)) + '</div>' : '') + '<ul>' + ((st.points || (st.detail ? [st.detail] : [])).map(p => '<li>' + leadHtml(p, cites) + '</li>').join('')) + '</ul></div></div>';
      }}).join('') + '</div>';
    }}
    if (L === 'quadrant_grid' && s.quadrants) {{
      inner += '<div class="quad-grid">' + s.quadrants.map((q, qi) => '<div class="card" style="padding-left:20px;"><div class="card-left"></div><div style="display:flex;justify-content:space-between;align-items:center;"><span style="font-size:11px;font-weight:700;color:var(--accent)">' + esc(stripF(q.tag || ('板块 0' + (qi+1)), cites)) + '</span><span style="font-size:13px;font-weight:800;color:var(--accent)">' + esc(stripF(q.metric || '', cites)) + '</span></div><div style="font-weight:700;font-size:15px;color:var(--primary);margin:4px 0 6px;">' + esc(stripF(q.heading, cites)) + '</div><ul>' + ((q.points || (q.detail ? [q.detail] : [])).map(p => '<li>' + leadHtml(p, cites) + '</li>').join('')) + '</ul></div>').join('') + '</div>';
    }}
    if (s.chart && s.chart.categories) {{
      const maxV = Math.max(...s.chart.values.map(v => Math.abs(v)), 1);
      inner += '<div class="split" style="grid-template-columns:0.6fr 0.4fr;"><div class="card"><div class="card-top"></div><div style="font-weight:700;margin-bottom:10px;color:var(--primary)">' + esc(stripF(s.chart.title, cites)) + '</div>' + s.chart.categories.map((c, i) => '<div style="display:flex;align-items:center;gap:10px;margin:8px 0;"><div style="width:110px;font-size:12px;">' + esc(stripF(c, cites)) + '</div><div style="flex:1;background:var(--tint);border-radius:4px;"><div style="width:' + Math.max(6, Math.abs(s.chart.values[i]) / maxV * 100) + '%;background:var(--accent);color:var(--on-accent);padding:5px 8px;border-radius:4px;font-size:12px;font-weight:700;">' + s.chart.values[i] + ' ' + esc(s.chart.unit || '') + '</div></div></div>').join('') + '</div>';
      inner += '<div class="summary-panel" style="border-left:none;border-top:4px solid var(--accent);display:flex;flex-direction:column;justify-content:center;">' + (s.highlight_stat ? '<div class="kpi-val">' + esc(stripF(s.highlight_stat, cites)) + '</div><div style="font-size:11px;color:var(--muted);margin-bottom:10px;">' + esc(stripF(s.highlight_label || '', cites)) + '</div>' : '') + '<div style="font-weight:700;color:var(--primary);margin-bottom:6px;">关键口径与结论</div><ul>' + (s.bullets || []).map(b => '<li>' + leadHtml(b, cites) + '</li>').join('') + '</ul></div></div>';
    }} else if (s.bullets && s.bullets.length) {{
      inner += '<div class="summary-panel"><div style="font-weight:700;font-size:13.5px;color:var(--primary);margin-bottom:6px;">本阶段核心进展与判断</div><ul>' + s.bullets.map(b => '<li>' + leadHtml(b, cites) + '</li>').join('') + '</ul></div>';
    }}
    if (s.table && s.table.headers) {{
      inner += '<table><thead><tr>' + s.table.headers.map(h => '<th>' + esc(stripF(h, cites)) + '</th>').join('') + '</tr></thead><tbody>' + s.table.rows.map(r => '<tr>' + r.map((c, ci) => '<td style="' + (ci===0?'font-weight:700;color:var(--primary)':'') + '">' + esc(stripF(c, cites)) + '</td>').join('') + '</tr>').join('') + '</tbody></table>';
    }}
    if (s.left_block || s.right_block) {{
      inner += '<div class="grid">' + (s.left_block ? '<div class="card" style="background:var(--warn-soft);"><div class="card-top" style="background:var(--warn)"></div><div style="font-size:11px;font-weight:700;color:var(--warn)">复盘视角</div><div style="font-weight:700;font-size:17px;color:var(--primary);margin:4px 0 8px;">' + esc(stripF(s.left_block.heading, cites)) + '</div><ul>' + (s.left_block.items || []).map(i => '<li>' + leadHtml(i, cites) + '</li>').join('') + '</ul></div>' : '') + (s.right_block ? '<div class="card"><div class="card-top"></div><div style="font-size:11px;font-weight:700;color:var(--accent)">行动视角</div><div style="font-weight:700;font-size:17px;color:var(--primary);margin:4px 0 8px;">' + esc(stripF(s.right_block.heading, cites)) + '</div><ul>' + (s.right_block.items || []).map(i => '<li>' + leadHtml(i, cites) + '</li>').join('') + '</ul></div>' : '') + '</div>';
    }}
    inner += '</div>';
    if (s.takeaway) inner += '<div class="takeaway"><strong style="color:var(--accent)">核心结论：</strong>' + esc(stripF(s.takeaway, cites)) + '</div>';
    const bc = document.documentElement.getAttribute('data-skin') === 'dashi_research'
      ? '<span class="skin-barcode"><span style="background:#86D62B;width:5px"></span><span style="background:#34B24A"></span><span style="background:#D6D9CE"></span><span style="background:#EFA63A"></span><span style="background:#E8443B"></span><span style="background:#0E110B;width:5px"></span></span>'
      : '';
    inner += '<div class="footer"><span>' + (cites.length ? '事实依据：' + esc(cites.join(' ')) : '') + '</span><span style="display:inline-flex;align-items:center;gap:12px;">' + bc + '<strong>' + String(idx + 1).padStart(2, '0') + ' / ' + String(DECK.slides.length).padStart(2, '0') + '</strong></span></div>';
  }}
  box.innerHTML = inner;
  document.getElementById('notesBox').textContent = s.notes || '（本页暂无口播备注）';
  const nxt = DECK.slides[idx + 1];
  document.getElementById('nextPreview').textContent = nxt ? ((idx + 2) + '. ' + stripF(nxt.title || nxt.quote || '')) : '已是最后一页';
}}
function nextSlide() {{ if (idx < DECK.slides.length - 1) {{ idx++; renderSlide(); }} }}
function prevSlide() {{ if (idx > 0) {{ idx--; renderSlide(); }} }}
function togglePresenter() {{
  const el = document.getElementById('presenter');
  el.classList.toggle('open');
  if (!timerStarted) {{
    timerStarted = true;
    setInterval(() => {{ sec++; const m = String(Math.floor(sec/60)).padStart(2,'0'); const s = String(sec%60).padStart(2,'0'); document.getElementById('timer').textContent = m + ':' + s; }}, 1000);
  }}
}}
function toggleOverview() {{
  const ov = document.getElementById('overview');
  ov.innerHTML = DECK.slides.map((s, i) => '<div class="thumb" onclick="idx=' + i + ';toggleOverview();renderSlide();"><div style="font-size:11px;color:var(--accent)">P' + (i+1) + ' · ' + esc(s.layout) + '</div><div style="font-weight:700;margin-top:6px;">' + esc(s.title) + '</div></div>').join('');
  ov.classList.toggle('open');
}}
document.addEventListener('keydown', e => {{
  if (e.key === 'ArrowRight' || e.key === 'PageDown') nextSlide();
  else if (e.key === 'ArrowLeft' || e.key === 'PageUp') prevSlide();
  else if (e.key === 'p' || e.key === 'P') togglePresenter();
  else if (e.key === 'Escape') toggleOverview();
}});
renderSlide();
</script>
</body>
</html>
"""
    return html_doc.encode("utf-8")
