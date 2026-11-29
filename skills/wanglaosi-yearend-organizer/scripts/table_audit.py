#!/usr/bin/env python3
"""
Deterministic table audit & exact Decimal metric calculator for wanglaosi-yearend-organizer.

Supports .xlsx, legacy .xls (via vendored xlrd), and .csv:
- audit-table: detects missing vs zero cells, merged regions, duplicate subtotal rows,
  no-cache formulas, and mixed unit/basis cues.
- calc-metric: exact Decimal calculations (yoy, mom, pp, share, completion) tied back to
  file hash + cell coordinates + substituted arithmetic formula string.
"""

from __future__ import annotations

import argparse
import csv
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import io
import json
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import scan_and_extract as scanner  # noqa: E402
import workspace_guard as wg  # noqa: E402

SUBTOTAL_KEYWORDS = ("小计", "合计", "总计", "汇总", "subtotal", "grand total", "total")
BUDGET_KEYWORDS = ("预计", "预算", "目标", "计划", "估算", "budget", "target", "planned")
ACTUAL_KEYWORDS = ("实际", "实绩", "结算", "完成", "actual", "settled")


def _parse_cell_ref(cell_ref: str) -> Tuple[int, int]:
    m = re.match(r"^\$?([A-Za-z]{1,4})\$?(\d+)$", cell_ref.strip())
    if not m:
        raise ValueError(f"INVALID_CELL_REF: '{cell_ref}' (expected e.g. B3)")
    return int(m.group(2)), scanner._col_letters_to_index(m.group(1))


def _load_xlsx_grid_sheet(zf: zipfile.ZipFile, spath: str, shared: List[str], xf_formats: List[str], date1904: bool, budget: scanner.ZipBudget) -> Dict[str, Any]:
    sres = scanner._stream_xlsx_sheet(zf, spath, shared, xf_formats, date1904, budget, keep_rows=True)
    merged_ranges: List[str] = []
    info = zf.getinfo(spath)
    with zf.open(info, "r") as fh:
        for _, elem in ET.iterparse(fh, events=("end",)):
            if elem.tag.endswith("}mergeCell"):
                ref = elem.attrib.get("ref", "")
                if ref:
                    merged_ranges.append(ref)
            elif elem.tag.endswith("}worksheet"):
                elem.clear()
    rows = {rnum: cmap for rnum, cmap in sres["head_rows"]}
    return {
        "rows": rows,
        "merged_ranges": merged_ranges,
        "no_cache_formulas": sres["no_cache_formulas"],
        "secret_hits": sres["secret_hits"],
    }


def _load_structured_table(file_path: str, sheet_name: str = "") -> Dict[str, Any]:
    raw = scanner.read_target_bytes_multi_zip(file_path)
    fhash = scanner.sha256_bytes(raw)
    ext = Path(file_path.split("::")[-1]).suffix.lower()

    if ext == ".csv":
        txt, warn = scanner.decode_bytes(raw)
        if warn == "likely_binary_or_unrecognized_encoding":
            raise ValueError(f"CSV_DECODE_FAILED: {file_path}")
        secrets = scanner.detect_secret_signals(txt)
        rows: Dict[int, Dict[int, str]] = {}
        cell_lines: Dict[int, Dict[int, int]] = {}
        raw_norm = txt.lstrip("\ufeff").replace("\r\n", "\n").replace("\r", "\n")
        phys_lines = raw_norm.split("\n")
        total_lines = len(phys_lines)
        cur_line = [0]

        def _csv_iter():
            for idx_l, ln in enumerate(phys_lines, 1):
                cur_line[0] = idx_l
                yield ln + ("\n" if idx_l < total_lines else "")

        prev_end = 0
        for rec_idx, row in enumerate(csv.reader(_csv_iter()), 1):
            start_line = prev_end + 1
            prev_end = cur_line[0]
            line_cursor = start_line
            cmap: Dict[int, str] = {}
            lmap: Dict[int, int] = {}
            for cidx, val in enumerate(row):
                lmap[cidx] = line_cursor
                if val.strip():
                    cmap[cidx] = val.replace("\n", " ").strip()
                line_cursor += val.count("\n")
            if cmap:
                rows[rec_idx] = cmap
                cell_lines[rec_idx] = lmap
        return {
            "ext": ext,
            "file_sha256": fhash,
            "sheet": "CSV",
            "rows": rows,
            "cell_lines": cell_lines,
            "merged_ranges": [],
            "no_cache_formulas": [],
            "secret_hits": secrets,
        }

    if ext == ".xls":
        pkgs = scanner.optional_packages_status()
        parsed = scanner._read_xls_sheets_data(raw, pkgs)
        sheets = parsed["sheets"]
        if not sheets:
            raise ValueError("NO_SHEETS_FOUND")
        chosen = sheets[0] if not sheet_name else next((s for s in sheets if s["name"] == sheet_name), None)
        if chosen is None:
            raise ValueError(f"SHEET_NOT_FOUND: '{sheet_name}' not in {[s['name'] for s in sheets]}")
        merged = [
            f"{scanner._index_to_col_letters(c1)}{r1+1}:{scanner._index_to_col_letters(c2-1)}{r2}"
            for (r1, r2, c1, c2) in chosen["merged_cells"]
        ]
        return {
            "ext": ext,
            "file_sha256": fhash,
            "sheet": chosen["name"],
            "rows": {rnum: cmap for rnum, cmap in chosen["rows"]},
            "merged_ranges": merged,
            "no_cache_formulas": [],
            "secret_hits": parsed["secret_hits"],
        }

    if ext == ".xlsx":
        budget = scanner.ZipBudget(max_depth=1, max_bytes=scanner.DEFAULT_MAX_OOXML_TOTAL_BYTES, max_entries=500)
        with zipfile.ZipFile(io.BytesIO(raw)) as zf:
            sheets, shared, xf_formats, date1904 = scanner._load_xlsx_sheets(zf, budget)
            if not sheets:
                raise ValueError("NO_SHEETS_FOUND")
            target = sheets[0] if not sheet_name else next(((n, p) for n, p in sheets if n == sheet_name), None)
            if target is None:
                raise ValueError(f"SHEET_NOT_FOUND: '{sheet_name}' not in {[n for n, _ in sheets]}")
            sdata = _load_xlsx_grid_sheet(zf, target[1], shared, xf_formats, date1904, budget)
            all_secrets = set(sdata["secret_hits"])
            for sname, spath in sheets:
                all_secrets.update(scanner.detect_secret_signals(sname))
                if spath != target[1]:
                    chk = scanner._stream_xlsx_sheet(zf, spath, shared, xf_formats, date1904, budget, keep_rows=False)
                    all_secrets.update(chk["secret_hits"])
            return {
                "ext": ext,
                "file_sha256": fhash,
                "sheet": target[0],
                "rows": sdata["rows"],
                "merged_ranges": sdata["merged_ranges"],
                "no_cache_formulas": sdata["no_cache_formulas"],
                "secret_hits": sorted(all_secrets),
            }

    raise ValueError(f"UNSUPPORTED_TABLE_FORMAT: {ext}")


def _verify_manifest_for_table(out_dir_str: str, file_path: str, file_sha: str, allow_secret: bool) -> None:
    if not out_dir_str:
        return
    out_dir = wg.validate_existing_workspace(Path(out_dir_str).expanduser())
    m_raw = wg.read_text_nofollow(out_dir, ".cache/manifest.json")
    mdata = json.loads(m_raw)
    wf_p = wg.assert_no_symlink_chain(out_dir, wg.WORKFLOW_STATE_REL)
    if not wf_p.exists():
        raise ValueError(f"WITHHELD_SECRET: workflow_state.json missing in '{out_dir_str}'; run scan first.")
    wf = wg.load_workflow_state(out_dir)
    if wf.get("scan_status") != "completed" or wf.get("manifest_sha256") != wg.sha256_str(m_raw):
        raise ValueError(f"WITHHELD_SECRET: scan state incomplete or drifted in '{out_dir_str}'; re-run scan first.")
    if wf.get("should_pause") and not wf.get("checkpoint_a_cleared"):
        raise ValueError("WITHHELD_SECRET: Checkpoint A pause triggers are unresolved; ack-pause first.")
    req_abs = str(Path(file_path.split("::")[0]).expanduser().resolve()) + ("::" + file_path.split("::", 1)[1] if "::" in file_path else "")
    matched = [e for e in mdata.get("files", []) if e.get("path") in (file_path, req_abs)]
    if not matched:
        raise ValueError(f"WITHHELD_SECRET: '{file_path}' is not in manifest.json")
    entry = matched[0]
    if entry.get("withheld_for_secret") and not allow_secret:
        raise ValueError(f"WITHHELD_SECRET: '{file_path}' is withheld for secret signals")
    if entry.get("status") not in ("extracted", "partial") and not (entry.get("withheld_for_secret") and allow_secret):
        raise ValueError(f"WITHHELD_SECRET: '{file_path}' has disallowed status '{entry.get('status')}'")
    if entry.get("sha256") != file_sha:
        raise ValueError(f"SOURCE_DRIFT: '{file_path}' changed since scan (hash mismatch)")


def audit_table(file_path: str, sheet_name: str = "", out_dir: str = "", allow_secret: bool = False) -> Dict[str, Any]:
    tbl = _load_structured_table(file_path, sheet_name=sheet_name)
    _verify_manifest_for_table(out_dir, file_path, tbl["file_sha256"], allow_secret)
    if tbl["secret_hits"] and not allow_secret:
        raise ValueError(f"WITHHELD_SECRET: restricted markers {tbl['secret_hits']} in '{file_path}'")

    rows = tbl["rows"]
    row_nums = sorted(rows.keys())
    max_col = max((max(cmap.keys()) for cmap in rows.values() if cmap), default=-1)
    literal_zero_cells: List[str] = []
    missing_cells: List[str] = []
    subtotal_rows: List[Dict[str, Any]] = []
    budget_cells: List[str] = []
    actual_cells: List[str] = []

    for rnum in row_nums:
        cmap = rows[rnum]
        row_text_low = " ".join(cmap.values()).lower()
        if any(kw in row_text_low for kw in SUBTOTAL_KEYWORDS):
            subtotal_rows.append({"row": rnum, "preview": " | ".join(cmap[c] for c in sorted(cmap)[:6])})
        for cidx in range(max_col + 1):
            cref = f"{scanner._index_to_col_letters(cidx)}{rnum}"
            val = cmap.get(cidx, "")
            if val == "":
                if rnum > 1:
                    missing_cells.append(cref)
            else:
                primary = re.split(r"\s+\[(?:公式|原值|Excel日期序号|格式):", val, maxsplit=1)[0].strip()
                if re.match(r"^[+-]?0+(?:\.0+)?%?$", primary):
                    literal_zero_cells.append(cref)
                low_v = val.lower()
                if any(kw in low_v for kw in BUDGET_KEYWORDS):
                    budget_cells.append(f"{cref}:{val}")
                elif any(kw in low_v for kw in ACTUAL_KEYWORDS):
                    actual_cells.append(f"{cref}:{val}")

    warnings: List[str] = []
    if tbl["merged_ranges"]:
        warnings.append(f"存在 {len(tbl['merged_ranges'])} 个合并单元格区域，从属格为空不代表数值缺失或为0")
    if subtotal_rows:
        warnings.append(f"检测到 {len(subtotal_rows)} 行小计/合计行（R{','.join(str(x['row']) for x in subtotal_rows)}），汇总时严禁与明细行重复加总")
    if tbl["no_cache_formulas"]:
        warnings.append(f"存在 {len(tbl['no_cache_formulas'])} 个无缓存公式单元格，禁止参与计算或当作 0")
    if missing_cells and literal_zero_cells:
        warnings.append("同时存在真缺失空值与字面 0 值，请区分未填报与实绩为 0")
    if budget_cells and actual_cells:
        warnings.append("同表同时含预算/预计口径与实际/结算口径，计算与引用须分开标明")

    return {
        "file": file_path,
        "file_sha256": tbl["file_sha256"],
        "sheet": tbl["sheet"],
        "non_empty_rows": len(row_nums),
        "max_columns": max_col + 1,
        "merged_ranges": tbl["merged_ranges"],
        "subtotal_rows": subtotal_rows,
        "no_cache_formulas": tbl["no_cache_formulas"],
        "missing_cells_sample": missing_cells[:50],
        "missing_cells_count": len(missing_cells),
        "literal_zero_cells": literal_zero_cells[:50],
        "basis_cues": {"budget_or_planned": budget_cells[:20], "actual_or_settled": actual_cells[:20]},
        "warnings": warnings,
    }


def _parse_numeric_operand(raw_str: str) -> Tuple[Decimal, str]:
    """Parse cell text or raw operand into (Decimal_value, unit_tag), respecting [原值:...] and scientific notation."""
    s = str(raw_str).strip()
    if "[FORMULA_NO_CACHE:" in s:
        raise ValueError(f"UNCACHED_FORMULA_OPERAND: '{s}' cannot be used in deterministic arithmetic.")
    primary = re.split(r"\s+\[(?:公式|原值|Excel日期序号|格式):", s, maxsplit=1)[0].strip()
    primary_clean = primary.replace(",", "").replace("，", "").strip()
    is_pct = primary_clean.endswith("%")

    m_orig = re.search(r"\[原值:\s*([+-]?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)", s)
    if m_orig:
        val = Decimal(m_orig.group(1))
        if is_pct:
            m_fmt = re.search(r"格式:\s*(.+?)\](?:\s+\[公式:[^\]]*\])?\s*$", s)
            pct_ops = 1
            if m_fmt:
                sec = scanner._select_excel_format_section(m_fmt.group(1).strip(), m_orig.group(1))
                if sec is not None:
                    active_fmt = scanner._parse_excel_numeric_section(sec)["active"]
                    pct_ops = active_fmt.count("%")
            return val * (Decimal(100) ** pct_ops), "%"
        return val, ""

    num_token = primary_clean[:-1].strip() if is_pct else primary_clean
    m = re.match(r"^([+-]?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)(.*)$", num_token)
    if not m:
        raise ValueError(f"NON_NUMERIC_OPERAND: '{s}'")
    val = Decimal(m.group(1))
    suffix_unit = m.group(2).strip()
    unit_tag = "%" if is_pct else suffix_unit
    return val, unit_tag


def calculate_metric(
    metric: str,
    operands: List[Tuple[str, str]],
    precision: int = 2,
    inverse: bool = False,
    percent_points_fraction: bool = False,
) -> Dict[str, Any]:
    """
    Exact Decimal metric computation returning operands, substituted formula, result & unit.
    metrics: yoy | mom | pp | share | completion
    operands: [(label_or_cell, raw_value_str), ...]
      - yoy/mom: [contrast_base, current]
      - pp: [contrast_base_pct, current_pct]
      - share: [part, total]
      - completion: [actual, target]
    """
    if metric not in ("yoy", "mom", "pp", "share", "completion"):
        raise ValueError(f"UNSUPPORTED_METRIC: {metric}")
    if len(operands) != 2:
        raise ValueError(f"METRIC_REQUIRES_2_OPERANDS: got {len(operands)}")

    (l1, raw1), (l2, raw2) = operands
    v1, u1 = _parse_numeric_operand(raw1)
    v2, u2 = _parse_numeric_operand(raw2)

    if metric != "pp" and u1 != u2:
        raise ValueError(f"UNIT_MISMATCH: operand1 unit '{u1}' vs operand2 unit '{u2}' cannot be mixed without explicit conversion")

    q = Decimal(10) ** (-max(0, precision))

    def _fmt(d: Decimal) -> str:
        rounded = d.quantize(q, rounding=ROUND_HALF_UP)
        txt = format(rounded, "f")
        if "." in txt:
            txt = txt.rstrip("0").rstrip(".")
        return txt

    if metric in ("yoy", "mom"):
        if v1 == 0:
            raise ValueError("ZERO_DENOMINATOR: 对比期基数为 0，无法计算同/环比变化率")
        ratio = (v2 - v1) / v1 * Decimal("100")
        res_str = _fmt(ratio)
        kind_cn = "同比增长率" if metric == "yoy" else "环比增长率"
        formula = f"{kind_cn} = ({v2} - {v1}) ÷ {v1} × 100% = {res_str}%"
        return {"metric": metric, "value": Decimal(res_str), "value_str": res_str, "unit": "%", "formula": formula}

    if metric == "pp":
        # Percentages such as '72%' -> '75%' yield +3 个百分点; raw fractions 0.72 -> 0.75 (with flag or <=1 decimal) yield +3 个百分点
        if u1 == "%" and u2 == "%":
            p1, p2 = v1, v2
        elif (not u1 and not u2) and (percent_points_fraction or (abs(v1) <= 1 and abs(v2) <= 1 and ("." in str(raw1) or "." in str(raw2)))):
            p1, p2 = v1 * Decimal("100"), v2 * Decimal("100")
        elif not u1 and not u2:
            p1, p2 = v1, v2
        else:
            raise ValueError(f"PERCENT_POINT_UNIT_MISMATCH: '{raw1}' vs '{raw2}'")
        diff = p2 - p1
        res_str = _fmt(diff)
        signed_str = ("+" + res_str) if diff > 0 else res_str
        formula = f"百分点变化 = {p2}% - {p1}% = {signed_str} 个百分点"
        return {"metric": metric, "value": Decimal(res_str), "value_str": signed_str, "unit": "个百分点", "formula": formula}

    if metric == "share":
        if v2 == 0:
            raise ValueError("ZERO_DENOMINATOR: 总体分母为 0，无法计算占比")
        pct = v1 / v2 * Decimal("100")
        res_str = _fmt(pct)
        formula = f"占比 = {v1} ÷ {v2} × 100% = {res_str}%"
        return {"metric": metric, "value": Decimal(res_str), "value_str": res_str, "unit": "%", "formula": formula}

    # completion
    if v2 == 0:
        raise ValueError("ZERO_DENOMINATOR: 目标值为 0，无法计算完成率")
    if inverse:
        pct = ((Decimal("2") * v2 - v1) / v2) * Decimal("100")
        formula = f"逆向指标完成率 = (2 × {v2} - {v1}) ÷ {v2} × 100% = {_fmt(pct)}%"
    else:
        pct = v1 / v2 * Decimal("100")
        formula = f"完成率 = {v1} ÷ {v2} × 100% = {_fmt(pct)}%"
    res_str = _fmt(pct)
    return {"metric": metric, "value": Decimal(res_str), "value_str": res_str, "unit": "%", "formula": formula}


def cmd_audit_table(args: argparse.Namespace) -> int:
    try:
        res = audit_table(args.file, sheet_name=args.sheet, out_dir=args.output, allow_secret=bool(args.allow_secret))
    except Exception as exc:
        print(json.dumps({"error": str(exc)}, ensure_ascii=False), file=sys.stderr)
        return 3 if "WITHHELD_SECRET" in str(exc) else 2
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


def cmd_calc_metric(args: argparse.Namespace) -> int:
    try:
        file_sha = ""
        sheet_used = args.sheet
        operand_records: List[Dict[str, str]] = []
        raw_pairs: List[Tuple[str, str]] = []

        if args.file and args.cells:
            if len(args.cells) != 2:
                raise ValueError("--cells requires exactly 2 cell coordinates (e.g. B2 C2)")
            tbl = _load_structured_table(args.file, sheet_name=args.sheet)
            _verify_manifest_for_table(args.output, args.file, tbl["file_sha256"], bool(args.allow_secret))
            if tbl["secret_hits"] and not args.allow_secret:
                raise ValueError(f"WITHHELD_SECRET: restricted markers {tbl['secret_hits']} in '{args.file}'")
            file_sha = tbl["file_sha256"]
            sheet_used = tbl["sheet"]
            for cref in args.cells:
                rnum, cidx = _parse_cell_ref(cref)
                cell_val = tbl["rows"].get(rnum, {}).get(cidx, "")
                if cell_val == "":
                    raise ValueError(f"MISSING_CELL_VALUE: cell '{cref}' is empty in sheet '{sheet_used}'")
                if tbl["ext"] == ".csv":
                    phys_ln = tbl.get("cell_lines", {}).get(rnum, {}).get(cidx, rnum)
                    loc_str = f"L{phys_ln}"
                    raw_pairs.append((loc_str, cell_val))
                    operand_records.append({"loc": loc_str, "cell": cref, "raw_value": cell_val, "file_sha256": file_sha})
                else:
                    loc_str = f"{sheet_used}:{cref}"
                    raw_pairs.append((loc_str, cell_val))
                    operand_records.append({"loc": loc_str, "raw_value": cell_val, "file_sha256": file_sha})
        elif args.values and len(args.values) == 2:
            raw_pairs = [("op1", args.values[0]), ("op2", args.values[1])]
            operand_records = [{"loc": "op1", "raw_value": args.values[0]}, {"loc": "op2", "raw_value": args.values[1]}]
        else:
            raise ValueError("Provide either (--file + --cells C1 C2) or (--values V1 V2)")

        calc = calculate_metric(
            args.metric,
            raw_pairs,
            precision=args.precision,
            inverse=bool(args.inverse),
            percent_points_fraction=bool(args.fraction),
        )
        out_payload = {
            "metric": calc["metric"],
            "result": float(calc["value"]) if "." in calc["value_str"] else int(calc["value"]),
            "result_str": calc["value_str"],
            "unit": calc["unit"],
            "formula": calc["formula"],
            "file": args.file or "",
            "sheet": sheet_used,
            "file_sha256": file_sha,
            "operands": operand_records,
            "metric_detail_template": {
                "value": calc["value_str"].lstrip("+") if calc["unit"] != "个百分点" else calc["value_str"],
                "unit": calc["unit"],
                "basis": args.basis or ("同口径精确计算（需核对原文操作数）"),
                "scope": args.scope or "",
                "formula": calc["formula"],
            },
        }
    except Exception as exc:
        print(json.dumps({"error": str(exc)}, ensure_ascii=False), file=sys.stderr)
        return 3 if "WITHHELD_SECRET" in str(exc) else 2
    print(json.dumps(out_payload, ensure_ascii=False, indent=2))
    return 0


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="Table audit & Decimal metric calculator")
    sub = p.add_subparsers(dest="command", required=True)

    p_aud = sub.add_parser("audit-table", help="Audit .xlsx/.xls/.csv structure, merged cells, zeros, subtotals & basis cues")
    p_aud.add_argument("--file", required=True)
    p_aud.add_argument("--sheet", default="")
    p_aud.add_argument("--output", default="", help="Optional Organizer workspace to verify manifest withholding/hash")
    p_aud.add_argument("--allow-secret", action="store_true")

    p_calc = sub.add_parser("calc-metric", help="Compute exact yoy/mom/pp/share/completion with formula provenance")
    p_calc.add_argument("--metric", required=True, choices=["yoy", "mom", "pp", "share", "completion"])
    p_calc.add_argument("--file", default="")
    p_calc.add_argument("--sheet", default="")
    p_calc.add_argument("--cells", nargs=2, default=[], help="Two cell refs e.g. B2 C2")
    p_calc.add_argument("--values", nargs=2, default=[], help="Two direct numeric/percentage operands")
    p_calc.add_argument("--output", default="")
    p_calc.add_argument("--precision", type=int, default=2)
    p_calc.add_argument("--inverse", action="store_true", help="Inverse completion rule for cost/time limits")
    p_calc.add_argument("--fraction", action="store_true", help="Treat 0..1 bare decimals as percentages in pp calculation")
    p_calc.add_argument("--basis", default="")
    p_calc.add_argument("--scope", default="")
    p_calc.add_argument("--allow-secret", action="store_true")
    return p


def main() -> int:
    args = build_parser().parse_args()
    if args.command == "audit-table":
        return cmd_audit_table(args)
    if args.command == "calc-metric":
        return cmd_calc_metric(args)
    return 1


if __name__ == "__main__":
    sys.exit(main())
