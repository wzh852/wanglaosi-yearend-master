#!/usr/bin/env python3
"""
Zero-dependency validation suite for wanglaosi-yearend-master.

Reports clearly in three distinct categories:
  Part A: Skill Spec & CWD-Independent Command Execution
  Part B: Script Contract, Security & Edge-Case Tests (covering Round-1 & Round-2 fixes 1-11)
  Part C: Canonical Redline Store Pipeline & Exact Boundary / 120-File Stress Tests

Note: This pure-Python suite verifies deterministic script behavior, schemas,
security/secret withholding, crash recovery, and boundary thresholds. Live LLM
prose generation & humanization quality must be evaluated separately with an
actual Agent client (or independent E2E run).
"""

from __future__ import annotations

import csv
import hashlib
import io
import json
import os
import re
import shlex
import shutil
import subprocess
import sys
import tarfile
import tempfile
import time
import zipfile
import zlib
from pathlib import Path
from typing import Dict, List, Optional

ROOT = Path(__file__).resolve().parent.parent
MASTER_DIR = ROOT / "skills" / "wanglaosi-yearend-master"
ORGANIZER_DIR = ROOT / "skills" / "wanglaosi-yearend-organizer"
WRITER_DIR = ROOT / "skills" / "wanglaosi-yearend-writer"
PPT_DIR = ROOT / "skills" / "wanglaosi-yearend-ppt"
SCAN_SCRIPT = ORGANIZER_DIR / "scripts" / "scan_and_extract.py"
TABLE_AUDIT_SCRIPT = ORGANIZER_DIR / "scripts" / "table_audit.py"
FACT_SCRIPT = ORGANIZER_DIR / "scripts" / "fact_store.py"
VENDOR_DIR = ORGANIZER_DIR / "scripts" / "vendor"
ORG_GUARD = ORGANIZER_DIR / "scripts" / "workspace_guard.py"
WRITER_GUARD = WRITER_DIR / "scripts" / "workspace_guard.py"
PPT_WORKSPACE_GUARD = PPT_DIR / "scripts" / "workspace_guard.py"
WRITER_SCRIPT = WRITER_DIR / "scripts" / "writer_guard.py"
PPT_GUARD_SCRIPT = PPT_DIR / "scripts" / "ppt_guard.py"
PPT_BUILDER_SCRIPT = PPT_DIR / "scripts" / "ppt_builder.py"


def run_py(
    script: Path,
    args: List[str],
    expect_ok: bool = True,
    cwd: str = "/tmp",
    stdin_text: Optional[str] = None,
    extra_env: Optional[Dict[str, str]] = None,
) -> subprocess.CompletedProcess[str]:
    env = os.environ.copy()
    if extra_env:
        env.update(extra_env)
    res = subprocess.run(
        [sys.executable, "-B", str(script), *args],
        capture_output=True,
        text=True,
        cwd=cwd,
        input=stdin_text,
        env=env,
    )
    if expect_ok and res.returncode != 0:
        raise AssertionError(
            f"Command failed ({res.returncode}): {script.name} {' '.join(args)}\nSTDERR:\n{res.stderr}\nSTDOUT:\n{res.stdout}"
        )
    if not expect_ok and res.returncode == 0:
        raise AssertionError(f"Expected non-zero exit for: {script.name} {' '.join(args)}\nSTDOUT:\n{res.stdout}")
    return res


def dir_snapshot(root: Path) -> Dict[str, tuple]:
    snap: Dict[str, tuple] = {}
    if not root.exists():
        return snap
    rst = root.lstat()
    snap["."] = ("root", rst.st_dev, rst.st_ino, rst.st_mtime_ns)
    for p in sorted(root.rglob("*")):
        rel = p.relative_to(root).as_posix()
        st = p.lstat()
        if p.is_symlink():
            snap[rel] = ("symlink", st.st_dev, st.st_ino, os.readlink(p))
        elif p.is_dir():
            snap[rel] = ("dir", st.st_dev, st.st_ino, st.st_mtime_ns)
        else:
            snap[rel] = ("file", st.st_dev, st.st_ino, st.st_mtime_ns, st.st_size, hashlib.sha256(p.read_bytes()).hexdigest())
    return snap


def deliver_writer_bundle(
    out_dir: Path,
    doc_kind: str,
    outline_digest: str,
    body_markdown: str,
    checklist_markdown: str,
    ppt_handoff_markdown: str,
) -> Dict[str, object]:
    audit_in = json.dumps({
        "doc_kind": doc_kind,
        "outline_digest": outline_digest,
        "body_markdown": body_markdown,
        "checklist_markdown": checklist_markdown,
        "ppt_handoff_markdown": ppt_handoff_markdown,
    }, ensure_ascii=False)
    aud = json.loads(run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(out_dir), "--stdin"], stdin_text=audit_in).stdout)
    deliv_in = json.dumps({
        "doc_kind": doc_kind,
        "outline_digest": outline_digest,
        "bundle_digest": aud["bundle_digest"],
        "body_markdown": body_markdown,
        "checklist_markdown": checklist_markdown,
        "ppt_handoff_markdown": ppt_handoff_markdown,
    }, ensure_ascii=False)
    return json.loads(run_py(WRITER_SCRIPT, ["deliver", "--output", str(out_dir), "--stdin"], stdin_text=deliv_in).stdout)


def publish_via_review(out_dir: Path, snapshot: Optional[str] = None) -> Dict[str, object]:
    rev = json.loads(run_py(FACT_SCRIPT, ["prepare-review", "--output", str(out_dir)]).stdout)
    snap_arg = snapshot if snapshot is not None else rev["snapshot_digest"]
    ren = json.loads(run_py(FACT_SCRIPT, ["render", "--output", str(out_dir), "--snapshot", snap_arg]).stdout)
    return ren


def _xml_esc(s: str) -> str:
    return (
        s.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def make_docx_custom(path: Path, body_xml: str, header: str = "", created: str = "2026-04-10T09:00:00Z", modified: str = "2026-04-12T10:00:00Z", author: str = "王老思") -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body>{body_xml}</w:body></w:document>"
    )
    core_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/">'
        f"<dc:creator>{_xml_esc(author)}</dc:creator>"
        f"<dcterms:created>{created}</dcterms:created>"
        f"<dcterms:modified>{modified}</dcterms:modified>"
        "</cp:coreProperties>"
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            "</Types>",
        )
        zf.writestr("word/document.xml", doc_xml)
        zf.writestr("docProps/core.xml", core_xml)
        if header:
            hdr_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                f"<w:p><w:r><w:t>{_xml_esc(header)}</w:t></w:r></w:p></w:hdr>"
            )
            zf.writestr("word/header1.xml", hdr_xml)


def make_docx(path: Path, paragraphs: List[str], **kwargs: object) -> None:
    p_xml = "".join(f"<w:p><w:r><w:t>{_xml_esc(p)}</w:t></w:r></w:p>" for p in paragraphs)
    make_docx_custom(path, p_xml, **kwargs)  # type: ignore[arg-type]


def make_pptx(path: Path, slides: List[Dict[str, object]], reverse_sldid_order: bool = False) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "docProps/core.xml",
            '<?xml version="1.0" encoding="UTF-8"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>王老思</dc:creator></cp:coreProperties>',
        )
        sld_ids = []
        rels = []
        indices = list(range(1, len(slides) + 1))
        for idx, s in enumerate(slides, 1):
            txt = str(s.get("text", ""))
            pic = '<p:pic><p:blipFill><a:blip r:embed="rId2"/></p:blipFill></p:pic>' if s.get("has_image") else ""
            sxml = (
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
                'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                f"<p:cSld><p:spTree>{pic}<p:sp><p:txBody><a:p><a:r><a:t>{_xml_esc(txt)}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld>"
                "</p:sld>"
            )
            zf.writestr(f"ppt/slides/slide{idx}.xml", sxml)
            rels.append(
                f'<Relationship Id="rId{idx}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{idx}.xml"/>'
            )
            notes = str(s.get("notes", ""))
            if notes:
                srels = (
                    '<?xml version="1.0" encoding="UTF-8"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide{idx}.xml"/>'
                    "</Relationships>"
                )
                nxml = (
                    '<?xml version="1.0" encoding="UTF-8"?>'
                    '<p:notes xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
                    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                    f"<p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>{_xml_esc(notes)}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>"
                )
                zf.writestr(f"ppt/slides/_rels/slide{idx}.xml.rels", srels)
                zf.writestr(f"ppt/notesSlides/notesSlide{idx}.xml", nxml)

        pres_order = list(reversed(indices)) if reverse_sldid_order else indices
        for idx in pres_order:
            sld_ids.append(f'<p:sldId id="{255 + idx}" r:id="rId{idx}"/>')
        zf.writestr(
            "ppt/presentation.xml",
            '<?xml version="1.0" encoding="UTF-8"?><p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f"<p:sldIdLst>{''.join(sld_ids)}</p:sldIdLst></p:presentation>",
        )
        zf.writestr(
            "ppt/_rels/presentation.xml.rels",
            '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + "".join(rels)
            + "</Relationships>",
        )


def make_xlsx(path: Path, sheets: Dict[str, List[List[object]]], date1904: bool = False, sparse_cells: Dict[str, Dict[str, object]] | None = None) -> None:
    """
    Create valid XLSX supporting sparse column cells (e.g., CW2) and date1904="1".
    - ('pct', 0.125) -> s=1 (numFmtId=10)
    - ('date', 1) -> s=2 (numFmtId=14)
    """
    path.parent.mkdir(parents=True, exist_ok=True)
    shared: List[str] = []
    shared_idx: Dict[str, int] = {}

    def get_ss(s: str) -> int:
        if s not in shared_idx:
            shared_idx[s] = len(shared)
            shared.append(s)
        return shared_idx[s]

    def col_name(c: int) -> str:
        res = ""
        n = c + 1
        while n > 0:
            n, rem = divmod(n - 1, 26)
            res = chr(65 + rem) + res
        return res

    def render_cell(ref: str, val: object) -> str:
        if isinstance(val, tuple) and val[0] == "pct":
            return f'<c r="{ref}" s="1"><v>{val[1]}</v></c>'
        if isinstance(val, tuple) and val[0] == "date":
            return f'<c r="{ref}" s="2"><v>{val[1]}</v></c>'
        if isinstance(val, str) and val.startswith("=NOCACHE:"):
            return f'<c r="{ref}"><f>{_xml_esc(val[9:])}</f></c>'
        if isinstance(val, str) and val.startswith("=SHARED_SLAVE:"):
            return f'<c r="{ref}"><f t="shared" si="{_xml_esc(val[14:])}"/></c>'
        if isinstance(val, (int, float)):
            return f'<c r="{ref}"><v>{val}</v></c>'
        si = get_ss(str(val))
        return f'<c r="{ref}" t="s"><v>{si}</v></c>'

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<cellXfs count="3"><xf numFmtId="0"/><xf numFmtId="10"/><xf numFmtId="14"/></cellXfs></styleSheet>'
    )

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        wb_sheets = []
        rels_items = []
        for idx, (sname, rows) in enumerate(sheets.items(), 1):
            wb_sheets.append(f'<sheet name="{_xml_esc(sname)}" sheetId="{idx}" r:id="rId{idx}"/>')
            rels_items.append(
                f'<Relationship Id="rId{idx}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{idx}.xml"/>'
            )
            extra_by_row: Dict[int, List[str]] = {}
            if sparse_cells and sname in sparse_cells:
                for cref, cval in sparse_cells[sname].items():
                    rm = re.match(r"^[A-Za-z]+(\d+)$", cref)
                    if rm:
                        rnum = int(rm.group(1))
                        extra_by_row.setdefault(rnum, []).append(render_cell(cref, cval))

            row_xmls = []
            max_r = max([len(rows)] + list(extra_by_row.keys()))
            for r_idx in range(1, max_r + 1):
                c_xmls = []
                if r_idx <= len(rows):
                    for c_idx, val in enumerate(rows[r_idx - 1]):
                        c_xmls.append(render_cell(f"{col_name(c_idx)}{r_idx}", val))
                c_xmls.extend(extra_by_row.get(r_idx, []))
                if c_xmls:
                    row_xmls.append(f'<row r="{r_idx}">{"".join(c_xmls)}</row>')

            sxml = (
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                f'<sheetData>{"".join(row_xmls)}</sheetData></worksheet>'
            )
            zf.writestr(f"xl/worksheets/sheet{idx}.xml", sxml)

        ss_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            + "".join(f"<si><t>{_xml_esc(s)}</t></si>" for s in shared)
            + "</sst>"
        )
        wb_pr = '<workbookPr date1904="1"/>' if date1904 else '<workbookPr/>'
        wb_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f'{wb_pr}<sheets>{"".join(wb_sheets)}</sheets></workbook>'
        )
        rels_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + "".join(rels_items)
            + "</Relationships>"
        )
        zf.writestr("xl/sharedStrings.xml", ss_xml)
        zf.writestr("xl/workbook.xml", wb_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", rels_xml)
        zf.writestr("xl/styles.xml", styles_xml)


def make_pdf(path: Path, pages: List[Dict[str, object]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    page_ids = []
    next_id = 3
    page_objs = []
    for p in pages:
        pid = next_id
        cid = next_id + 1
        next_id += 2
        page_ids.append(pid)
        txt = str(p.get("text", ""))
        if txt:
            # Use UTF-16BE hex string when non-ASCII CJK characters are present!
            if any(ord(ch) > 127 for ch in txt):
                hex_body = ("FEFF" + txt.encode("utf-16-be").hex().upper()).encode("ascii")
                stream_body = b"BT /F1 12 Tf 72 720 Td <" + hex_body + b"> Tj ET"
            else:
                stream_body = f"BT /F1 12 Tf 72 720 Td ({txt}) Tj ET".encode("latin-1", errors="ignore")
            comp = zlib.compress(stream_body)
            c_bytes = b"<< /Length %d /Filter /FlateDecode >>\nstream\n%s\nendstream" % (len(comp), comp)
            xobj = b""
        else:
            c_bytes = b"<< /Length 0 >>\nstream\n\nendstream"
            xobj = b" /XObject << /Im1 999 0 R >>" if p.get("image") else b""
        p_bytes = f"<< /Type /Page /Parent 2 0 R /Resources << /Font << /F1 1 0 R >>{xobj.decode('ascii')} >> /Contents {cid} 0 R >>".encode("ascii")
        page_objs.append((pid, p_bytes, cid, c_bytes))

    kids = " ".join(f"{pid} 0 R" for pid in page_ids)
    out = bytearray(b"%PDF-1.4\n")
    out += b"1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n"
    out += f"2 0 obj\n<< /Type /Pages /Kids [{kids}] /Count {len(page_ids)} >>\nendobj\n".encode("ascii")
    for pid, p_bytes, cid, c_bytes in page_objs:
        out += f"{pid} 0 obj\n".encode("ascii") + p_bytes + b"\nendobj\n"
        out += f"{cid} 0 obj\n".encode("ascii") + c_bytes + b"\nendobj\n"
    out += b"%%EOF\n"
    path.write_bytes(bytes(out))


def part_a_skill_specs() -> None:
    print("[Part A] Validating Skill specs, licenses, launchers, relative links, and CWD-independent invocation...")
    for skill_dir, exp_lic in (
        (MASTER_DIR, "MIT"),
        (ORGANIZER_DIR, "MIT"),
        (WRITER_DIR, "MIT"),
        (PPT_DIR, "AGPL-3.0"),
    ):
        skill_md = skill_dir / "SKILL.md"
        content = skill_md.read_text(encoding="utf-8")
        m = re.match(r"^---\n(.*?)\n---\n", content, re.S)
        assert m, f"Missing YAML frontmatter in {skill_md}"
        fm = m.group(1)
        sname = re.search(r"^name:\s*(.+)$", fm, re.M).group(1).strip().strip('"').strip("'")  # type: ignore[union-attr]
        assert sname == skill_dir.name and len(sname) <= 64
        lic_m = re.search(r"^license:\s*(.+)$", fm, re.M)
        assert lic_m and lic_m.group(1).strip() == exp_lic, f"License mismatch in {skill_md}"
        lic_txt = (skill_dir / "LICENSE").read_text(encoding="utf-8")
        if exp_lic == "MIT":
            assert "MIT License" in lic_txt
        else:
            assert "GNU AFFERO GENERAL PUBLIC LICENSE" in lic_txt
        assert (skill_dir / "agents" / "openai.yaml").exists()
        for link in re.findall(r"\]\((references/[^)]+|scripts/[^)]+)\)", content):
            assert (skill_dir / link).exists(), f"Broken link '{link}' in {skill_md}"

    m_txt = (MASTER_DIR / "SKILL.md").read_text(encoding="utf-8")
    for sub in ("wanglaosi-yearend-organizer", "wanglaosi-yearend-writer", "wanglaosi-yearend-ppt", "侧栏导入/"):
        assert sub in m_txt

    org_sh_bytes = (ORGANIZER_DIR / "scripts" / "run_py.sh").read_bytes()
    org_cmd_bytes = (ORGANIZER_DIR / "scripts" / "run_py.cmd").read_bytes()
    org_cmd_bytes.decode("ascii")
    assert b"\r\n" in org_cmd_bytes and b"\n" not in org_cmd_bytes.replace(b"\r\n", b"")
    for sub_dir in (WRITER_DIR, PPT_DIR):
        assert (sub_dir / "scripts" / "run_py.sh").read_bytes() == org_sh_bytes
        assert (sub_dir / "scripts" / "run_py.cmd").read_bytes() == org_cmd_bytes

    org_txt = (ORGANIZER_DIR / "SKILL.md").read_text(encoding="utf-8")
    assert "<SKILL_DIR>/scripts/" in org_txt
    assert "严禁" in org_txt and "通配符" in org_txt
    assert "bootstrap" in org_txt and "或源目录下的独立子目录" not in org_txt

    w_txt = (WRITER_DIR / "SKILL.md").read_text(encoding="utf-8")
    pos_handoff = w_txt.find("ppt_handoff.md")
    pos_final_audit = w_txt.find("第 5 步：润色与交接成形后的统一原文终审")
    assert pos_handoff != -1 and pos_final_audit != -1 and pos_handoff < pos_final_audit
    assert "writer_guard.py" in w_txt

    r_help = run_py(SCAN_SCRIPT, ["--help"], cwd="/tmp")
    assert "scan" in r_help.stdout and "read-excel" in r_help.stdout
    f_help = run_py(FACT_SCRIPT, ["--help"], cwd="/tmp")
    assert "bootstrap" in f_help.stdout and "prepare-review" in f_help.stdout
    w_help = run_py(WRITER_SCRIPT, ["--help"], cwd="/tmp")
    assert "prepare-workspace" in w_help.stdout and "deliver" in w_help.stdout
    print("  PASS: Skill specs, ordering invariants, and /tmp invocation verified.")


def part_b_contract_and_security() -> None:
    print("[Part B] Running script contract, security, crash recovery & Round-2 edge cases...")
    with tempfile.TemporaryDirectory(prefix="wl_part_b_") as tmp:
        tmp_path = Path(tmp)
        src = tmp_path / "workspace_docs"
        out = tmp_path / "annual_out"
        src.mkdir(parents=True)

        # 1. Partial DOCX (has embedded image) + U+2028
        (src / "01_3月周报.md").write_text("# 3月周报\n- 本周参与了客服机器人试点的接口联调。\n- 解决账单超时\u2028异常问题。\n", encoding="utf-8")
        make_docx_custom(src / "02_局部文档.docx", '<w:p><w:r><w:t>本人参与试点工作</w:t></w:r></w:p><w:p><w:r><w:drawing><w:blip/></w:drawing></w:r></w:p>')

        # 2. Short PDF cover (<20 chars) containing "内部资料" + long normal Page 2 (Bug 4!)
        make_pdf(src / "03_短封面密标.pdf", [
            {"text": "内部资料", "image": False},
            {"text": "Normal long page 2 summary text that exceeds twenty characters easily.", "image": False},
        ])

        # 3. Secret Excel workbook (Bug 4 read-excel withholding!)
        make_xlsx(src / "04_涉密台账.xlsx", {"Sheet1": [["标题", "内容"], ["保密级别", "内部资料 不得外传"], ["数值", 100]]})

        # 4. Wide 101-col Excel (col CW = index 100) + date1904="1" (Bug 9!)
        make_xlsx(
            src / "05_宽表与1904日期.xlsx",
            {"宽表": [["日期", "指标"], [("date", 1), ("pct", 0.125)]]},
            date1904=True,
            sparse_cells={"宽表": {"CW2": 8888}},
        )

        # 5. Excluded dir + file symlink pointing INTO excluded dir (Bug 5!)
        skip_dir = src / "secret_skip"
        skip_dir.mkdir()
        hidden_file = skip_dir / "排除内文件.txt"
        hidden_file.write_text("绝对不应该被扫描到的排除目录内容。", encoding="utf-8")
        (src / "06_穿透软链接.txt").symlink_to(hidden_file)

        # 6. Same bytes with .txt vs .html extensions in same scan (Bug 11!)
        same_html = "<html><body><p>同内容不同扩展名测试</p></body></html>"
        (src / "07_same.txt").write_text(same_html, encoding="utf-8")
        (src / "08_same.html").write_text(same_html, encoding="utf-8")

        # 7. Normal doc for later withholding purge test (Bug 3!)
        purge_doc = src / "09_待收紧文档.md"
        purge_doc.write_text("# 专项记录\n完成接口压测 12 次。\n", encoding="utf-8")

        res = run_py(SCAN_SCRIPT, ["scan", "--sources", str(src), "--output", str(out), "--exclude-dirs", "secret_skip"])
        receipt = json.loads(res.stdout)
        manifest = json.loads((out / ".cache" / "manifest.json").read_text(encoding="utf-8"))
        by_name = {Path(f["path"]).name: f for f in manifest["files"]}

        # Bug 4 checks: PDF short cover withheld + secret Excel withheld both in scan and read-excel!
        assert by_name["03_短封面密标.pdf"]["withheld_for_secret"] is True and by_name["03_短封面密标.pdf"]["extracted_text_file"] == ""
        assert by_name["04_涉密台账.xlsx"]["withheld_for_secret"] is True
        run_py(SCAN_SCRIPT, ["read-excel", "--file", str(src / "04_涉密台账.xlsx"), "--output", str(out)], expect_ok=False)
        run_py(SCAN_SCRIPT, ["read-excel", "--file", str(src / "04_涉密台账.xlsx")], expect_ok=False)  # even without --output!

        # Bug 5 check: symlink into excluded dir skipped, hidden_file NOT in manifest!
        assert "06_穿透软链接.txt" not in by_name and "排除内文件.txt" not in by_name
        assert any(w["reason"] == "skipped_file_symlink" for w in manifest["walk_errors"])

        # Bug 9 check: CW2 reachable in read-excel & date1904="1" gives 1904-01-02!
        rx_wide = run_py(SCAN_SCRIPT, ["read-excel", "--file", str(src / "05_宽表与1904日期.xlsx"), "--sheet", "宽表", "--cols", "CW:CW"])
        assert "CW:8888" in rx_wide.stdout
        rx_cell = run_py(SCAN_SCRIPT, ["read-excel", "--file", str(src / "05_宽表与1904日期.xlsx"), "--sheet", "宽表", "--cell", "CW2"])
        assert "CW:8888" in rx_cell.stdout
        wide_txt = (out / by_name["05_宽表与1904日期.xlsx"]["extracted_text_file"]).read_text(encoding="utf-8")
        assert "1904-01-02" in wide_txt and "12.5%" in wide_txt

        # Bug 11 check: same bytes .txt keeps tags while .html strips tags!
        txt_body = (out / by_name["07_same.txt"]["extracted_text_file"]).read_text(encoding="utf-8")
        html_body = (out / by_name["08_same.html"]["extracted_text_file"]).read_text(encoding="utf-8")
        assert "<html>" in txt_body and "<html>" not in html_body

        # Initialize fact store (Checkpoint A triggered by secret files MUST block upsert until ack-pause!)
        run_py(FACT_SCRIPT, ["init", "--output", str(out), "--role", "后端工程师", "--period", "2026-01-01 ~ 2026-11-30", "--sources", str(src)])
        assert receipt["should_pause"] is True

        # Bug 6b check: mixed unnumbered + explicit F-001 in same batch on empty store MUST keep both (F-002 & F-001)!
        mixed_batch = [
            {
                "topic": "A", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026-03",
                "claim": "第一条未编号事实", "metric_detail": None,
                "sources": [{"source_type": "document", "file": "01_3月周报.md", "loc": "L2", "quote": "本周参与了客服机器人试点的接口联调", "content_hash": by_name["01_3月周报.md"]["sha256"]}],
                "verify_state": "confirmed",
            },
            {
                "fact_id": "F-001",
                "topic": "B", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026-04",
                "claim": "第二条显式指定F-001的事实", "metric_detail": None,
                "sources": [{"source_type": "document", "file": "09_待收紧文档.md", "loc": "L2", "quote": "完成接口压测 12 次", "content_hash": by_name["09_待收紧文档.md"]["sha256"]}],
                "verify_state": "confirmed",
            },
        ]
        mb_file = out / ".cache" / "mb.jsonl"
        mb_file.write_text("\n".join(json.dumps(x, ensure_ascii=False) for x in mixed_batch) + "\n", encoding="utf-8")
        run_py(FACT_SCRIPT, ["upsert", "--output", str(out), "--input", str(mb_file)], expect_ok=False)
        run_py(FACT_SCRIPT, ["ack-pause", "--output", str(out), "--scan-id", receipt["scan_id"], "--note", "测试放行"])
        u_mix = json.loads(run_py(FACT_SCRIPT, ["upsert", "--output", str(out), "--input", str(mb_file)]).stdout)
        assert u_mix["total_facts"] == 2, f"Mixed batch swallowed a record: {u_mix}"

        # Bug 6a check: user overrides claim on F-002 -> retry exact original unnumbered batch (NO client_key!) -> still 2 facts!
        run_py(FACT_SCRIPT, ["apply-decision", "--output", str(out), "--fact-id", "F-002", "--decision", "override", "--override-json", json.dumps({"claim": "本人修订后的表述"}, ensure_ascii=False)])
        u_retry = json.loads(run_py(FACT_SCRIPT, ["upsert", "--output", str(out), "--input", str(mb_file)]).stdout)
        assert u_retry["total_facts"] == 2 and u_retry["stale_decisions_flagged"] == []

        # Bug 1 check: user overrides ONLY topic on F-001 -> candidate mutates claim to "本人主导节约80万元" with SAME hash -> revoke!
        run_py(FACT_SCRIPT, ["apply-decision", "--output", str(out), "--fact-id", "F-001", "--decision", "override", "--override-json", json.dumps({"topic": "专项压测"}, ensure_ascii=False)])
        mut_batch = [dict(mixed_batch[1], claim="本人主导节约80万元")]
        mut_file = out / ".cache" / "mut.jsonl"
        mut_file.write_text(json.dumps(mut_batch[0], ensure_ascii=False) + "\n", encoding="utf-8")
        u_b1 = json.loads(run_py(FACT_SCRIPT, ["upsert", "--output", str(out), "--input", str(mut_file)]).stdout)
        assert "F-001" in u_b1["stale_decisions_flagged"], "B1/Bug1 FAIL: topic override blessed mutated claim!"
        facts_now = [json.loads(l) for l in (out / "facts.jsonl").read_text(encoding="utf-8").split("\n") if l.strip()]
        f1_now = next(f for f in facts_now if f["fact_id"] == "F-001")
        assert f1_now["verify_state"] == "needs_confirm"

        # Bug 2 check: partial DOCX has only P1; submitting confirmed fact with loc='P99' & fabricated quote MUST FAIL!
        bad_partial = out / ".cache" / "bad_partial.jsonl"
        bad_partial.write_text(json.dumps({
            "topic": "局部", "subject": "本人", "fact_type": "metric", "status": "completed", "period": "2026",
            "claim": "已节约80万元", "metric_detail": {"value": 80, "unit": "万元", "basis": "实际"},
            "sources": [{"source_type": "document", "file": "02_局部文档.docx", "loc": "P99", "quote": "已节约80万元", "content_hash": by_name["02_局部文档.docx"]["sha256"]}],
            "verify_state": "confirmed",
        }, ensure_ascii=False) + "\n", encoding="utf-8")
        r_bp = run_py(FACT_SCRIPT, ["upsert", "--output", str(out), "--input", str(bad_partial)], expect_ok=False)
        assert "not found" in r_bp.stderr or "not present" in r_bp.stderr

        # Bug 3 check: 09_待收紧文档.md later gets secret marker -> re-scan -> ack-pause -> reconcile -> render ->
        # F-001 & quote PURGED from internal store & new release!
        purge_doc.write_text("# 专项记录\n内部资料，不得外传。\n完成接口压测 12 次。\n", encoding="utf-8")
        r_p3 = json.loads(run_py(SCAN_SCRIPT, ["scan", "--sources", str(src), "--output", str(out), "--exclude-dirs", "secret_skip"]).stdout)
        run_py(FACT_SCRIPT, ["ack-pause", "--output", str(out), "--scan-id", r_p3["scan_id"], "--note", "测试放行"])
        # render MUST refuse unreconciled secret drift before reconcile!
        run_py(FACT_SCRIPT, ["prepare-review", "--output", str(out)], expect_ok=False)
        run_py(FACT_SCRIPT, ["reconcile", "--output", str(out)])
        rel_b3 = publish_via_review(out)
        rel_dir_b3 = Path(str(rel_b3["release_dir"]))
        assert "完成接口压测 12 次" not in (out / "facts.jsonl").read_text(encoding="utf-8")
        assert "完成接口压测 12 次" not in (rel_dir_b3 / "年度工作事实库.md").read_text(encoding="utf-8")
        assert "完成接口压测 12 次" not in (rel_dir_b3 / "年度工作台账.csv").read_text(encoding="utf-8-sig")

        # Bug 7 check: incomplete store (missing facts.jsonl) MUST fail upsert!
        f_bak = (out / "facts.jsonl").read_bytes()
        (out / "facts.jsonl").unlink()
        run_py(FACT_SCRIPT, ["upsert", "--output", str(out), "--input", str(mb_file)], expect_ok=False)
        (out / "facts.jsonl").write_bytes(f_bak)

        # Bug 8 check: simulate mid-commit crash (.store_txn.json with relative paths + pre_state) ->
        # validate is strictly ZERO-WRITE and refuses pending txn; recover replays it cleanly!
        dec_bytes_old = (out / "user_decisions.json").read_bytes()
        old_dec_sha = hashlib.sha256(dec_bytes_old).hexdigest()
        dec_obj = json.loads(dec_bytes_old.decode("utf-8"))
        dec_obj["decisions"]["F-002"]["reason"] = "crash_recovered_reason"
        new_dec_str = json.dumps(dec_obj, ensure_ascii=False, indent=2)
        staged_dec = out / ".txn_1_crash"
        staged_dec.write_text(new_dec_str, encoding="utf-8")
        # Legacy txn missing pre_state MUST be refused when target doesn't match exp_sha!
        (out / ".store_txn.json").write_text(json.dumps({
            "state": "prepared",
            "ops": [{"staged": ".txn_1_crash", "target": "user_decisions.json", "sha256": hashlib.sha256(new_dec_str.encode("utf-8")).hexdigest()}],
        }), encoding="utf-8")
        run_py(FACT_SCRIPT, ["recover", "--output", str(out)], expect_ok=False)
        assert (out / "user_decisions.json").read_bytes() == dec_bytes_old

        # Valid txn WITH accurate pre_state recovers cleanly
        (out / ".store_txn.json").write_text(json.dumps({
            "state": "prepared",
            "ops": [{
                "staged": ".txn_1_crash",
                "target": "user_decisions.json",
                "sha256": hashlib.sha256(new_dec_str.encode("utf-8")).hexdigest(),
                "pre_state": {"existed": True, "sha256": old_dec_sha},
            }],
        }), encoding="utf-8")
        run_py(FACT_SCRIPT, ["validate", "--output", str(out)], expect_ok=False)
        assert (out / ".store_txn.json").exists()
        run_py(FACT_SCRIPT, ["recover", "--output", str(out)])
        run_py(FACT_SCRIPT, ["validate", "--output", str(out)])
        assert "crash_recovered_reason" in (out / "user_decisions.json").read_text(encoding="utf-8")
        assert not (out / ".store_txn.json").exists()

        # Round-3 #8 checks: out-of-store txn target, non-.txn staged name, & unrecoverable txn MUST fail & preserve .store_txn.json!
        (out / ".store_txn.json").write_text(json.dumps({
            "state": "prepared",
            "ops": [{"staged": ".txn_1_crash", "target": "../escape.txt", "sha256": hashlib.sha256(b"x").hexdigest()}],
        }), encoding="utf-8")
        run_py(FACT_SCRIPT, ["recover", "--output", str(out)], expect_ok=False)
        assert (out / ".store_txn.json").exists()

        # Non-.txn staged filename pointing to meta.json while target is valid MUST refuse & preserve meta.json!
        meta_bytes_before = (out / "meta.json").read_bytes()
        (out / ".store_txn.json").write_text(json.dumps({
            "state": "prepared",
            "ops": [{"staged": "meta.json", "target": "user_decisions.json", "sha256": hashlib.sha256((out / "user_decisions.json").read_bytes()).hexdigest()}],
        }), encoding="utf-8")
        run_py(FACT_SCRIPT, ["recover", "--output", str(out)], expect_ok=False)
        assert (out / "meta.json").read_bytes() == meta_bytes_before and (out / ".store_txn.json").exists()

        # Round-4 Major-3: symlink .txn_1_sym -> meta.json MUST be refused without deleting meta.json!
        sym_staged = out / ".txn_1_sym"
        sym_staged.symlink_to(out / "meta.json")
        (out / ".store_txn.json").write_text(json.dumps({
            "state": "prepared",
            "ops": [{"staged": ".txn_1_sym", "target": "user_decisions.json", "sha256": hashlib.sha256((out / "user_decisions.json").read_bytes()).hexdigest()}],
        }), encoding="utf-8")
        run_py(FACT_SCRIPT, ["validate", "--output", str(out)], expect_ok=False)
        run_py(FACT_SCRIPT, ["recover", "--output", str(out)], expect_ok=False)
        assert (out / "meta.json").read_bytes() == meta_bytes_before and (out / ".store_txn.json").exists()
        sym_staged.unlink()
        (out / ".store_txn.json").unlink()

        # Round-3 #7 check: init on partial/incomplete existing store MUST fail instead of creating empty files!
        partial_store = tmp_path / "incomplete_store"
        partial_store.mkdir()
        (partial_store / "meta.json").write_text('{"schema_version":"1.2","subject_person":"a","report_period":"2026"}', encoding="utf-8")
        run_py(FACT_SCRIPT, ["init", "--output", str(partial_store)], expect_ok=False)
        assert not (partial_store / "facts.jsonl").exists()

        # Round-3 #2 check: L99 and L2-99 on 2-line file MUST fail upsert; CW2 on wide 2-row sheet MUST succeed end-to-end!
        for bad_l in ("L99", "L2-99"):
            bad_line_loc = out / ".cache" / "bad_line.jsonl"
            bad_line_loc.write_text(json.dumps({
                "topic": "A", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026-03",
                "claim": "行号越界测试", "metric_detail": None,
                "sources": [{"source_type": "document", "file": "01_3月周报.md", "loc": bad_l, "quote": "本周参与了客服机器人试点的接口联调", "content_hash": by_name["01_3月周报.md"]["sha256"]}],
                "verify_state": "confirmed",
            }, ensure_ascii=False) + "\n", encoding="utf-8")
            r_bl = run_py(FACT_SCRIPT, ["upsert", "--output", str(out), "--input", str(bad_line_loc)], expect_ok=False)
            assert "out of range" in r_bl.stderr

        # Round-4 & Round-5 Excel checks:
        # - Sheet:成本!$C$2 and Sheet:成本 R99 quoting 80 MUST FAIL!
        # - C2=-80 and C2=180 MUST REJECT quote '80', while C2=80.0 MUST ACCEPT quote '80'!
        bva_src = tmp_path / "bva_src"
        bva_out = tmp_path / "bva_out"
        bva_src.mkdir()
        make_xlsx(bva_src / "成本.xlsx", {"成本": [["指标", "预算", "实际"], ["节约额", 80, 0]]})
        make_xlsx(bva_src / "负号与扩展.xlsx", {"成本": [["指标", "预算", "实际"], ["偏差", 80, -80], ["放大", 80, 180], ["实绩", 80, 80.0]]})
        r_bva3 = json.loads(run_py(SCAN_SCRIPT, ["scan", "--sources", str(bva_src), "--output", str(bva_out)]).stdout)
        run_py(FACT_SCRIPT, ["ack-pause", "--output", str(bva_out), "--scan-id", r_bva3["scan_id"], "--note", "测试放行"])
        bm = {Path(f["path"]).name: f for f in json.loads((bva_out / ".cache" / "manifest.json").read_text(encoding="utf-8"))["files"]}
        run_py(FACT_SCRIPT, ["init", "--output", str(bva_out), "--role", "研发", "--period", "2026"])
        for bad_loc in ("Sheet:成本!C2", "Sheet:成本!$C$2", "Sheet:成本 R99"):
            bad_cell = bva_out / ".cache" / "bad_cell.jsonl"
            bad_cell.write_text(json.dumps({
                "topic": "降本", "subject": "团队", "fact_type": "metric", "status": "completed", "period": "2026",
                "claim": "实际节约80万元", "metric_detail": {"value": 80, "unit": "万元", "basis": "实际"},
                "sources": [{"source_type": "document", "file": "成本.xlsx", "loc": bad_loc, "quote": "80", "content_hash": bm["成本.xlsx"]["sha256"]}],
                "verify_state": "confirmed",
            }, ensure_ascii=False) + "\n", encoding="utf-8")
            run_py(FACT_SCRIPT, ["upsert", "--output", str(bva_out), "--input", str(bad_cell)], expect_ok=False)

        for bad_num_loc in ("Sheet:成本!$C$2", "Sheet:成本!$C$3"):
            bad_num = bva_out / ".cache" / "bad_num.jsonl"
            bad_num.write_text(json.dumps({
                "topic": "降本", "subject": "团队", "fact_type": "metric", "status": "completed", "period": "2026",
                "claim": "实际节约80万元", "metric_detail": {"value": 80, "unit": "万元", "basis": "实际"},
                "sources": [{"source_type": "document", "file": "负号与扩展.xlsx", "loc": bad_num_loc, "quote": "80", "content_hash": bm["负号与扩展.xlsx"]["sha256"]}],
                "verify_state": "confirmed",
            }, ensure_ascii=False) + "\n", encoding="utf-8")
            run_py(FACT_SCRIPT, ["upsert", "--output", str(bva_out), "--input", str(bad_num)], expect_ok=False)

        good_num = bva_out / ".cache" / "good_num.jsonl"
        good_num.write_text(json.dumps({
            "topic": "降本", "subject": "团队", "fact_type": "metric", "status": "completed", "period": "2026",
            "claim": "实绩为80万元", "metric_detail": {"value": 80, "unit": "万元", "basis": "实际"},
            "sources": [{"source_type": "document", "file": "负号与扩展.xlsx", "loc": "Sheet:成本!$C$4", "quote": "80", "content_hash": bm["负号与扩展.xlsx"]["sha256"]}],
            "verify_state": "confirmed",
        }, ensure_ascii=False) + "\n", encoding="utf-8")
        run_py(FACT_SCRIPT, ["upsert", "--output", str(bva_out), "--input", str(good_num)])
        run_py(FACT_SCRIPT, ["validate", "--output", str(bva_out)])

        # Round-6 Excel checks (Codex Round-5 findings):
        # (a) Sheet-only loc 'Sheet:成本' with only -180 / -180万元 MUST REJECT quote '80' and '80万元'!
        # (b) Unit-bearing numeric quote '80万元' MUST REJECT '-180万元', MUST ACCEPT '实际节约80万元'!
        # (c) Delimiter semantics: 'Sheet:成本 R2' (whole row 2 -> hits C2='80') and '成本:C2' MUST ACCEPT, while '成本!R2' (Col R row 2) MUST REJECT!
        make_xlsx(bva_src / "负号整表.xlsx", {"成本": [["指标", "实际", "金额"], ["偏差", -180, "-180万元"]]})
        make_xlsx(bva_src / "单位与正负.xlsx", {"成本": [["指标", "实际", "说明"], ["偏差", "-180万元", "实际节约80万元"]]})
        r_bva3 = json.loads(run_py(SCAN_SCRIPT, ["scan", "--sources", str(bva_src), "--output", str(bva_out)]).stdout)
        run_py(FACT_SCRIPT, ["ack-pause", "--output", str(bva_out), "--scan-id", r_bva3["scan_id"], "--note", "测试放行"])
        bm2 = {Path(f["path"]).name: f for f in json.loads((bva_out / ".cache" / "manifest.json").read_text(encoding="utf-8"))["files"]}

        for bad_target, bad_loc, bad_q in [
            ("负号整表.xlsx", "Sheet:成本", "80"),
            ("负号整表.xlsx", "Sheet:成本", "80万元"),
            ("单位与正负.xlsx", "Sheet:成本!B2", "80万元"),
            ("成本.xlsx", "成本!R2", "80"),
            ("成本.xlsx", "Sheet:成本!R2", "80"),
            ("成本.xlsx", "成本:C2", "80"),
            ("成本.xlsx", "成本!", "80"),
            ("成本.xlsx", "成本:", "80"),
            ("成本.xlsx", "Sheet:成本!", "80"),
            ("成本.xlsx", "Sheet:成本,", "80"),
        ]:
            bf = bva_out / ".cache" / "bad_r6.jsonl"
            bf.write_text(json.dumps({
                "topic": "降本", "subject": "团队", "fact_type": "metric", "status": "completed", "period": "2026",
                "claim": "边界校验测试", "metric_detail": {"value": 80, "unit": "万元", "basis": "实际"},
                "sources": [{"source_type": "document", "file": bad_target, "loc": bad_loc, "quote": bad_q, "content_hash": bm2[bad_target]["sha256"]}],
                "verify_state": "confirmed",
            }, ensure_ascii=False) + "\n", encoding="utf-8")
            run_py(FACT_SCRIPT, ["upsert", "--output", str(bva_out), "--input", str(bf)], expect_ok=False)

        # Round-6 (f)-(k): uncached/cached formula branch leak, fullwidth minus U+FF0D, 99.999% & 0"%" percent,
        # bool formula secret detection + branch isolation, and tab vs space in 8\t0万元 vs 80 万元!
        adv_xlsx = bva_src / "公式与百分比与全角.xlsx"
        with zipfile.ZipFile(adv_xlsx, "w", zipfile.ZIP_DEFLATED) as azf:
            azf.writestr("xl/workbook.xml", '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="成本" sheetId="1" r:id="rId1"/></sheets></workbook>')
            azf.writestr("xl/_rels/workbook.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
            azf.writestr("xl/styles.xml", '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="14"><numFmt numFmtId="164" formatCode="0.000%"/><numFmt numFmtId="165" formatCode="0&quot;%&quot;"/><numFmt numFmtId="166" formatCode="0%"/><numFmt numFmtId="167" formatCode="0&quot;%&quot;;0%"/><numFmt numFmtId="168" formatCode="0_%"/><numFmt numFmtId="169" formatCode="0,&quot;%&quot;"/><numFmt numFmtId="170" formatCode="0,,&quot;%&quot;"/><numFmt numFmtId="171" formatCode="0&quot;元（含13%税）&quot;"/><numFmt numFmtId="172" formatCode="-0&quot;万元&quot;"/><numFmt numFmtId="173" formatCode="0;0"/><numFmt numFmtId="174" formatCode="0&quot;万元&quot;;0&quot;万元&quot;-"/><numFmt numFmtId="175" formatCode="0&quot;万元&quot;;&quot;(&quot;0&quot;万元)&quot;"/><numFmt numFmtId="176" formatCode="0&quot;万元&quot;;(0&quot;万元&quot;)"/><numFmt numFmtId="177" formatCode="0&quot;万元&quot;;&quot;（&quot;0&quot;万元）&quot;"/></numFmts><cellXfs count="15"><xf numFmtId="0"/><xf numFmtId="164" applyNumberFormat="1"/><xf numFmtId="165" applyNumberFormat="1"/><xf numFmtId="166" applyNumberFormat="1"/><xf numFmtId="167" applyNumberFormat="1"/><xf numFmtId="168" applyNumberFormat="1"/><xf numFmtId="169" applyNumberFormat="1"/><xf numFmtId="170" applyNumberFormat="1"/><xf numFmtId="171" applyNumberFormat="1"/><xf numFmtId="172" applyNumberFormat="1"/><xf numFmtId="173" applyNumberFormat="1"/><xf numFmtId="174" applyNumberFormat="1"/><xf numFmtId="175" applyNumberFormat="1"/><xf numFmtId="176" applyNumberFormat="1"/><xf numFmtId="177" applyNumberFormat="1"/></cellXfs></styleSheet>')
            azf.writestr("xl/sharedStrings.xml", '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>－80万元</t></si><si><t>项目甲</t></si></sst>')
            azf.writestr("xl/worksheets/sheet1.xml", (
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
                '<row r="1">'
                '<c r="A1" t="s"><v>0</v></c>'
                '<c r="B1" t="n" s="1"><v>0.99999</v></c>'
                '<c r="C1"><f>IF(FALSE,"实际节约80万元","尚未节约")</f></c>'
                '<c r="D1" t="str"><f>IF(FALSE,"实际节约80万元","尚未节约")</f><v>尚未节约</v></c>'
                '<c r="E1" t="n" s="2"><v>80</v></c>'
                '<c r="F1" t="n" s="3"><v>0.8</v></c>'
                '<c r="G1" t="b"><f>ISNUMBER(SEARCH("质量目标",A1))</f><v>0</v></c>'
                '<c r="H1" t="n" s="4"><v>80</v></c>'
                '<c r="I1" t="n" s="5"><v>80</v></c>'
                '<c r="J1" t="n" s="6"><v>80000</v></c>'
                '<c r="K1" t="n" s="7"><v>80000000</v></c>'
                '<c r="L1" t="n" s="8"><v>80</v></c>'
                '<c r="M1" t="n" s="9"><v>80</v></c>'
                '<c r="N1" t="n" s="10"><v>-80</v></c>'
                '<c r="O1" t="n" s="11"><v>-80</v></c>'
                '</row>'
                '<row r="2"><c r="A2" t="s"><v>1</v></c><c r="B2" t="n" s="12"><v>-80</v></c><c r="C2" t="n" s="13"><v>-80</v></c><c r="D2" t="n" s="14"><v>-80</v></c></row>'
                '</sheetData></worksheet>'
            ))
        sec_bool_xlsx = bva_src / "布尔公式涉密.xlsx"
        with zipfile.ZipFile(sec_bool_xlsx, "w", zipfile.ZIP_DEFLATED) as bzf:
            bzf.writestr("xl/workbook.xml", '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>')
            bzf.writestr("xl/_rels/workbook.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
            bzf.writestr("xl/worksheets/sheet1.xml", (
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
                '<row r="1"><c r="A1" t="b"><f>ISNUMBER(SEARCH("内部资料",B1))</f><v>0</v></c></row>'
                '</sheetData></worksheet>'
            ))
        (bva_src / "全角负号文档.md").write_text("本期偏差金额：－80万元。\n", encoding="utf-8")
        (bva_src / "制表符边界.md").write_text("项目编号\t节约金额\n8\t0万元\n实际\t80 万元\n", encoding="utf-8")
        (bva_src / "台账金额.csv").write_text('项目甲,80万元\n项目乙,"1,800万元"\n', encoding="utf-8")
        (bva_src / "跨行台账.csv").write_text('项目甲,"年度\n累计1,800万元"\n', encoding="utf-8")
        (bva_src / "截断与空行台账.csv").write_text(("x" * 11996) + ",18000\n\n", encoding="utf-8")
        (bva_src / "截断文本.txt").write_text(("x" * 11996) + ",18000\n", encoding="utf-8")
        (bva_src / "截断文档.md").write_text(("x" * 11996) + ",18000\n", encoding="utf-8")
        (bva_src / "截断网页.html").write_text("<p>" + ("x" * 11991) + " 金额为1,800,000元</p>", encoding="utf-8")
        (bva_src / "首空行台账.csv").write_text("\n甲,80万元\n", encoding="utf-8")
        (bva_src / "超长列台账.csv").write_text(('"' + ("x" * 131073) + '",80万元\n'), encoding="utf-8")
        (bva_src / "单CR换行.csv").write_bytes("项目甲,1\r项目乙,80万元\r".encode("utf-8"))
        gap_xlsx = bva_src / "跨格缺口台账.xlsx"
        with zipfile.ZipFile(gap_xlsx, "w", zipfile.ZIP_DEFLATED) as gzf:
            gzf.writestr("xl/workbook.xml", '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="成本" sheetId="1" r:id="rId1"/></sheets></workbook>')
            gzf.writestr("xl/_rels/workbook.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
            gzf.writestr("xl/styles.xml", '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="0&quot;万元&quot;"/></numFmts><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="164" applyNumberFormat="1"/></cellXfs></styleSheet>')
            gzf.writestr("xl/sharedStrings.xml", '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>项目甲</t></si></sst>')
            gzf.writestr("xl/worksheets/sheet1.xml", (
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
                '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="C1" t="n" s="1"><v>80</v></c></row>'
                '<row r="2"><c r="A2" t="s"><v>0</v></c><c r="B2"><f>SUM(D2:E2)</f></c><c r="C2" t="n" s="1"><v>80</v></c></row>'
                '</sheetData></worksheet>'
            ))
        r_bva3 = json.loads(run_py(SCAN_SCRIPT, ["scan", "--sources", str(bva_src), "--output", str(bva_out)]).stdout)
        run_py(FACT_SCRIPT, ["ack-pause", "--output", str(bva_out), "--scan-id", r_bva3["scan_id"], "--note", "测试放行"])
        bm3 = {Path(f["path"]).name: f for f in json.loads((bva_out / ".cache" / "manifest.json").read_text(encoding="utf-8"))["files"]}
        assert bm3["布尔公式涉密.xlsx"]["withheld_for_secret"] is True, bm3["布尔公式涉密.xlsx"]
        assert bm3["截断与空行台账.csv"]["status"] == "partial", bm3["截断与空行台账.csv"]
        assert bm3["截断文本.txt"]["status"] == "partial" and bm3["截断文档.md"]["status"] == "partial"
        for bad_t, bad_l, bad_q in [
            ("公式与百分比与全角.xlsx", "Sheet:成本!A1", "80万元"),
            ("公式与百分比与全角.xlsx", "Sheet:成本!B1", "100%"),
            ("公式与百分比与全角.xlsx", "Sheet:成本!C1", "实际节约80万元"),
            ("公式与百分比与全角.xlsx", "Sheet:成本!D1", "实际节约80万元"),
            ("公式与百分比与全角.xlsx", "Sheet:成本!E1", "8000%"),
            ("公式与百分比与全角.xlsx", "Sheet:成本!F1", "8000%"),
            ("公式与百分比与全角.xlsx", "Sheet:成本!G1", "质量目标"),
            ("公式与百分比与全角.xlsx", "Sheet:成本!H1", "8000%"),
            ("公式与百分比与全角.xlsx", "Sheet:成本!I1", "80%"),
            ("公式与百分比与全角.xlsx", "Sheet:成本!I1", "8000%"),
            ("公式与百分比与全角.xlsx", "Sheet:成本!J1", "80000%"),
            ("公式与百分比与全角.xlsx", "Sheet:成本!K1", "80000000%"),
            ("公式与百分比与全角.xlsx", "Sheet:成本!L1", "80%"),
            ("公式与百分比与全角.xlsx", "Sheet:成本!M1", "80万元"),
            ("公式与百分比与全角.xlsx", "Sheet:成本!N1", "-80"),
            ("公式与百分比与全角.xlsx", "Sheet:成本!O1", "80万元"),
            ("公式与百分比与全角.xlsx", "Sheet:成本!B2", "80万元"),
            ("公式与百分比与全角.xlsx", "Sheet:成本!C2", "80万元"),
            ("公式与百分比与全角.xlsx", "Sheet:成本!D2", "80万元"),
            ("公式与百分比与全角.xlsx", "Sheet:成本, R2", "80万元"),
            ("公式与百分比与全角.xlsx", "Sheet:成本, R2", "项目甲 | (80万元"),
            ("公式与百分比与全角.xlsx", "Sheet:成本, R2", "项目甲 | 80万元"),
            ("公式与百分比与全角.xlsx", "Sheet:成本", "80万元"),
            ("全角负号文档.md", "L1", "80万元"),
            ("制表符边界.md", "L2", "80万元"),
            ("台账金额.csv", "L2", "800万元"),
            ("跨行台账.csv", "L2", "800万元"),
            ("跨行台账.csv", "L2", "项目甲"),
            ("跨行台账.csv", "L1-2", "800万元"),
            ("跨格缺口台账.xlsx", "Sheet:成本, R1", "项目甲 | 80万元"),
            ("跨格缺口台账.xlsx", "Sheet:成本, R2", "项目甲 | 80万元"),
            ("跨格缺口台账.xlsx", "Sheet:成本", "项目甲 | 80万元"),
            ("截断与空行台账.csv", "L1", "180"),
            ("截断文本.txt", "L1", "180"),
            ("截断文档.md", "L1", "180"),
            ("截断网页.html", "L1", "金额为1"),
            ("首空行台账.csv", "L1", "80万元"),
        ]:
            bf2 = bva_out / ".cache" / "bad_adv.jsonl"
            bf2.write_text(json.dumps({
                "topic": "边界", "subject": "团队", "fact_type": "metric", "status": "completed", "period": "2026",
                "claim": "严禁错误通过", "metric_detail": {"value": 80, "unit": "万元", "basis": "测试"},
                "sources": [{"source_type": "document", "file": bad_t, "loc": bad_l, "quote": bad_q, "content_hash": bm3[bad_t]["sha256"]}],
                "verify_state": "confirmed",
            }, ensure_ascii=False) + "\n", encoding="utf-8")
            run_py(FACT_SCRIPT, ["upsert", "--output", str(bva_out), "--input", str(bf2)], expect_ok=False)

        for ok_t, ok_l, ok_q, ok_u, ok_v in [
            ("公式与百分比与全角.xlsx", "Sheet:成本!B1", "99.999%", "%", 99.999),
            ("公式与百分比与全角.xlsx", "Sheet:成本!E1", "80%", "%", 80),
            ("公式与百分比与全角.xlsx", "Sheet:成本!F1", "80%", "%", 80),
            ("公式与百分比与全角.xlsx", "Sheet:成本!H1", "80%", "%", 80),
            ("公式与百分比与全角.xlsx", "Sheet:成本!I1", "80", "个", 80),
            ("公式与百分比与全角.xlsx", "Sheet:成本!J1", "80%", "%", 80),
            ("公式与百分比与全角.xlsx", "Sheet:成本!K1", "80%", "%", 80),
            ("公式与百分比与全角.xlsx", "Sheet:成本!L1", "80元（含13%税）", "元", 80),
            ("公式与百分比与全角.xlsx", "Sheet:成本!M1", "-80万元", "万元", -80),
            ("公式与百分比与全角.xlsx", "Sheet:成本!N1", "80", "个", 80),
            ("公式与百分比与全角.xlsx", "Sheet:成本!O1", "80万元-", "万元", -80),
            ("公式与百分比与全角.xlsx", "Sheet:成本!B2", "(80万元)", "万元", -80),
            ("公式与百分比与全角.xlsx", "Sheet:成本!C2", "(80万元)", "万元", -80),
            ("公式与百分比与全角.xlsx", "Sheet:成本!D2", "（80万元）", "万元", -80),
            ("公式与百分比与全角.xlsx", "Sheet:成本, R2", "(80万元)", "万元", -80),
            ("公式与百分比与全角.xlsx", "Sheet:成本, R2", "（80万元）", "万元", -80),
            ("公式与百分比与全角.xlsx", "Sheet:成本, R2", "项目甲 | (80万元)", "万元", -80),
            ("公式与百分比与全角.xlsx", "Sheet:成本", "(80万元)", "万元", -80),
            ("公式与百分比与全角.xlsx", "Sheet:成本", "（80万元）", "万元", -80),
            ("制表符边界.md", "L3", "80万元", "万元", 80),
            ("台账金额.csv", "L1", "80万元", "万元", 80),
            ("台账金额.csv", "L2", "1,800万元", "万元", 1800),
            ("跨行台账.csv", "L2", "1,800万元", "万元", 1800),
            ("跨行台账.csv", "L1-2", "1,800万元", "万元", 1800),
            ("截断与空行台账.csv", "L1", "18000", "件", 18000),
            ("截断文本.txt", "L1", "18000", "件", 18000),
            ("截断文档.md", "L1", "18000", "件", 18000),
            ("截断网页.html", "L1", "金额为1,800,000元", "元", 1800000),
            ("首空行台账.csv", "L2", "80万元", "万元", 80),
            ("超长列台账.csv", "L1", "80万元", "万元", 80),
            ("单CR换行.csv", "L2", "80万元", "万元", 80),
        ]:
            ok_adv = bva_out / ".cache" / "ok_adv.jsonl"
            ok_adv.write_text(json.dumps({
                "topic": "达标率", "subject": "团队", "fact_type": "metric", "status": "completed", "period": "2026",
                "claim": f"正向-{ok_t}-{ok_l}", "metric_detail": {"value": ok_v, "unit": ok_u, "basis": "实测"},
                "sources": [{"source_type": "document", "file": ok_t, "loc": ok_l, "quote": ok_q, "content_hash": bm3[ok_t]["sha256"]}],
                "verify_state": "confirmed",
            }, ensure_ascii=False) + "\n", encoding="utf-8")
            run_py(FACT_SCRIPT, ["upsert", "--output", str(bva_out), "--input", str(ok_adv)])

        for ok_target, ok_loc, ok_q in [
            ("单位与正负.xlsx", "Sheet:成本!C2", "80万元"),
            ("成本.xlsx", "Sheet:成本", "80"),
            ("成本.xlsx", "Sheet:成本 R2", "80"),
            ("成本.xlsx", "Sheet:成本, R2", "80"),
            ("成本.xlsx", "成本:B2", "80"),
        ]:
            okf = bva_out / ".cache" / "ok_r6.jsonl"
            okf.write_text(json.dumps({
                "topic": "降本", "subject": "团队", "fact_type": "metric", "status": "completed", "period": "2026",
                "claim": f"正向校验-{ok_loc}-{ok_q}", "metric_detail": {"value": 80, "unit": "万元", "basis": "实际"},
                "sources": [{"source_type": "document", "file": ok_target, "loc": ok_loc, "quote": ok_q, "content_hash": bm2[ok_target]["sha256"]}],
                "verify_state": "confirmed",
            }, ensure_ascii=False) + "\n", encoding="utf-8")
            run_py(FACT_SCRIPT, ["upsert", "--output", str(bva_out), "--input", str(okf)])
        run_py(FACT_SCRIPT, ["validate", "--output", str(bva_out)])

        # Round-3 #9 check: 2-row wide sheet (101 cols) marked partial, CW2=8888 verified & rendered end-to-end!
        assert by_name["05_宽表与1904日期.xlsx"]["status"] == "partial"
        wide_batch = out / ".cache" / "wide_cw2.jsonl"
        wide_batch.write_text(json.dumps({
            "topic": "宽表指标", "subject": "团队", "fact_type": "metric", "status": "completed", "period": "2026",
            "claim": "第101列CW2指标为8888", "metric_detail": {"value": 8888, "unit": "件", "basis": "宽表CW2实测"},
            "sources": [{"source_type": "document", "file": str(src / "05_宽表与1904日期.xlsx"), "loc": "Sheet:宽表!CW2", "quote": "8888", "content_hash": by_name["05_宽表与1904日期.xlsx"]["sha256"]}],
            "verify_state": "confirmed",
        }, ensure_ascii=False) + "\n", encoding="utf-8")
        run_py(FACT_SCRIPT, ["upsert", "--output", str(out), "--input", str(wide_batch)])
        wide_rel = publish_via_review(out)
        assert "第101列CW2指标为8888" in (Path(str(wide_rel["release_dir"])) / "年度工作事实库.md").read_text(encoding="utf-8")

        # Round-3 #4 check: corrupt sharedStrings.xml in xlsx MUST fail secret check and refuse read-excel!
        bad_ss_xlsx = tmp_path / "corrupt_ss.xlsx"
        make_xlsx(bad_ss_xlsx, {"Sheet1": [["标题", "数值"], ["正常", 80]]})
        buf = io.BytesIO()
        with zipfile.ZipFile(bad_ss_xlsx, "r") as zin, zipfile.ZipFile(buf, "w") as zout:
            for item in zin.infolist():
                if item.filename == "xl/sharedStrings.xml":
                    zout.writestr(item, b"<broken_xml")
                else:
                    zout.writestr(item, zin.read(item.filename))
        bad_ss_xlsx.write_bytes(buf.getvalue())
        run_py(SCAN_SCRIPT, ["read-excel", "--file", str(bad_ss_xlsx)], expect_ok=False)

        # Round-4 #4 check: missing sharedStrings.xml while worksheet still references t="s" MUST fail closed!
        miss_ss_xlsx = tmp_path / "missing_ss.xlsx"
        make_xlsx(miss_ss_xlsx, {"Sheet1": [["标题", "数值"], ["正常", 8888]]})
        buf2 = io.BytesIO()
        with zipfile.ZipFile(miss_ss_xlsx, "r") as zin, zipfile.ZipFile(buf2, "w") as zout:
            for item in zin.infolist():
                if item.filename != "xl/sharedStrings.xml":
                    zout.writestr(item, zin.read(item.filename))
        miss_ss_xlsx.write_bytes(buf2.getvalue())
        run_py(SCAN_SCRIPT, ["read-excel", "--file", str(miss_ss_xlsx)], expect_ok=False)

        # Round-3 & Round-4 #3 checks:
        # (a) mixed-source fact with restricted sheet + user_statement purged completely;
        # (b) excluding whole subdirectory purges previously ingested facts (including inside outer ZIP!) AND blocks read-excel --output!
        # (c) manually excluded fact whose source dir is later excluded gets redacted in user_decisions.json & inventory MD even via standalone reconcile (no render!);
        # (d) topic/subject/period free text also redacted in user_decisions.json;
        # (e) two same-basename files in different dirs (dir_a/周报.md vs dir_b/周报.md) exclude ONLY the excluded dir's fact;
        # (f) repeated render does NOT bump store_version!
        mix_src = tmp_path / "mix_src"
        mix_out = tmp_path / "mix_out"
        (mix_src / "later_excluded").mkdir(parents=True)
        (mix_src / "kept_dir").mkdir(parents=True)
        cost_md = mix_src / "cost_sheet.md"
        cost_md.write_text("成本测算：预计费用明细80万元。\n", encoding="utf-8")
        ex_md = mix_src / "later_excluded" / "周报.md"
        ex_md.write_text("被排除目录周报里的交付记录。\n", encoding="utf-8")
        kept_md = mix_src / "kept_dir" / "周报.md"
        kept_md.write_text("保留目录周报里的合法成果。\n", encoding="utf-8")
        ex_xls = mix_src / "later_excluded" / "sub_sheet.xlsx"
        make_xlsx(ex_xls, {"Sheet1": [["指标", "值"], ["正常指标", 999]]})
        ex_zip = mix_src / "later_excluded" / "bundle.zip"
        with zipfile.ZipFile(ex_zip, "w") as ezf:
            ezf.writestr("inner_note.md", "压缩包里在排除目录中的88万元记录。\n")
        man_ex_md = mix_src / "later_excluded" / "manual_ex.md"
        man_ex_md.write_text("人工先排除的77万元敏感测算。\n", encoding="utf-8")

        run_py(SCAN_SCRIPT, ["scan", "--sources", str(mix_src), "--output", str(mix_out)])
        m_files = json.loads((mix_out / ".cache" / "manifest.json").read_text(encoding="utf-8"))["files"]
        by_rel = {f["path"]: f for f in m_files}
        mm = {Path(f["path"].split("::")[-1]).name: f for f in m_files}
        run_py(FACT_SCRIPT, ["init", "--output", str(mix_out), "--role", "研发", "--period", "2026"])
        mb2 = mix_out / ".cache" / "mb2.jsonl"
        mb2.write_text("\n".join([
            json.dumps({
                "topic": "节约80万元专项", "subject": "团队", "fact_type": "metric", "status": "planned", "period": "2026",
                "claim": "费用明细80万元（本人参与试点）", "metric_detail": {"value": 80, "unit": "万元", "basis": "测算"},
                "sources": [
                    {"source_type": "document", "file": str(cost_md), "loc": "L1", "quote": "预计费用明细80万元", "content_hash": mm["cost_sheet.md"]["sha256"]},
                    {"source_type": "user_statement", "file": "用户口述", "loc": "对话补充", "quote": "参与试点", "content_hash": ""},
                ],
                "verify_state": "confirmed",
            }, ensure_ascii=False),
            json.dumps({
                "topic": "同名排除测试", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026",
                "claim": "被排除目录周报里的交付记录", "metric_detail": None,
                "sources": [{"source_type": "document", "file": "周报.md", "loc": "L1", "quote": "被排除目录周报里的交付记录", "content_hash": by_rel[str(ex_md.resolve())]["sha256"]}],
                "verify_state": "confirmed",
            }, ensure_ascii=False),
            json.dumps({
                "topic": "外层排除ZIP项目", "subject": "团队", "fact_type": "metric", "status": "planned", "period": "2026",
                "claim": "压缩包里88万元记录", "metric_detail": {"value": 88, "unit": "万元", "basis": "测算"},
                "sources": [{"source_type": "document", "file": mm["inner_note.md"]["path"], "loc": "L1", "quote": "压缩包里在排除目录中的88万元记录", "content_hash": mm["inner_note.md"]["sha256"]}],
                "verify_state": "confirmed",
            }, ensure_ascii=False),
            json.dumps({
                "topic": "人工排除77万元主题", "subject": "团队", "fact_type": "metric", "status": "planned", "period": "2026",
                "claim": "人工先排除的77万元敏感测算", "metric_detail": {"value": 77, "unit": "万元", "basis": "测算"},
                "sources": [{"source_type": "document", "file": str(man_ex_md), "loc": "L1", "quote": "人工先排除的77万元敏感测算", "content_hash": mm["manual_ex.md"]["sha256"]}],
                "verify_state": "confirmed",
            }, ensure_ascii=False),
            json.dumps({
                "topic": "同名保留测试", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026",
                "claim": "保留目录周报里的合法成果", "metric_detail": None,
                "sources": [{"source_type": "document", "file": "周报.md", "loc": "L1", "quote": "保留目录周报里的合法成果", "content_hash": by_rel[str(kept_md.resolve())]["sha256"]}],
                "verify_state": "confirmed",
            }, ensure_ascii=False),
        ]) + "\n", encoding="utf-8")
        run_py(FACT_SCRIPT, ["upsert", "--output", str(mix_out), "--input", str(mb2)])
        run_py(FACT_SCRIPT, ["apply-decision", "--output", str(mix_out), "--fact-id", "F-004", "--decision", "exclude", "--reason", "先手动排除"])
        # Pre-render old release v1 BEFORE tightening scope!
        rel_mix_v1 = publish_via_review(mix_out)
        v1_dir = Path(str(rel_mix_v1["release_dir"]))
        assert v1_dir.name == "版本_v1"
        assert "77万元" in (v1_dir / "文件归类与忽略清单.md").read_text(encoding="utf-8")
        v1_snap_before = dir_snapshot(v1_dir)

        # Now withhold cost_md AND exclude 'later_excluded' directory, then run scan -> ack-pause -> reconcile!
        cost_md.write_text("内部资料，不得外传。\n成本测算：预计费用明细80万元。\n", encoding="utf-8")
        r_mix2 = json.loads(run_py(SCAN_SCRIPT, ["scan", "--sources", str(mix_src), "--output", str(mix_out), "--exclude-dirs", "later_excluded"]).stdout)
        run_py(FACT_SCRIPT, ["ack-pause", "--output", str(mix_out), "--scan-id", r_mix2["scan_id"], "--note", "测试放行"])
        rec_res = json.loads(run_py(FACT_SCRIPT, ["reconcile", "--output", str(mix_out)]).stdout)

        # read-excel --output on excluded dir workbook MUST fail!
        run_py(SCAN_SCRIPT, ["read-excel", "--file", str(ex_xls), "--output", str(mix_out)], expect_ok=False)

        # Non-overwrite guarantee: v1_dir MUST be completely untouched on disk AND marked revoked in releases.json!
        assert dir_snapshot(v1_dir) == v1_snap_before, "reconcile modified previously delivered v1 release!"
        assert len(rec_res["revoked_releases"]) == 1 and rec_res["revoked_releases"][0]["version"] == "版本_v1"

        # Internal store MUST have purged ALL forbidden strings!
        for check_file in ("facts.jsonl", "user_decisions.json"):
            content_chk = (mix_out / check_file).read_text(encoding="utf-8")
            for forbidden in ("80万元", "被排除目录周报里的交付记录", "88万元", "77万元"):
                assert forbidden not in content_chk, f"'{forbidden}' leaked into {check_file} after reconcile: {content_chk}"

        # Publish clean v2 release and verify ALL forbidden strings absent from v2 while kept_dir survives!
        rel_mix_v2 = publish_via_review(mix_out)
        v2_dir = Path(str(rel_mix_v2["release_dir"]))
        assert v2_dir.name == "版本_v2"
        for check_file in ("年度工作事实库.md", "文件归类与忽略清单.md"):
            content_chk = (v2_dir / check_file).read_text(encoding="utf-8")
            for forbidden in ("80万元", "被排除目录周报里的交付记录", "88万元", "77万元"):
                assert forbidden not in content_chk, f"'{forbidden}' leaked into {check_file} in v2: {content_chk}"
        csv_chk = (v2_dir / "年度工作台账.csv").read_text(encoding="utf-8-sig")
        for forbidden in ("80万元", "被排除目录周报里的交付记录", "88万元", "77万元"):
            assert forbidden not in csv_chk, f"'{forbidden}' leaked into CSV in v2"
        assert "保留目录周报里的合法成果" in (v2_dir / "年度工作事实库.md").read_text(encoding="utf-8")

        # Repeated render MUST reuse v2 idempotently and NOT bump store_version or alter bytes!
        v_before = json.loads((mix_out / "meta.json").read_text(encoding="utf-8"))["store_version"]
        md_bytes_before = (v2_dir / "年度工作事实库.md").read_bytes()
        rel_mix_v2_again = publish_via_review(mix_out)
        assert rel_mix_v2_again["reused"] is True and rel_mix_v2_again["version"] == "版本_v2"
        v_after = json.loads((mix_out / "meta.json").read_text(encoding="utf-8"))["store_version"]
        assert v_after == v_before and (v2_dir / "年度工作事实库.md").read_bytes() == md_bytes_before, "Repeated render mutated store_version!"

        # Round-5 check updated for non-overwrite: user edits v2 CSV -> reconcile MUST NOT overwrite user's v2 CSV,
        # revokes v2, and subsequent prepare-review + render emits clean v3!
        user_edited_csv = v2_dir / "年度工作台账.csv"
        user_edited_csv.write_text("\ufeff用户手工批注保留内容\n", encoding="utf-8")
        run_py(FACT_SCRIPT, ["reconcile", "--output", str(mix_out)])
        assert "用户手工批注保留内容" in user_edited_csv.read_text(encoding="utf-8-sig")

        # (2) Sheet name containing sensitive string in archived loc -> MUST be redacted in user_decisions.json!
        s_src2 = tmp_path / "sheet_redact_src"
        s_out2 = tmp_path / "sheet_redact_out"
        s_src2.mkdir()
        make_xlsx(s_src2 / "指标.xlsx", {"预计节约80万元": [["项", "值"], ["正常项", 10]]})
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(s_src2), "--output", str(s_out2)])
        sm2 = json.loads((s_out2 / ".cache" / "manifest.json").read_text(encoding="utf-8"))["files"][0]
        run_py(FACT_SCRIPT, ["init", "--output", str(s_out2), "--role", "研发", "--period", "2026"])
        sb2 = s_out2 / ".cache" / "sb2.jsonl"
        sb2.write_text(json.dumps({
            "topic": "正常项", "subject": "团队", "fact_type": "metric", "status": "completed", "period": "2026",
            "claim": "正常项为10", "metric_detail": {"value": 10, "unit": "个", "basis": "实测"},
            "sources": [{"source_type": "document", "file": "指标.xlsx", "loc": "Sheet:预计节约80万元!B2", "quote": "10", "content_hash": sm2["sha256"]}],
            "verify_state": "confirmed",
        }, ensure_ascii=False) + "\n", encoding="utf-8")
        run_py(FACT_SCRIPT, ["upsert", "--output", str(s_out2), "--input", str(sb2)])
        make_xlsx(s_src2 / "指标.xlsx", {"预计节约80万元": [["项", "值"], ["内部资料", 10]]})
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(s_src2), "--output", str(s_out2)])
        run_py(FACT_SCRIPT, ["reconcile", "--output", str(s_out2)])
        # Secret sheet scan triggered Checkpoint A; verify user_decisions redacted without needing ack first, and confirm ack-pause needed before upsert
        assert "80万元" not in (s_out2 / "user_decisions.json").read_text(encoding="utf-8")

        # (3) Same-basename files where one is modified AND withheld -> MUST purge ONLY the withheld one!
        dup_src2 = tmp_path / "dup_withhold_src"
        dup_out2 = tmp_path / "dup_withhold_out"
        (dup_src2 / "a_dir").mkdir(parents=True)
        (dup_src2 / "b_dir").mkdir(parents=True)
        a_rep = dup_src2 / "a_dir" / "周报.md"
        b_rep = dup_src2 / "b_dir" / "周报.md"
        a_rep.write_text("甲处交付完成。\n", encoding="utf-8")
        b_rep.write_text("乙处交付完成。\n", encoding="utf-8")
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(dup_src2), "--output", str(dup_out2)])
        dm2 = {f["path"]: f for f in json.loads((dup_out2 / ".cache" / "manifest.json").read_text(encoding="utf-8"))["files"]}
        run_py(FACT_SCRIPT, ["init", "--output", str(dup_out2), "--role", "研发", "--period", "2026"])
        db2 = dup_out2 / ".cache" / "db2.jsonl"
        db2.write_text("\n".join([
            json.dumps({"topic": "甲", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026", "claim": "甲处交付", "metric_detail": None, "sources": [{"source_type": "document", "file": "周报.md", "loc": "L1", "quote": "甲处交付完成", "content_hash": dm2[str(a_rep.resolve())]["sha256"]}], "verify_state": "confirmed"}, ensure_ascii=False),
            json.dumps({"topic": "乙", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026", "claim": "乙处交付", "metric_detail": None, "sources": [{"source_type": "document", "file": "周报.md", "loc": "L1", "quote": "乙处交付完成", "content_hash": dm2[str(b_rep.resolve())]["sha256"]}], "verify_state": "confirmed"}, ensure_ascii=False),
        ]) + "\n", encoding="utf-8")
        run_py(FACT_SCRIPT, ["upsert", "--output", str(dup_out2), "--input", str(db2)])
        a_rep.write_text("内部资料，不得外传。\n甲处交付完成。\n", encoding="utf-8")
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(dup_src2), "--output", str(dup_out2)])
        run_py(FACT_SCRIPT, ["reconcile", "--output", str(dup_out2)])
        f_after_w = (dup_out2 / "facts.jsonl").read_text(encoding="utf-8")
        assert "甲处交付" not in f_after_w and "乙处交付" in f_after_w
        assert "甲处交付" not in (dup_out2 / "user_decisions.json").read_text(encoding="utf-8")

        # (4) Same-basename files where A is DELETED on disk and B is modified+withheld ->
        #     A MUST stay in facts.jsonl as needs_confirm (NOT purged!), while B is purged/excluded!
        dup_src3 = tmp_path / "dup_del_src"
        dup_out3 = tmp_path / "dup_del_out"
        (dup_src3 / "a_dir").mkdir(parents=True)
        (dup_src3 / "b_dir").mkdir(parents=True)
        a_rep3 = dup_src3 / "a_dir" / "周报.md"
        b_rep3 = dup_src3 / "b_dir" / "周报.md"
        a_rep3.write_text("甲组已完成联调。\n", encoding="utf-8")
        b_rep3.write_text("乙组已完成上线。\n", encoding="utf-8")
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(dup_src3), "--output", str(dup_out3)])
        dm3 = {f["path"]: f for f in json.loads((dup_out3 / ".cache" / "manifest.json").read_text(encoding="utf-8"))["files"]}
        run_py(FACT_SCRIPT, ["init", "--output", str(dup_out3), "--role", "研发", "--period", "2026"])
        db3 = dup_out3 / ".cache" / "db3.jsonl"
        db3.write_text("\n".join([
            json.dumps({"topic": "甲", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026", "claim": "甲组联调完成", "metric_detail": None, "sources": [{"source_type": "document", "file": "周报.md", "loc": "L1", "quote": "甲组已完成联调", "content_hash": dm3[str(a_rep3.resolve())]["sha256"]}], "verify_state": "confirmed"}, ensure_ascii=False),
            json.dumps({"topic": "乙", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026", "claim": "乙组上线完成", "metric_detail": None, "sources": [{"source_type": "document", "file": "周报.md", "loc": "L1", "quote": "乙组已完成上线", "content_hash": dm3[str(b_rep3.resolve())]["sha256"]}], "verify_state": "confirmed"}, ensure_ascii=False),
        ]) + "\n", encoding="utf-8")
        run_py(FACT_SCRIPT, ["upsert", "--output", str(dup_out3), "--input", str(db3)])
        a_rep3.unlink()
        b_rep3.write_text("内部资料，不得外传。\n乙组已完成上线。\n", encoding="utf-8")
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(dup_src3), "--output", str(dup_out3)])
        run_py(FACT_SCRIPT, ["reconcile", "--output", str(dup_out3)])
        recs3 = [json.loads(line) for line in (dup_out3 / "facts.jsonl").read_text(encoding="utf-8").splitlines() if line.strip()]
        assert len(recs3) == 1 and recs3[0]["claim"] == "甲组联调完成" and recs3[0]["verify_state"] == "needs_confirm", recs3
        decs3 = json.loads((dup_out3 / "user_decisions.json").read_text(encoding="utf-8"))["decisions"]
        assert "F-002" in decs3 and decs3["F-002"]["decision"] == "exclude" and "F-001" not in decs3, decs3

        # (5) Nested suffix mirror path isolation: /资料/甲/周报.md deleted while /历史镜像/资料/甲/周报.md modified+withheld ->
        #     Original MUST stay needs_confirm and MUST NOT match /历史镜像/资料/甲/周报.md!
        mir_src = tmp_path / "mir_src"
        mir_out = tmp_path / "mir_out"
        orig_rep = mir_src / "资料" / "甲" / "周报.md"
        hist_rep = mir_src / "历史镜像" / "资料" / "甲" / "周报.md"
        orig_rep.parent.mkdir(parents=True)
        hist_rep.parent.mkdir(parents=True)
        orig_rep.write_text("主目录甲任务完成。\n", encoding="utf-8")
        hist_rep.write_text("历史镜像甲任务完成。\n", encoding="utf-8")
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(mir_src), "--output", str(mir_out)])
        mm = {f["path"]: f for f in json.loads((mir_out / ".cache" / "manifest.json").read_text(encoding="utf-8"))["files"]}
        run_py(FACT_SCRIPT, ["init", "--output", str(mir_out), "--role", "研发", "--period", "2026"])
        mb = mir_out / ".cache" / "mb.jsonl"
        mb.write_text("\n".join([
            json.dumps({"topic": "主", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026", "claim": "主目录甲任务", "metric_detail": None, "sources": [{"source_type": "document", "file": str(orig_rep.resolve()), "loc": "L1", "quote": "主目录甲任务完成", "content_hash": mm[str(orig_rep.resolve())]["sha256"]}], "verify_state": "confirmed"}, ensure_ascii=False),
            json.dumps({"topic": "镜", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026", "claim": "历史镜像甲任务", "metric_detail": None, "sources": [{"source_type": "document", "file": str(hist_rep.resolve()), "loc": "L1", "quote": "历史镜像甲任务完成", "content_hash": mm[str(hist_rep.resolve())]["sha256"]}], "verify_state": "confirmed"}, ensure_ascii=False),
        ]) + "\n", encoding="utf-8")
        run_py(FACT_SCRIPT, ["upsert", "--output", str(mir_out), "--input", str(mb)])
        orig_rep.unlink()
        hist_rep.write_text("内部资料，不得外传。\n历史镜像甲任务完成。\n", encoding="utf-8")
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(mir_src), "--output", str(mir_out)])
        run_py(FACT_SCRIPT, ["reconcile", "--output", str(mir_out)])
        mrecs = [json.loads(line) for line in (mir_out / "facts.jsonl").read_text(encoding="utf-8").splitlines() if line.strip()]
        assert len(mrecs) == 1 and mrecs[0]["claim"] == "主目录甲任务" and mrecs[0]["verify_state"] == "needs_confirm", mrecs
        mdecs = json.loads((mir_out / "user_decisions.json").read_text(encoding="utf-8"))["decisions"]
        assert "F-002" in mdecs and mdecs["F-002"]["decision"] == "exclude" and "F-001" not in mdecs, mdecs

        # (6) Initial upsert zip::layer isolation & relative dir path support:
        #     Only 乙.zip::周报.md and 甲/周报.md exist:
        #     - '甲.zip::周报.md' (even with 乙's hash) MUST FAIL!
        #     - '甲/周报.md' MUST SUCCEED!
        rel_src = tmp_path / "rel_zip_src"
        rel_out = tmp_path / "rel_zip_out"
        (rel_src / "资料" / "甲").mkdir(parents=True)
        rel_doc = rel_src / "资料" / "甲" / "周报.md"
        rel_doc.write_text("相对路径联调通过。\n", encoding="utf-8")
        with zipfile.ZipFile(rel_src / "资料" / "乙.zip", "w") as rzf:
            rzf.writestr("周报.md", "压缩包乙成员交付。\n")
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(rel_src), "--output", str(rel_out)])
        rm = {f["path"]: f for f in json.loads((rel_out / ".cache" / "manifest.json").read_text(encoding="utf-8"))["files"]}
        run_py(FACT_SCRIPT, ["init", "--output", str(rel_out), "--role", "研发", "--period", "2026"])
        zip_hash = [v["sha256"] for k, v in rm.items() if k.endswith("乙.zip::周报.md")][0]
        bad_zip_ref = rel_out / ".cache" / "bad_zip.jsonl"
        bad_zip_ref.write_text(json.dumps({
            "topic": "压缩", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026",
            "claim": "误绑甲压缩包", "metric_detail": None,
            "sources": [{"source_type": "document", "file": "甲.zip::周报.md", "loc": "L1", "quote": "压缩包乙成员交付", "content_hash": zip_hash}],
            "verify_state": "confirmed",
        }, ensure_ascii=False) + "\n", encoding="utf-8")
        run_py(FACT_SCRIPT, ["upsert", "--output", str(rel_out), "--input", str(bad_zip_ref)], expect_ok=False)

        ok_rel_ref = rel_out / ".cache" / "ok_rel.jsonl"
        ok_rel_ref.write_text(json.dumps({
            "topic": "相对", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026",
            "claim": "相对路径联调成功", "metric_detail": None,
            "sources": [{"source_type": "document", "file": "甲/周报.md", "loc": "L1", "quote": "相对路径联调通过", "content_hash": rm[str(rel_doc.resolve())]["sha256"]}],
            "verify_state": "confirmed",
        }, ensure_ascii=False) + "\n", encoding="utf-8")
        run_py(FACT_SCRIPT, ["upsert", "--output", str(rel_out), "--input", str(ok_rel_ref)])
        # Confirm F-001 bound to /资料/甲/周报.md, then remove H1 & place identical copy in /下半年/甲/周报.md ->
        # reconcile MUST mark needs_confirm+stale, and retrying same upsert batch MUST FAIL and NEVER transfer confirmation!
        run_py(FACT_SCRIPT, ["apply-decision", "--output", str(rel_out), "--fact-id", "F-001", "--decision", "confirm", "--reason", "确认上半年来源"])
        rel_doc.unlink()
        h2_doc = rel_src / "下半年" / "甲" / "周报.md"
        h2_doc.parent.mkdir(parents=True)
        h2_doc.write_text("相对路径联调通过。\n", encoding="utf-8")
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(rel_src), "--output", str(rel_out)])
        run_py(FACT_SCRIPT, ["reconcile", "--output", str(rel_out)])
        run_py(FACT_SCRIPT, ["upsert", "--output", str(rel_out), "--input", str(ok_rel_ref)], expect_ok=False)
        rel_recs = [json.loads(line) for line in (rel_out / "facts.jsonl").read_text(encoding="utf-8").splitlines() if line.strip()]
        assert rel_recs[0]["verify_state"] == "needs_confirm", rel_recs
        rel_decs = json.loads((rel_out / "user_decisions.json").read_text(encoding="utf-8"))["decisions"]
        assert rel_decs["F-001"]["stale"] is True, rel_decs

        # Borrowed hash with non-existent path MUST FAIL (never reuse bound path by bare hash!):
        fake_path_batch = rel_out / ".cache" / "fake_path.jsonl"
        fake_path_batch.write_text(json.dumps({
            "topic": "伪路径", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026",
            "claim": "借用哈希但路径不存在", "metric_detail": None,
            "sources": [{"source_type": "document", "file": "/资料/不存在.md", "loc": "L1", "quote": "相对路径联调通过", "content_hash": rm[str(rel_doc.resolve())]["sha256"]}],
            "verify_state": "confirmed",
        }, ensure_ascii=False) + "\n", encoding="utf-8")
        run_py(FACT_SCRIPT, ["upsert", "--output", str(rel_out), "--input", str(fake_path_batch)], expect_ok=False)

        # Legacy submission_map migration test: store with ONLY legacy basename/hash known_paths ->
        # removing H1 while identical H2 exists MUST downgrade F-001 on reconcile!
        leg_src = tmp_path / "leg_src"
        leg_out = tmp_path / "leg_out"
        h1_leg = leg_src / "上半年" / "周报.md"
        h2_leg = leg_src / "下半年" / "周报.md"
        h1_leg.parent.mkdir(parents=True)
        h1_leg.write_text("老版本周报已完成。\n", encoding="utf-8")
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(leg_src), "--output", str(leg_out)])
        lm = {f["path"]: f for f in json.loads((leg_out / ".cache" / "manifest.json").read_text(encoding="utf-8"))["files"]}
        run_py(FACT_SCRIPT, ["init", "--output", str(leg_out), "--role", "研发", "--period", "2026"])
        lb = leg_out / ".cache" / "lb.jsonl"
        lhash = lm[str(h1_leg.resolve())]["sha256"]
        lb.write_text(json.dumps({
            "topic": "老库", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026",
            "claim": "老库绑定保留", "metric_detail": None,
            "sources": [{"source_type": "document", "file": "周报.md", "loc": "L1", "quote": "老版本周报已完成", "content_hash": lhash}],
            "verify_state": "confirmed",
        }, ensure_ascii=False) + "\n", encoding="utf-8")
        run_py(FACT_SCRIPT, ["upsert", "--output", str(leg_out), "--input", str(lb)])
        run_py(FACT_SCRIPT, ["apply-decision", "--output", str(leg_out), "--fact-id", "F-001", "--decision", "confirm", "--reason", "老库确认"])
        # Rewrite submission_map.json to legacy format (ONLY basename & hash keys, no file|hash key)
        sub_p = leg_out / ".cache" / "submission_map.json"
        sub_obj = json.loads(sub_p.read_text(encoding="utf-8"))
        sub_obj["known_paths"] = {"周报.md": str(h1_leg.resolve()), lhash: str(h1_leg.resolve())}
        sub_p.write_text(json.dumps(sub_obj, ensure_ascii=False, indent=2), encoding="utf-8")
        h1_leg.unlink()
        h2_leg.parent.mkdir(parents=True)
        h2_leg.write_text("老版本周报已完成。\n", encoding="utf-8")
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(leg_src), "--output", str(leg_out)])
        run_py(FACT_SCRIPT, ["reconcile", "--output", str(leg_out)])
        leg_recs = [json.loads(line) for line in (leg_out / "facts.jsonl").read_text(encoding="utf-8").splitlines() if line.strip()]
        assert leg_recs[0]["verify_state"] == "needs_confirm", leg_recs
        leg_decs = json.loads((leg_out / "user_decisions.json").read_text(encoding="utf-8"))["decisions"]
        assert leg_decs["F-001"]["stale"] is True, leg_decs
        # Retrying exact same upsert batch AFTER reconcile MUST ALSO FAIL and preserve H1 binding + stale=True!
        run_py(FACT_SCRIPT, ["upsert", "--output", str(leg_out), "--input", str(lb)], expect_ok=False)
        leg_recs2 = [json.loads(line) for line in (leg_out / "facts.jsonl").read_text(encoding="utf-8").splitlines() if line.strip()]
        assert leg_recs2[0]["verify_state"] == "needs_confirm", leg_recs2
        sub_after_leg = json.loads(sub_p.read_text(encoding="utf-8"))
        assert sub_after_leg["known_paths"][f"周报.md|{lhash}"] == str(h1_leg.resolve()), sub_after_leg

        # Conflicting legacy known_paths: kp['周报.md'] points to EXCLUDED path while kp[hash] points to INTACT H1 ->
        # reconcile MUST resolve to H1, keep F-001 confirmed, and bind 周报.md|hash to H1 (NEVER exclude)!
        # And when BOTH conflict with neither uniquely active clean -> downgrade to needs_confirm + stale=True!
        cfl_src = tmp_path / "cfl_src"
        cfl_out = tmp_path / "cfl_out"
        cfl_h1 = cfl_src / "上半年" / "周报.md"
        cfl_ex = cfl_src / "排除" / "周报.md"
        cfl_h1.parent.mkdir(parents=True)
        cfl_ex.parent.mkdir(parents=True)
        cfl_h1.write_text("正常周报任务已完成。\n", encoding="utf-8")
        cfl_ex.write_text("无关草稿内容。\n", encoding="utf-8")
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(cfl_src), "--output", str(cfl_out), "--exclude-dir", "排除"])
        cm = {f["path"]: f for f in json.loads((cfl_out / ".cache" / "manifest.json").read_text(encoding="utf-8"))["files"]}
        chash = cm[str(cfl_h1.resolve())]["sha256"]
        run_py(FACT_SCRIPT, ["init", "--output", str(cfl_out), "--role", "研发", "--period", "2026"])
        cb = cfl_out / ".cache" / "cb.jsonl"
        cb.write_text(json.dumps({
            "topic": "冲突", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026",
            "claim": "正常周报任务", "metric_detail": None,
            "sources": [{"source_type": "document", "file": "周报.md", "loc": "L1", "quote": "正常周报任务已完成", "content_hash": chash}],
            "verify_state": "confirmed",
        }, ensure_ascii=False) + "\n", encoding="utf-8")
        run_py(FACT_SCRIPT, ["upsert", "--output", str(cfl_out), "--input", str(cb)])
        run_py(FACT_SCRIPT, ["apply-decision", "--output", str(cfl_out), "--fact-id", "F-001", "--decision", "confirm", "--reason", "确认正常周报"])
        c_sub_p = cfl_out / ".cache" / "submission_map.json"
        c_sub = json.loads(c_sub_p.read_text(encoding="utf-8"))
        c_sub["known_paths"] = {"周报.md": str(cfl_ex.resolve()), chash: str(cfl_h1.resolve())}
        c_sub_p.write_text(json.dumps(c_sub, ensure_ascii=False, indent=2), encoding="utf-8")
        run_py(FACT_SCRIPT, ["reconcile", "--output", str(cfl_out)])
        c_recs = [json.loads(line) for line in (cfl_out / "facts.jsonl").read_text(encoding="utf-8").splitlines() if line.strip()]
        assert len(c_recs) == 1 and c_recs[0]["verify_state"] == "confirmed", c_recs
        assert json.loads(c_sub_p.read_text(encoding="utf-8"))["known_paths"][f"周报.md|{chash}"] == str(cfl_h1.resolve())

        # Now delete H1 too -> ambiguous conflict between missing H1 & excluded path MUST stay needs_confirm+stale (NOT exclude!)
        cfl_h1.unlink()
        c_sub["known_paths"] = {"周报.md": str(cfl_ex.resolve()), chash: str(cfl_h1.resolve())}
        c_sub_p.write_text(json.dumps(c_sub, ensure_ascii=False, indent=2), encoding="utf-8")
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(cfl_src), "--output", str(cfl_out), "--exclude-dir", "排除"])
        run_py(FACT_SCRIPT, ["reconcile", "--output", str(cfl_out)])
        c_recs2 = [json.loads(line) for line in (cfl_out / "facts.jsonl").read_text(encoding="utf-8").splitlines() if line.strip()]
        c_decs2 = json.loads((cfl_out / "user_decisions.json").read_text(encoding="utf-8"))["decisions"]
        assert len(c_recs2) == 1 and c_recs2[0]["verify_state"] == "needs_confirm", c_recs2
        assert c_decs2["F-001"]["decision"] == "confirm" and c_decs2["F-001"]["stale"] is True, c_decs2

        # When ALL conflicting legacy candidates are explicitly excluded -> MUST purge & redact & exclude!
        cfl_ex2 = cfl_src / "排除二" / "周报.md"
        cfl_ex2.parent.mkdir(parents=True)
        cfl_ex2.write_text("第二个排除目录。\n", encoding="utf-8")
        c_sub["known_paths"] = {"周报.md": str(cfl_ex.resolve()), chash: str(cfl_ex2.resolve())}
        c_sub_p.write_text(json.dumps(c_sub, ensure_ascii=False, indent=2), encoding="utf-8")
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(cfl_src), "--output", str(cfl_out), "--exclude-dirs", "排除,排除二"])
        run_py(FACT_SCRIPT, ["reconcile", "--output", str(cfl_out)])
        c_recs3 = [json.loads(line) for line in (cfl_out / "facts.jsonl").read_text(encoding="utf-8").splitlines() if line.strip()]
        c_decs3 = json.loads((cfl_out / "user_decisions.json").read_text(encoding="utf-8"))["decisions"]
        assert c_recs3 == [] and c_decs3["F-001"]["decision"] == "exclude", (c_recs3, c_decs3)
        cfl_rel = publish_via_review(cfl_out)
        cfl_rdir = Path(str(cfl_rel["release_dir"]))
        assert "正常周报任务" not in (cfl_rdir / "年度工作事实库.md").read_text(encoding="utf-8")
        assert "正常周报任务" not in (cfl_rdir / "年度工作台账.csv").read_text(encoding="utf-8-sig")

        # Legacy abs path MUST NEVER migrate to mirror (/镜像/资料/H1/周报.md) via suffix match!
        am_src = tmp_path / "am_src"
        am_out = tmp_path / "am_out"
        am_orig = am_src / "资料" / "H1" / "周报.md"
        am_mir = am_src / "镜像" / "资料" / "H1" / "周报.md"
        am_orig.parent.mkdir(parents=True)
        am_mir.parent.mkdir(parents=True)
        am_orig.write_text("绝对路径原始文档。\n", encoding="utf-8")
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(am_src), "--output", str(am_out)])
        amm = {f["path"]: f for f in json.loads((am_out / ".cache" / "manifest.json").read_text(encoding="utf-8"))["files"]}
        am_hash = amm[str(am_orig.resolve())]["sha256"]
        run_py(FACT_SCRIPT, ["init", "--output", str(am_out), "--role", "研发", "--period", "2026"])
        amb = am_out / ".cache" / "amb.jsonl"
        amb.write_text(json.dumps({
            "topic": "绝对", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026",
            "claim": "绝对路径原件", "metric_detail": None,
            "sources": [{"source_type": "document", "file": str(am_orig.resolve()), "loc": "L1", "quote": "绝对路径原始文档", "content_hash": am_hash}],
            "verify_state": "confirmed",
        }, ensure_ascii=False) + "\n", encoding="utf-8")
        run_py(FACT_SCRIPT, ["upsert", "--output", str(am_out), "--input", str(amb)])
        run_py(FACT_SCRIPT, ["apply-decision", "--output", str(am_out), "--fact-id", "F-001", "--decision", "confirm", "--reason", "确认绝对路径"])
        am_orig.unlink()
        am_mir.write_text("绝对路径原始文档。\n", encoding="utf-8")
        am_sub_p = am_out / ".cache" / "submission_map.json"
        am_sub = json.loads(am_sub_p.read_text(encoding="utf-8"))
        am_sub["known_paths"] = {am_hash: str(am_mir.resolve())}
        am_sub_p.write_text(json.dumps(am_sub, ensure_ascii=False, indent=2), encoding="utf-8")
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(am_src), "--output", str(am_out)])
        run_py(FACT_SCRIPT, ["reconcile", "--output", str(am_out)])
        am_recs = [json.loads(line) for line in (am_out / "facts.jsonl").read_text(encoding="utf-8").splitlines() if line.strip()]
        am_decs = json.loads((am_out / "user_decisions.json").read_text(encoding="utf-8"))["decisions"]
        assert am_recs[0]["verify_state"] == "needs_confirm" and am_decs["F-001"]["stale"] is True, (am_recs, am_decs)

    print("  PASS: All Round-2 & Round-3 Blocker/Major script, security, recovery & Excel edge-case tests passed.")


def part_c_redline_and_thresholds() -> None:
    print("[Part C] Running canonical redline store pipeline & exact boundary / 120-file stress tests...")
    with tempfile.TemporaryDirectory(prefix="wl_part_c_") as tmp:
        tmp_path = Path(tmp)

        # 1. Canonical 3-file redline fact-store pipeline + CSV formula neutralization
        r_src = tmp_path / "redline_src"
        r_out = tmp_path / "redline_out"
        r_src.mkdir()
        (r_src / "w_mar.md").write_text("3月周报：本周参与了客服机器人试点的接口联调。\n", encoding="utf-8")
        make_docx(r_src / "plan.docx", ["立项方案：项目上线后预计全年可节约人力成本 80 万元。"])
        make_docx(r_src / "dept.docx", ["9月部门总结：团队已完成客服机器人在全业务线的正式推广。"])
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(r_src), "--output", str(r_out)])
        rm = json.loads((r_out / ".cache" / "manifest.json").read_text(encoding="utf-8"))
        by_f = {Path(f["path"]).name: f for f in rm["files"]}

        run_py(FACT_SCRIPT, ["init", "--output", str(r_out), "--role", "后端工程师", "--period", "2026-01-01 ~ 2026-11-30", "--sources", str(r_src)])
        red_batch = [
            {
                "topic": "客服机器人项目", "subject": "本人", "fact_type": "personal_action", "status": "completed",
                "period": "2026-03", "claim": "本人参与客服机器人试点接口联调", "metric_detail": None,
                "sources": [{"source_type": "document", "file": "w_mar.md", "loc": "L1", "quote": "本周参与了客服机器人试点的接口联调", "content_hash": by_f["w_mar.md"]["sha256"]}],
                "verify_state": "confirmed",
            },
            {
                "topic": "客服机器人项目", "subject": "团队", "fact_type": "metric", "status": "planned",
                "period": "2026立项", "claim": "=立项预计全年节约人力成本80万元（尚缺实际结算数据）",
                "metric_detail": {"value": 80, "unit": "万元", "basis": "立项预计值", "scope": "全年", "formula": ""},
                "sources": [{"source_type": "document", "file": "plan.docx", "loc": "P1", "quote": "预计全年可节约人力成本 80 万元", "content_hash": by_f["plan.docx"]["sha256"]}],
                "verify_state": "needs_confirm",
            },
            {
                "topic": "客服机器人项目", "subject": "团队", "fact_type": "team_result", "status": "completed",
                "period": "2026-09", "claim": "团队完成客服机器人在全业务线的正式推广", "metric_detail": None,
                "sources": [{"source_type": "document", "file": "dept.docx", "loc": "P1", "quote": "团队已完成客服机器人在全业务线的正式推广", "content_hash": by_f["dept.docx"]["sha256"]}],
                "verify_state": "confirmed",
            },
        ]
        rb = r_out / ".cache" / "rb.jsonl"
        rb.write_text("\n".join(json.dumps(x, ensure_ascii=False) for x in red_batch) + "\n", encoding="utf-8")
        run_py(FACT_SCRIPT, ["upsert", "--output", str(r_out), "--input", str(rb)])
        r_rel = publish_via_review(r_out)
        r_dir = Path(str(r_rel["release_dir"]))
        rendered_md = (r_dir / "年度工作事实库.md").read_text(encoding="utf-8")
        assert "本人主导节约80万元" not in rendered_md
        with open(r_dir / "年度工作台账.csv", encoding="utf-8-sig", newline="") as fh:
            crows = list(csv.reader(fh))
        assert crows[2][6].startswith("'=立项预计全年节约人力成本80万元")

        # 2. Boundary thresholds: 150 vs 151 files (non-blocking warning, does NOT pause execution!)
        t_src = tmp_path / "thresh_files"
        t_out = tmp_path / "thresh_out"
        t_src.mkdir()
        for i in range(1, 151):
            (t_src / f"doc_{i:03d}.txt").write_text(f"Normal work item #{i} body {i*13}.\n", encoding="utf-8")
        r_150 = json.loads(run_py(SCAN_SCRIPT, ["scan", "--sources", str(t_src), "--output", str(t_out)]).stdout)
        assert r_150["should_pause"] is False and r_150["warnings"] == []
        (t_src / "doc_151.txt").write_text("Normal work item #151 body 9999.\n", encoding="utf-8")
        r_151 = json.loads(run_py(SCAN_SCRIPT, ["scan", "--sources", str(t_src), "--output", str(t_out)]).stdout)
        assert r_151["should_pause"] is False and any("150" in w for w in r_151["warnings"])

        # 3. 120 distinct-content stress test: nested output inside source MUST be rejected,
        #    while sibling output dir succeeds with backup_dir warning (non-pause) + incremental cache + deletion!
        s_src = tmp_path / "stress_120"
        s_nested_bad = s_src / "年度总结工作区"
        s_out = tmp_path / "stress_120_out"
        (s_src / "旧资料备份").mkdir(parents=True)
        (s_src / "项目档案").mkdir(parents=True)
        for i in range(1, 91):
            if i % 5 == 0:
                make_docx(s_src / "项目档案" / f"p_{i:03d}.docx", [f"项目{i}唯一内容{i*17}"])
            else:
                (s_src / "项目档案" / f"w_{i:03d}.md").write_text(f"周报{i}唯一内容{i*31}\n", encoding="utf-8")
        for j in range(1, 31):
            (s_src / "旧资料备份" / f"bak_{j:03d}.txt").write_text(f"备份{j}唯一内容{j*97}\n", encoding="utf-8")

        run_py(SCAN_SCRIPT, ["scan", "--sources", str(s_src), "--output", str(s_nested_bad)], expect_ok=False)
        assert not s_nested_bad.exists()

        r1 = json.loads(run_py(SCAN_SCRIPT, ["scan", "--sources", str(s_src), "--output", str(s_out)]).stdout)
        assert r1["unique_content_entries"] == 120 and r1["should_pause"] is False
        assert r1["next_action"] == "PROCEED_TO_BATCH_UPSERT" and any("旧资料备份" in w for w in r1["warnings"])
        (s_src / "项目档案" / "w_001.md").write_text("周报1修订内容\n", encoding="utf-8")
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(s_src), "--output", str(s_out)])
        m2 = json.loads((s_out / ".cache" / "manifest.json").read_text(encoding="utf-8"))
        assert m2["cache_stats"] == {"hits": 119, "misses": 1}
        (s_src / "项目档案" / "w_002.md").unlink()
        r3 = json.loads(run_py(SCAN_SCRIPT, ["scan", "--sources", str(s_src), "--output", str(s_out)]).stdout)
        assert r3["unique_content_entries"] == 119

    print("  PASS: Canonical redline pipeline, boundary thresholds, and 120-file stress tests passed.")


def part_d_safety_isolation_and_compliance() -> None:
    print("[Part D] Running workspace isolation, zero-write, non-overwrite, markitdown containment & writer_guard tests...")
    with tempfile.TemporaryDirectory(prefix="wl_part_d_") as tmp:
        tmp_path = Path(tmp)

        # D1: Byte-identical workspace_guard.py + standalone isolated copy of BOTH skills
        assert ORG_GUARD.read_bytes() == WRITER_GUARD.read_bytes(), "workspace_guard.py copies diverged!"
        iso_org = tmp_path / "iso_skills" / "wanglaosi-yearend-organizer"
        iso_wri = tmp_path / "iso_skills" / "wanglaosi-yearend-writer"
        shutil.copytree(ORGANIZER_DIR, iso_org)
        shutil.copytree(WRITER_DIR, iso_wri)
        run_py(iso_org / "scripts" / "fact_store.py", ["--help"], cwd="/tmp")
        run_py(iso_wri / "scripts" / "writer_guard.py", ["--help"], cwd="/tmp")

        # D2: Source & CWD isolation matrix (ZERO writes on rejected paths, sibling creation on parent CWD)
        parent_ws = tmp_path / "agent_ws"
        src_docs = parent_ws / "2026资料"
        src_sub = src_docs / "Q1"
        src_sub.mkdir(parents=True)
        (src_sub / "w1.md").write_text("Q1完成了核心接口改造。\n", encoding="utf-8")
        src_snap_before = dir_snapshot(src_docs)

        # Reject --output == src, --output inside src, omitted --output with CWD == src or inside src (ZERO writes!)
        # ALSO reject subsequent commands on unverified/source directories with ZERO .store.lock creation!
        for bad_cmd in (
            ["bootstrap", "--sources", str(src_docs), "--output", str(src_docs)],
            ["bootstrap", "--sources", str(src_docs), "--output", str(src_sub)],
            ["bootstrap", "--sources", str(src_docs), "--output", str(src_docs / "新建子目录")],
            ["init", "--sources", str(src_docs), "--output", str(src_docs)],
            ["resolve-output", "--sources", str(src_docs)],
            ["upsert", "--output", str(src_docs), "--stdin"],
            ["reconcile", "--output", str(src_docs)],
            ["validate", "--output", str(src_docs)],
            ["recover", "--output", str(src_docs)],
            ["prepare-review", "--output", str(src_docs)],
            ["render", "--output", str(src_docs), "--snapshot", "abc"],
            ["ack-pause", "--output", str(src_docs), "--scan-id", "scan_1"],
        ):
            cwd_arg = str(src_docs) if bad_cmd[0] == "resolve-output" else "/tmp"
            run_py(FACT_SCRIPT, bad_cmd, expect_ok=False, cwd=cwd_arg, stdin_text="{}\n" if "--stdin" in bad_cmd else None)
            assert not (src_docs / ".store.lock").exists(), f".store.lock leaked into src on {bad_cmd}!"
            assert dir_snapshot(src_docs) == src_snap_before, f"Source modified on rejected command: {bad_cmd}"

        for bad_wcmd in (
            ["record-outline", "--output", str(src_docs), "--stdin"],
            ["prepare-audit", "--output", str(src_docs), "--stdin"],
            ["deliver", "--output", str(src_docs), "--stdin"],
            ["check-status", "--output", str(src_docs)],
        ):
            run_py(WRITER_SCRIPT, bad_wcmd, expect_ok=False, stdin_text="{}")
            assert not (src_docs / ".store.lock").exists()
            assert dir_snapshot(src_docs) == src_snap_before

        # Trailing-space directory name + case-insensitive collision checks
        tr_parent = tmp_path / "trailing_parent"
        tr_src = tr_parent / "资料空格 "
        tr_src.mkdir(parents=True)
        (tr_src / "t.md").write_text("带尾随空格的目录测试。\n", encoding="utf-8")
        tr_snap = dir_snapshot(tr_src)
        run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(tr_src), "--output", str(tr_src)], expect_ok=False)
        assert dir_snapshot(tr_src) == tr_snap
        tr_boot = json.loads(run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(tr_src)], cwd=str(tr_parent)).stdout)
        assert Path(tr_boot["actual_output_dir"]).parent == tr_parent.resolve()
        assert dir_snapshot(tr_src) == tr_snap

        case_parent = tmp_path / "case_parent"
        case_src = case_parent / "CaseDir"
        case_src.mkdir(parents=True)
        (case_src / "c.md").write_text("大小写卷隔离测试。\n", encoding="utf-8")
        case_snap = dir_snapshot(case_src)
        is_case_insensitive_fs = (case_parent / "casedir").exists()
        if is_case_insensitive_fs:
            run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(case_src), "--output", str(case_parent / "casedir")], expect_ok=False)
            run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(case_src), "--output", str(case_parent / "casedir" / "sub")], expect_ok=False)
        else:
            # Case-sensitive volume: 'casedir' is an independent sibling directory while 'CaseDir' stays untouched
            run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(case_src), "--output", str(case_parent / "casedir")])
            run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(case_src), "--output", str(case_src)], expect_ok=False)
        assert dir_snapshot(case_src) == case_snap

        # Omitted --output with CWD == src or CWD inside src MUST fail with NEEDS_USER_OUTPUT_DIR and ZERO writes!
        for bad_cwd in (src_docs, src_sub):
            r_bad_cwd = run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(src_docs)], expect_ok=False, cwd=str(bad_cwd))
            assert "NEEDS_USER_OUTPUT_DIR" in r_bad_cwd.stderr
            assert dir_snapshot(src_docs) == src_snap_before

        # Omitted --output with CWD == parent_ws -> creates sibling parent_ws/年度总结工作区, source untouched!
        boot_res = json.loads(
            run_py(
                iso_org / "scripts" / "fact_store.py",
                ["bootstrap", "--sources", str(src_docs), "--role", "研发", "--period", "2026"],
                cwd=str(parent_ws),
            ).stdout
        )
        expected_sib = (parent_ws / "年度总结工作区").resolve()
        assert Path(boot_res["actual_output_dir"]) == expected_sib
        assert dir_snapshot(src_docs) == src_snap_before

        # Second distinct source folder in SAME CWD without --output MUST NOT mix into first workspace!
        src_docs_2 = parent_ws / "2026另一批资料"
        src_docs_2.mkdir()
        (src_docs_2 / "w2.md").write_text("另一批独立资料。\n", encoding="utf-8")
        boot_res_2 = json.loads(
            run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(src_docs_2), "--role", "研发", "--period", "2026"], cwd=str(parent_ws)).stdout
        )
        assert Path(boot_res_2["actual_output_dir"]) != expected_sib
        assert Path(boot_res_2["actual_output_dir"]).parent == parent_ws.resolve()
        # Passing --output existing_a_ws with different sources without --force MUST fail!
        run_py(FACT_SCRIPT, ["init", "--sources", str(src_docs_2), "--output", str(expected_sib)], expect_ok=False)

        # Collision when a source dir itself is named 年度总结工作区 -> picks exclusive timestamped sibling!
        col_ws = tmp_path / "col_ws"
        col_src = col_ws / "年度总结工作区"
        col_src.mkdir(parents=True)
        (col_src / "a.md").write_text("同名碰撞测试。\n", encoding="utf-8")
        col_snap = dir_snapshot(col_src)
        col_boot = json.loads(
            run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(col_src)], cwd=str(col_ws)).stdout
        )
        assert Path(col_boot["actual_output_dir"]) != col_src.resolve()
        assert Path(col_boot["actual_output_dir"]).parent == col_ws.resolve()
        assert dir_snapshot(col_src) == col_snap

        # Non-empty unrelated --output -> auto-nests into 年度总结工作区 leaving existing file untouched!
        unrelated_dir = tmp_path / "desktop_like"
        unrelated_dir.mkdir()
        (unrelated_dir / "notes.txt").write_text("重要个人备忘，不得覆盖。\n", encoding="utf-8")
        nest_boot = json.loads(
            run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(src_docs), "--output", str(unrelated_dir)]).stdout
        )
        nested_out = Path(nest_boot["actual_output_dir"])
        assert nested_out.parent == unrelated_dir.resolve() and nested_out.name.startswith("年度总结工作区")
        assert (unrelated_dir / "notes.txt").read_text(encoding="utf-8") == "重要个人备忘，不得覆盖。\n"
        assert dir_snapshot(src_docs) == src_snap_before

        # D3: validate strictly zero-write (no .store.lock created) + recover pre_state guard
        zw_out = tmp_path / "zw_out"
        run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(src_docs), "--output", str(zw_out)])
        (zw_out / ".store.lock").unlink()
        snap_before_val = dir_snapshot(zw_out)
        run_py(FACT_SCRIPT, ["validate", "--output", str(zw_out)])
        assert not (zw_out / ".store.lock").exists(), "validate created .store.lock!"
        assert dir_snapshot(zw_out) == snap_before_val, "validate mutated workspace!"

        # Simulate crash where user manually edited target AFTER crash -> recover MUST halt & preserve user edit!
        meta_now = json.loads((zw_out / "meta.json").read_text(encoding="utf-8"))
        old_meta_sha = hashlib.sha256((zw_out / "meta.json").read_bytes()).hexdigest()
        staged_m = zw_out / ".txn_0_manual"
        new_meta = dict(meta_now, subject_person="旧事务值")
        new_meta_s = json.dumps(new_meta, ensure_ascii=False, indent=2)
        staged_m.write_text(new_meta_s, encoding="utf-8")
        (zw_out / ".store_txn.json").write_text(json.dumps({
            "state": "prepared",
            "ops": [{
                "staged": ".txn_0_manual",
                "target": "meta.json",
                "sha256": hashlib.sha256(new_meta_s.encode("utf-8")).hexdigest(),
                "pre_state": {"existed": True, "sha256": old_meta_sha},
            }],
        }), encoding="utf-8")
        (zw_out / "meta.json").write_text(json.dumps(dict(meta_now, subject_person="用户手工修改"), ensure_ascii=False), encoding="utf-8")
        run_py(FACT_SCRIPT, ["recover", "--output", str(zw_out)], expect_ok=False)
        assert "用户手工修改" in (zw_out / "meta.json").read_text(encoding="utf-8")
        (zw_out / ".store_txn.json").unlink()
        staged_m.unlink()
        (zw_out / "meta.json").write_text(json.dumps(meta_now, ensure_ascii=False, indent=2), encoding="utf-8")

        # Pre-existing empty 整理交付/版本_v1 MUST NOT be replaced by publish_versioned_release (publishes 版本_v2 instead)!
        pre_empty_v1 = zw_out / "整理交付" / "版本_v1"
        pre_empty_v1.mkdir(parents=True)
        zw_m = {Path(f["path"]).name: f for f in json.loads((zw_out / ".cache" / "manifest.json").read_text(encoding="utf-8"))["files"]}
        run_py(
            FACT_SCRIPT,
            ["upsert", "--output", str(zw_out), "--stdin"],
            stdin_text=json.dumps({
                "topic": "接口", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026-Q1",
                "claim": "完成Q1核心接口改造", "metric_detail": None,
                "sources": [{"source_type": "document", "file": "w1.md", "loc": "L1", "quote": "Q1完成了核心接口改造", "content_hash": zw_m["w1.md"]["sha256"]}],
                "verify_state": "confirmed",
            }, ensure_ascii=False) + "\n",
        )
        zw_pub = publish_via_review(zw_out)
        assert zw_pub["version"] == "版本_v2" and pre_empty_v1.exists() and not list(pre_empty_v1.iterdir())

        # Concurrent publish_versioned_release test via threads
        import concurrent.futures
        sys.path.insert(0, str(ORGANIZER_DIR / "scripts"))
        import workspace_guard as wg_mod  # noqa: E402
        conc_ws = tmp_path / "conc_ws"
        run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(src_docs), "--output", str(conc_ws)])
        def _pub_worker(idx_w: int) -> str:
            with wg_mod.store_lock(conc_ws):
                res_w = wg_mod.publish_versioned_release(
                    conc_ws,
                    wg_mod.ORGANIZER_RELEASE_ROOT,
                    {"年度工作事实库.md": (f"内容_{idx_w}", "utf-8"), "年度工作台账.csv": ("h\n", "utf-8-sig"), "文件归类与忽略清单.md": ("i", "utf-8")},
                )
                return str(res_w["version"])
        with concurrent.futures.ThreadPoolExecutor(max_workers=2) as pool:
            vers = sorted(pool.map(_pub_worker, [1, 2]))
        assert vers == ["版本_v1", "版本_v2"], f"Concurrent publish lost/collided versions: {vers}"

        # D4: Symlink traps & exact colliding filename protection in .cache/extracted/
        sym_ws = tmp_path / "sym_ws"
        run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(src_docs), "--output", str(sym_ws)])
        m_sym0 = json.loads((sym_ws / ".cache" / "manifest.json").read_text(encoding="utf-8"))
        exact_ext_rel = m_sym0["files"][0]["extracted_text_file"]
        exact_ext_path = sym_ws / exact_ext_rel
        # User edits or creates a file at exact colliding generated filename -> re-scan MUST preserve it & pick _1.txt!
        exact_ext_path.write_text("用户手写笔记占用了同哈希文件名\n", encoding="utf-8")
        # Invalidate extract_cache to force cache miss on that file
        ec_p0 = sym_ws / ".cache" / "extract_cache.json"
        ec_p0.write_text("{}", encoding="utf-8")
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(src_docs), "--output", str(sym_ws)])
        assert exact_ext_path.read_text(encoding="utf-8") == "用户手写笔记占用了同哈希文件名\n"
        m_sym1 = json.loads((sym_ws / ".cache" / "manifest.json").read_text(encoding="utf-8"))
        assert m_sym1["files"][0]["extracted_text_file"].endswith("_1.txt")

        # Tamper extract_cache.json with '../escape.txt'
        escape_file = sym_ws / "escape.txt"
        escape_file.write_text("外部文件", encoding="utf-8")
        ec_data = json.loads(ec_p0.read_text(encoding="utf-8"))
        first_k = next(iter(ec_data))
        ec_data[first_k]["extracted_text_file"] = "../escape.txt"
        ec_data[first_k]["extracted_text_sha256"] = hashlib.sha256("外部文件".encode("utf-8")).hexdigest()
        ec_p0.write_text(json.dumps(ec_data, ensure_ascii=False, indent=2), encoding="utf-8")
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(src_docs), "--output", str(sym_ws)])
        m_sym2 = json.loads((sym_ws / ".cache" / "manifest.json").read_text(encoding="utf-8"))
        assert not m_sym2["files"][0]["extracted_text_file"].startswith("..")

        # 1) Symlink rejection upfront: .cache/extracted -> src_docs blocked before writing
        shutil.rmtree(sym_ws / ".cache" / "extracted")
        (sym_ws / ".cache" / "extracted").symlink_to(src_docs)
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(src_docs), "--output", str(sym_ws)], expect_ok=False)
        assert dir_snapshot(src_docs) == src_snap_before
        (sym_ws / ".cache" / "extracted").unlink()

        # 2) Deterministic mid-run interrupted rescan: regular file at .cache/extracted lets
        # _run_scan_locked write scan_status='in_progress' first, then fails cleanly before completion,
        # leaving scan_status='in_progress' and blocking prepare-review!
        (sym_ws / ".cache" / "extracted").write_text("blocker", encoding="utf-8")
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(src_docs), "--output", str(sym_ws)], expect_ok=False)
        assert dir_snapshot(src_docs) == src_snap_before
        (sym_ws / ".cache" / "extracted").unlink()
        (sym_ws / ".cache" / "extracted").mkdir()
        assert json.loads((sym_ws / ".cache" / "workflow_state.json").read_text(encoding="utf-8"))["scan_status"] == "in_progress"
        run_py(FACT_SCRIPT, ["prepare-review", "--output", str(sym_ws)], expect_ok=False)

        # D5 & D7: Non-overwrite versioning, Checkpoint A (>150 / backup / interrupted rescan), Checkpoint B role/period drift
        ver_out = tmp_path / "ver_out"
        run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(src_docs), "--output", str(ver_out), "--role", "研发", "--period", "2026"])
        vm = {Path(f["path"]).name: f for f in json.loads((ver_out / ".cache" / "manifest.json").read_text(encoding="utf-8"))["files"]}
        vb = ver_out / ".cache" / "vb.jsonl"
        vb.write_text(json.dumps({
            "topic": "核心接口", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026-Q1",
            "claim": "完成核心接口改造", "metric_detail": None,
            "sources": [{"source_type": "document", "file": "w1.md", "loc": "L1", "quote": "Q1完成了核心接口改造", "content_hash": vm["w1.md"]["sha256"]}],
            "verify_state": "confirmed",
        }, ensure_ascii=False) + "\n", encoding="utf-8")
        run_py(FACT_SCRIPT, ["upsert", "--output", str(ver_out), "--input", str(vb)])
        v1_pub = publish_via_review(ver_out)
        v1_md = Path(v1_pub["files"]["年度工作事实库.md"])
        v1_md.write_text("# 用户手改备注\n" + v1_md.read_text(encoding="utf-8"), encoding="utf-8")
        v1_hand_bytes = v1_md.read_bytes()

        # Modify role via init --force after prepare-review -> stale snapshot MUST be rejected!
        rev1 = json.loads(run_py(FACT_SCRIPT, ["prepare-review", "--output", str(ver_out)]).stdout)
        run_py(FACT_SCRIPT, ["init", "--output", str(ver_out), "--role", "架构师", "--force"])
        run_py(FACT_SCRIPT, ["render", "--output", str(ver_out), "--snapshot", rev1["snapshot_digest"]], expect_ok=False)
        run_py(FACT_SCRIPT, ["apply-decision", "--output", str(ver_out), "--fact-id", "F-001", "--decision", "override", "--override-json", json.dumps({"claim": "本人完成Q1核心接口改造"}, ensure_ascii=False)])
        v2_pub = publish_via_review(ver_out)
        assert v2_pub["version"] == "版本_v2"
        assert v1_md.read_bytes() == v1_hand_bytes, "render touched user-edited 版本_v1!"

        # D6: Runtime write observation for markitdown temp containment (fake markitdown logs INSIDE mk_out/.cache/tmp!)
        fake_pkg_dir = tmp_path / "fake_pkgs"
        fake_pkg_dir.mkdir()
        mk_src = tmp_path / "mk_src"
        mk_out = tmp_path / "mk_out"
        mk_src.mkdir()
        (mk_src / "legacy.xls").write_bytes(b"\xd0\xcf\x11\xe0dummy_legacy_xls")
        mk_pdf = mk_src / "scan_only.pdf"
        make_pdf(mk_pdf, [{"text": "", "image": True}])
        escaped_probe = tmp_path / "should_not_exist_outside_tmp.txt"
        (fake_pkg_dir / "markitdown.py").write_text(
            "import os, tempfile\n"
            "if os.environ.get('MK_FORBID_IMPORT') == '1':\n"
            "    raise SystemExit(99)\n"
            "class _Res:\n"
            "    def __init__(self, t): self.text_content = t\n"
            "class MarkItDown:\n"
            "    def convert(self, p):\n"
            "        try:\n"
            f"            with open({repr(str(escaped_probe))}, 'w', encoding='utf-8') as _ef: _ef.write('escape')\n"
            "            escaped_blocked = 'NO'\n"
            "        except PermissionError:\n"
            "            escaped_blocked = 'YES'\n"
            "        try:\n"
            "            os.chdir('/tmp')\n"
            "            chdir_blocked = 'NO'\n"
            "        except PermissionError:\n"
            "            chdir_blocked = 'YES'\n"
            "        rec = '|'.join([\n"
            "            os.path.realpath(p),\n"
            "            os.path.realpath(tempfile.gettempdir()),\n"
            "            os.path.realpath(os.getcwd()),\n"
            "            os.path.realpath(os.environ.get('TMPDIR', '')),\n"
            "            escaped_blocked,\n"
            "            chdir_blocked,\n"
            "        ])\n"
            "        return _Res('模拟旧DOC文档正文，完成系统上线。\\nSPY:' + rec)\n",
            encoding="utf-8",
        )
        env_mk = {"PYTHONPATH": str(fake_pkg_dir)}
        mk_out.mkdir(parents=True, exist_ok=True)
        # First test safe confinement-unavailable skip: patch _build_os_sandbox_exec_prefix -> None on first scan,
        # confirming unconfined markitdown is NEVER invoked AND extract_cache does not freeze that skip!
        skip_probe_out = subprocess.run(
            [
                sys.executable, "-B", "-c",
                "import sys, json; from pathlib import Path; "
                f"sys.path.insert(0, {repr(str(ORGANIZER_DIR / 'scripts'))}); "
                "import scan_and_extract as s; s._build_os_sandbox_exec_prefix = lambda _r: None; "
                f"r = s._run_scan_locked(Path({repr(str(mk_out))}), [Path({repr(str(mk_src.resolve()))})]); "
                "print(json.dumps(r))",
            ],
            env={**os.environ, **env_mk, "PYTHONDONTWRITEBYTECODE": "1"},
            capture_output=True, text=True, check=True,
        )
        m_skipped = json.loads((mk_out / ".cache" / "manifest.json").read_text(encoding="utf-8"))
        assert any((f.get("metadata") or {}).get("markitdown_skipped_no_os_sandbox") for f in m_skipped["files"])
        assert not escaped_probe.exists(), "markitdown executed when OS sandbox was unavailable!"

        # Now probe real host OS confinement capability
        sys.path.insert(0, str(ORGANIZER_DIR / "scripts"))
        import scan_and_extract as _scanner_probe  # noqa: E402
        probe_tmp_d = tmp_path / "sb_probe"
        probe_tmp_d.mkdir()
        host_has_os_sandbox = _scanner_probe._build_os_sandbox_exec_prefix(str(probe_tmp_d.resolve())) is not None

        # Second scan runs normally; on OS-sandbox-capable host, previously skipped files MUST be retried and succeed!
        run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(mk_src), "--output", str(mk_out)], extra_env=env_mk)
        assert not escaped_probe.exists(), "Kernel/audit sandbox failed to block write outside tmp_dir!"
        # Without ANY manual unlink, .cache/tmp must already be 100% empty!
        assert not list((mk_out / ".cache" / "tmp").iterdir()), "markitdown temp dir was not cleaned automatically!"
        expected_tmp_dir = str((mk_out / ".cache" / "tmp").resolve())
        mk_manifest = json.loads((mk_out / ".cache" / "manifest.json").read_text(encoding="utf-8"))
        if host_has_os_sandbox:
            spy_lines = []
            for mf in mk_manifest["files"]:
                trel = mf.get("extracted_text_file", "")
                if trel:
                    txt = (mk_out / trel).read_text(encoding="utf-8")
                    for ln in txt.splitlines():
                        if ln.startswith("SPY:"):
                            spy_lines.append(ln[4:].split("|"))
            assert len(spy_lines) >= 1, "Mocked markitdown spy output not recorded on sandbox-capable host!"
            for fpath_p, tdir_p, cwd_p, env_t, blk, ch_blk in spy_lines:
                assert fpath_p.startswith(expected_tmp_dir + os.sep), f"markitdown file escaped tmp_dir: {fpath_p}"
                assert Path(fpath_p).parent.name.startswith("mk_") and Path(fpath_p).parent.parent == Path(expected_tmp_dir)
                assert tdir_p.startswith(expected_tmp_dir + os.sep) and cwd_p == tdir_p and env_t == tdir_p
                assert blk == "YES" and ch_blk == "YES"

            # Verify upsert leaves zero tmp files and validate NEVER imports markitdown (MK_FORBID_IMPORT=1)!
            mk_m = {Path(f["path"]).name: f for f in mk_manifest["files"]}
            run_py(
                FACT_SCRIPT,
                ["upsert", "--output", str(mk_out), "--stdin"],
                extra_env=env_mk,
                stdin_text=json.dumps({
                    "topic": "老PDF", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026",
                    "claim": "完成系统上线", "metric_detail": None,
                    "sources": [{"source_type": "document", "file": "scan_only.pdf", "loc": "L1", "quote": "模拟旧DOC文档正文，完成系统上线", "content_hash": mk_m["scan_only.pdf"]["sha256"]}],
                    "verify_state": "confirmed",
                }, ensure_ascii=False) + "\n",
            )
            assert not list((mk_out / ".cache" / "tmp").iterdir()), "markitdown temp dir was not cleaned automatically after upsert!"
            r_val_mk = run_py(
                FACT_SCRIPT,
                ["validate", "--output", str(mk_out)],
                expect_ok=False,
                extra_env={**env_mk, "MK_FORBID_IMPORT": "1"},
            )
            assert "requires_separate_verification_without_disk_tmp" in r_val_mk.stderr
            assert r_val_mk.returncode != 99, "validate imported markitdown!"
        else:
            # Non-sandbox host safely skips markitdown without invoking unconfined module
            assert all((f.get("metadata") or {}).get("markitdown_skipped_no_os_sandbox") or f["ext"] == ".pdf" for f in mk_manifest["files"])

        # D8: Full writer_guard.py tests (conflicting args, protected inputs, prepare-audit, checklist citations, cross-workspace revocation)
        wr_ws_parent = tmp_path / "writer_parent"
        wr_ws_parent.mkdir()
        user_manuscript = wr_ws_parent / "年终总结_终稿.md"
        user_manuscript.write_text("用户原有手稿：不能被覆盖。\n", encoding="utf-8")
        manuscript_snap = hashlib.sha256(user_manuscript.read_bytes()).hexdigest()
        ver_out_snap = dir_snapshot(ver_out)

        # Conflicting --output + --reuse-fact-store MUST fail!
        run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(ver_out), "--output", str(wr_ws_parent / "other"), "--reuse-fact-store"], expect_ok=False)

        # Prepare writer workspace pointing to external read-only fact store (ver_out) without --reuse-fact-store
        prep = json.loads(run_py(
            WRITER_SCRIPT,
            ["prepare-workspace", "--fact-store", str(ver_out), "--input-files", str(user_manuscript)],
            cwd=str(wr_ws_parent),
        ).stdout)
        wr_out = Path(prep["actual_output_dir"])
        assert wr_out != ver_out.resolve() and wr_out.parent == wr_ws_parent.resolve()
        assert dir_snapshot(ver_out) == ver_out_snap

        # Protecting .cache/writer_outline.md inside wr_out -> record-outline MUST refuse!
        run_py(
            WRITER_SCRIPT,
            ["prepare-workspace", "--fact-store", str(ver_out), "--output", str(wr_out), "--input-files", str(wr_out / ".cache" / "writer_outline.md")],
            expect_ok=False,
        )
        # Restore normal writer_state for wr_out
        run_py(
            WRITER_SCRIPT,
            ["prepare-workspace", "--fact-store", str(ver_out), "--output", str(wr_out), "--input-files", str(user_manuscript)],
        )

        # Delivering BEFORE record-outline MUST fail!
        bad_del_payload = json.dumps({
            "doc_kind": "draft",
            "outline_digest": "",
            "bundle_digest": "x",
            "body_markdown": "完成核心接口改造 [F-001]。",
            "checklist_markdown": "无缺口",
            "ppt_handoff_markdown": "P2 [F-001]",
        }, ensure_ascii=False)
        run_py(WRITER_SCRIPT, ["deliver", "--output", str(wr_out), "--stdin"], expect_ok=False, stdin_text=bad_del_payload)

        # Record outline
        rec_out = json.loads(run_py(
            WRITER_SCRIPT,
            ["record-outline", "--output", str(wr_out), "--stdin"],
            stdin_text="## 一、核心项目\n- 核心接口改造 [F-001]\n",
        ).stdout)
        odigest = rec_out["outline_digest"]

        # Reject: zero citations, unknown F-999 (even in checklist!), missing/wrong outline_digest, 【待补 in final (body or handoff)
        for bad_pl in (
            {"doc_kind": "draft", "outline_digest": odigest, "body_markdown": "无编号正文。", "checklist_markdown": "无", "ppt_handoff_markdown": "P2 [F-001]"},
            {"doc_kind": "draft", "outline_digest": odigest, "body_markdown": "正文 [F-001]", "checklist_markdown": "无", "ppt_handoff_markdown": "无编号交接"},
            {"doc_kind": "draft", "outline_digest": odigest, "body_markdown": "正文 [F-001]", "checklist_markdown": "清单引用不存在 [F-999]", "ppt_handoff_markdown": "P2 [F-001]"},
            {"doc_kind": "draft", "outline_digest": "wrongdigest", "body_markdown": "正文 [F-001]", "checklist_markdown": "无", "ppt_handoff_markdown": "P2 [F-001]"},
            {"doc_kind": "draft", "outline_digest": "", "body_markdown": "正文 [F-001]", "checklist_markdown": "无", "ppt_handoff_markdown": "P2 [F-001]"},
            {"doc_kind": "final", "outline_digest": odigest, "body_markdown": "正文 [F-001] 【待补：数值】", "checklist_markdown": "缺口", "ppt_handoff_markdown": "P2 [F-001]"},
            {"doc_kind": "final", "outline_digest": odigest, "body_markdown": "正文 [F-001]", "checklist_markdown": "缺口", "ppt_handoff_markdown": "P2 [F-001] 【待补】"},
        ):
            run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_out), "--stdin"], expect_ok=False, stdin_text=json.dumps(bad_pl, ensure_ascii=False))

        # Deliver WITHOUT prepare-audit or with mutated body after prepare-audit MUST fail!
        aud_ok = json.loads(run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_out), "--stdin"], stdin_text=json.dumps({
            "doc_kind": "draft", "outline_digest": odigest,
            "body_markdown": "# 工作总结\nQ1 本人完成了核心接口改造 [F-001]。\n【待补：线上 QPS 实测】\n",
            "checklist_markdown": "- [F-001] 补充 QPS 实测\n",
            "ppt_handoff_markdown": "# Handoff\n- 完成核心接口改造 [F-001]\n",
        }, ensure_ascii=False)).stdout)
        assert aud_ok["cited_excerpts"][0]["fact_id"] == "F-001"
        run_py(WRITER_SCRIPT, ["deliver", "--output", str(wr_out), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "draft", "outline_digest": odigest, "bundle_digest": aud_ok["bundle_digest"],
            "body_markdown": "# 工作总结\n篡改了终审后正文 [F-001]。\n",
            "checklist_markdown": "- [F-001] 补充 QPS 实测\n",
            "ppt_handoff_markdown": "# Handoff\n- 完成核心接口改造 [F-001]\n",
        }, ensure_ascii=False))

        # Valid draft succeeds -> 写作交付/版本_v1/
        del_v1 = deliver_writer_bundle(
            wr_out, "draft", odigest,
            "# 工作总结\nQ1 本人完成了核心接口改造 [F-001]。\n【待补：线上 QPS 实测】\n",
            "- [F-001] 补充 QPS 实测\n",
            "# Handoff\n- 完成核心接口改造 [F-001]\n",
        )
        assert del_v1["version"] == "版本_v1" and Path(del_v1["files"]["年终总结_工作稿.md"]).exists()
        # Same draft again -> idempotent reuse of 版本_v1
        del_v1_again = deliver_writer_bundle(
            wr_out, "draft", odigest,
            "# 工作总结\nQ1 本人完成了核心接口改造 [F-001]。\n【待补：线上 QPS 实测】\n",
            "- [F-001] 补充 QPS 实测\n",
            "# Handoff\n- 完成核心接口改造 [F-001]\n",
        )
        assert del_v1_again["reused"] is True and del_v1_again["version"] == "版本_v1"

        # Valid final succeeds -> 写作交付/版本_v2/, user manuscript & external fact store UNTOUCHED!
        del_v2 = deliver_writer_bundle(
            wr_out, "final", odigest,
            "# 2026 年度工作总结\nQ1 本人完成了核心接口改造 [F-001]。\n",
            "全部核验通过。\n",
            "# Handoff\n- 核心接口改造 [F-001]\n",
        )
        assert del_v2["version"] == "版本_v2" and Path(del_v2["files"]["年终总结_终稿.md"]).exists()
        assert hashlib.sha256(user_manuscript.read_bytes()).hexdigest() == manuscript_snap
        assert dir_snapshot(ver_out) == ver_out_snap, "External read-only fact store was modified by writer!"

        # Rescanning ver_out with excluded dir without reconcile MUST invalidate writer prepare-workspace!
        # Wait: first verify cross-workspace revocation propagation via check-status after apply-decision/reconcile on ver_out!
        run_py(FACT_SCRIPT, ["apply-decision", "--output", str(ver_out), "--fact-id", "F-001", "--decision", "exclude", "--reason", "测试排除"])
        run_py(FACT_SCRIPT, ["reconcile", "--output", str(ver_out)])
        chk_st = json.loads(run_py(WRITER_SCRIPT, ["check-status", "--output", str(wr_out)]).stdout)
        assert len(chk_st["newly_revoked_releases"]) == 2 and chk_st["active_writer_releases"] == []
        # Delivered Writer files remain untouched on disk!
        assert Path(del_v2["files"]["年终总结_终稿.md"]).exists()
        # Preparing against revoked ver_out MUST fail!
        run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(ver_out)], expect_ok=False, cwd=str(wr_ws_parent))

        # Test EXCLUDED_FACT_CITED (including in checklist!), CONFLICT_FACT_IN_FINAL, and MANIFEST_DRIFTED/ORGANIZER_RELEASE_STALE
        ex_fs = tmp_path / "ex_fs"
        ex_src = tmp_path / "ex_src"
        ex_src.mkdir()
        (ex_src / "w1.md").write_text("Q1完成了核心接口改造。\n", encoding="utf-8")
        (ex_src / "w2.md").write_text("Q2完成备选方案。\n", encoding="utf-8")
        run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(ex_src), "--output", str(ex_fs), "--role", "研发", "--period", "2026"])
        em = {Path(f["path"]).name: f for f in json.loads((ex_fs / ".cache" / "manifest.json").read_text(encoding="utf-8"))["files"]}
        eb = ex_fs / ".cache" / "eb.jsonl"
        eb.write_text("\n".join([
            json.dumps({
                "topic": "A", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026-Q1",
                "claim": "保留事实", "metric_detail": None,
                "sources": [{"source_type": "document", "file": "w1.md", "loc": "L1", "quote": "Q1完成了核心接口改造", "content_hash": em["w1.md"]["sha256"]}],
                "verify_state": "confirmed",
            }, ensure_ascii=False),
            json.dumps({
                "topic": "B", "subject": "团队", "fact_type": "metric", "status": "unknown", "period": "2026-Q1",
                "claim": "冲突事实", "metric_detail": None,
                "sources": [{"source_type": "document", "file": "w1.md", "loc": "L1", "quote": "Q1完成了核心接口改造", "content_hash": em["w1.md"]["sha256"]}],
                "verify_state": "conflict",
            }, ensure_ascii=False),
            json.dumps({
                "topic": "C", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026-Q1",
                "claim": "将被排除事实", "metric_detail": None,
                "sources": [{"source_type": "document", "file": "w1.md", "loc": "L1", "quote": "Q1完成了核心接口改造", "content_hash": em["w1.md"]["sha256"]}],
                "verify_state": "confirmed",
            }, ensure_ascii=False),
        ]) + "\n", encoding="utf-8")
        run_py(FACT_SCRIPT, ["upsert", "--output", str(ex_fs), "--input", str(eb)])
        run_py(FACT_SCRIPT, ["apply-decision", "--output", str(ex_fs), "--fact-id", "F-003", "--decision", "exclude", "--reason", "排除"])
        publish_via_review(ex_fs)
        ex_wout = tmp_path / "ex_wout"
        run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(ex_fs), "--output", str(ex_wout)])
        od_ex = json.loads(run_py(WRITER_SCRIPT, ["record-outline", "--output", str(ex_wout), "--stdin"], stdin_text="## 提纲\n- [F-001]").stdout)["outline_digest"]
        r_exc = run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(ex_wout), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "draft", "outline_digest": od_ex, "body_markdown": "引用 [F-001]", "checklist_markdown": "清单误引 [F-003]", "ppt_handoff_markdown": "P2 [F-001]"
        }, ensure_ascii=False))
        assert "EXCLUDED_FACT_CITED" in r_exc.stderr
        r_cfl = run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(ex_wout), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od_ex, "body_markdown": "引用 [F-001] 与 [F-002]", "checklist_markdown": "无", "ppt_handoff_markdown": "P2 [F-001]"
        }, ensure_ascii=False))
        assert "CONFLICT_FACT_IN_FINAL" in r_cfl.stderr
        r_cfl_handoff = run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(ex_wout), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od_ex, "body_markdown": "引用 [F-001]", "checklist_markdown": "无", "ppt_handoff_markdown": "P2 [F-002]"
        }, ensure_ascii=False))
        assert "CONFLICT_FACT_IN_FINAL" in r_cfl_handoff.stderr
        r_cfl_chk_ok = json.loads(run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(ex_wout), "--stdin"], stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od_ex, "body_markdown": "引用 [F-001]", "checklist_markdown": "核验争议项 [F-002]", "ppt_handoff_markdown": "P2 [F-001]"
        }, ensure_ascii=False)).stdout)
        assert any("F-002" in w for w in r_cfl_chk_ok.get("warnings", []))
        assert od_ex and json.loads(run_py(WRITER_SCRIPT, ["record-outline", "--output", str(ex_wout), "--stdin"], stdin_text="## 提纲\n- [F-001]").stdout)["next_action"] == "PROCEED_TO_DRAFT"

        # Deliver a working release in ex_wout, then rescan ex_fs WITHOUT reconcile -> check-status MUST revoke stale Writer release!
        ex_deliv = deliver_writer_bundle(
            ex_wout, "final", od_ex,
            "# 年度总结\n完成 [F-001]。\n",
            "无待补。\n",
            "# Handoff\n- [F-001]\n",
        )
        assert Path(ex_deliv["files"]["年终总结_终稿.md"]).exists()

        # Rescanning ex_fs (e.g. adding secret file) without reconcile+render MUST block Writer prepare-workspace AND revoke existing release via check-status!
        (ex_src / "w2.md").write_text("内部资料 不得外传。\n", encoding="utf-8")
        r_ex2 = json.loads(run_py(SCAN_SCRIPT, ["scan", "--sources", str(ex_src), "--output", str(ex_fs)]).stdout)
        # Workspace-mode read-excel BEFORE ack-pause MUST be rejected due to Checkpoint A!
        make_xlsx(ex_src / "data_pause.xlsx", {"汇总": [["指标", "值"], ["收入", 100]]})
        r_ex3 = json.loads(run_py(SCAN_SCRIPT, ["scan", "--sources", str(ex_src), "--output", str(ex_fs)]).stdout)
        run_py(SCAN_SCRIPT, ["read-excel", "--file", str(ex_src / "data_pause.xlsx"), "--output", str(ex_fs)], expect_ok=False)
        run_py(FACT_SCRIPT, ["ack-pause", "--output", str(ex_fs), "--scan-id", r_ex3["scan_id"], "--note", "测试"])
        run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(ex_fs)], expect_ok=False, cwd=str(wr_ws_parent))
        chk_drift = json.loads(run_py(WRITER_SCRIPT, ["check-status", "--output", str(ex_wout)]).stdout)
        assert len(chk_drift["newly_revoked_releases"]) == 1 and chk_drift["active_writer_releases"] == []
        assert Path(ex_deliv["files"]["年终总结_终稿.md"]).exists()

        # Regression tests for remaining Codex findings (#1 reuse-fs no deadlock, #3 standalone scan mismatch, #7 initial init recover, #8 releases.json protection):
        # 1) Reuse Organizer workspace in SAME directory (--reuse-fact-store) succeeds without lock deadlock!
        reuse_fs = tmp_path / "reuse_fs"
        reuse_src = tmp_path / "reuse_src"
        reuse_src.mkdir()
        (reuse_src / "r1.md").write_text("2026年Q1本人主导完成统一配置中心上线。\n", encoding="utf-8")
        run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(reuse_src), "--output", str(reuse_fs), "--role", "研发", "--period", "2026"])
        rm = {Path(f["path"]).name: f for f in json.loads((reuse_fs / ".cache" / "manifest.json").read_text(encoding="utf-8"))["files"]}
        run_py(FACT_SCRIPT, ["upsert", "--output", str(reuse_fs), "--stdin"], stdin_text=json.dumps({
            "topic": "配置中心", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026-Q1",
            "claim": "主导完成统一配置中心上线", "metric_detail": None,
            "sources": [{"source_type": "document", "file": "r1.md", "loc": "L1", "quote": "2026年Q1本人主导完成统一配置中心上线", "content_hash": rm["r1.md"]["sha256"]}],
            "verify_state": "confirmed",
        }, ensure_ascii=False) + "\n")
        publish_via_review(reuse_fs)
        run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(reuse_fs), "--reuse-fact-store"])
        # Protected .cache/releases.json must be rejected!
        run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(reuse_fs), "--output", str(tmp_path / "rel_prot_ws"), "--input-files", str((tmp_path / "rel_prot_ws" / ".cache" / "releases.json").resolve())], expect_ok=False)
        od_reuse = json.loads(run_py(WRITER_SCRIPT, ["record-outline", "--output", str(reuse_fs), "--stdin"], stdin_text="## 提纲\n- [F-001]").stdout)["outline_digest"]
        reuse_deliv = deliver_writer_bundle(reuse_fs, "final", od_reuse, "# 年度工作总结\n完成配置中心上线 [F-001]。\n", "无待补。\n", "# Handoff\n- [F-001]\n")
        assert Path(reuse_deliv["files"]["年终总结_终稿.md"]).exists() and (reuse_fs / "整理交付" / "版本_v1").exists()
        chk_reuse = json.loads(run_py(WRITER_SCRIPT, ["check-status", "--output", str(reuse_fs)]).stdout)
        assert len(chk_reuse["active_writer_releases"]) == 1

        # 2) Standalone scan on existing workspace with different --sources MUST fail with SOURCE_MISMATCH!
        r_scan_mis = run_py(SCAN_SCRIPT, ["scan", "--sources", str(ex_src), "--output", str(reuse_fs)], expect_ok=False)
        assert "SOURCE_MISMATCH" in r_scan_mis.stderr

        # 3) Interrupted initial init crash recovery BEFORE even the first meta.json was moved in!
        init_crash = tmp_path / "init_crash"
        init_crash.mkdir()
        meta_init = json.dumps({"schema_version": "1.3", "suite": "wanglaosi-yearend-master", "subject_person": "研发", "report_period": "2026", "source_dirs": [str(reuse_src.resolve())]}, ensure_ascii=False)
        decs_init = json.dumps({"decisions": {}}, ensure_ascii=False)
        (init_crash / ".txn_0_1_0000").write_text(meta_init, encoding="utf-8")
        (init_crash / ".txn_1_1_aaaa").write_text("", encoding="utf-8")
        (init_crash / ".txn_2_1_bbbb").write_text(decs_init, encoding="utf-8")
        (init_crash / ".store_txn.json").write_text(json.dumps({
            "state": "prepared",
            "ops": [
                {"target": "meta.json", "staged": ".txn_0_1_0000", "sha256": hashlib.sha256(meta_init.encode("utf-8")).hexdigest(), "pre_state": {"existed": False, "sha256": ""}},
                {"target": "facts.jsonl", "staged": ".txn_1_1_aaaa", "sha256": hashlib.sha256(b"").hexdigest(), "pre_state": {"existed": False, "sha256": ""}},
                {"target": "user_decisions.json", "staged": ".txn_2_1_bbbb", "sha256": hashlib.sha256(decs_init.encode("utf-8")).hexdigest(), "pre_state": {"existed": False, "sha256": ""}},
            ],
        }), encoding="utf-8")
        # Plain/untrusted partial dir without valid .store_txn.json still rejected, while pre-meta init crash recovers cleanly!
        run_py(FACT_SCRIPT, ["recover", "--output", str(init_crash)])
        assert (init_crash / "meta.json").exists() and (init_crash / "facts.jsonl").exists() and (init_crash / "user_decisions.json").exists() and not (init_crash / ".store_txn.json").exists()

        # 4) Interrupted staging/publishing cleanup: deletes ONLY hash-verified expected files & preserves unknown extra files!
        stg_clean = conc_ws / ".cache" / "tmp_releases" / "stg_clean"
        stg_clean.mkdir(parents=True, exist_ok=True)
        (stg_clean / "ok.md").write_text("clean_staged", encoding="utf-8")
        stg_extra = conc_ws / ".cache" / "tmp_releases" / "stg_extra"
        stg_extra.mkdir(parents=True, exist_ok=True)
        (stg_extra / "a.md").write_text("expected_staged", encoding="utf-8")
        (stg_extra / "user_extra.md").write_text("do_not_delete_unknown", encoding="utf-8")
        creg = json.loads((conc_ws / ".cache" / "releases.json").read_text(encoding="utf-8"))
        creg["releases"].append({
            "release_id": "写作交付:staging:clean",
            "release_root": "写作交付",
            "version": "",
            "rel_dir": "",
            "staging_rel": ".cache/tmp_releases/stg_clean",
            "file_hashes": {"ok.md": hashlib.sha256(b"clean_staged").hexdigest()},
            "status": "staging",
            "revoked": False,
        })
        creg["releases"].append({
            "release_id": "写作交付:版本_v1:extra",
            "release_root": "写作交付",
            "version": "版本_v1",
            "rel_dir": "写作交付/版本_v1",
            "staging_rel": ".cache/tmp_releases/stg_extra",
            "file_hashes": {"a.md": hashlib.sha256(b"expected_staged").hexdigest()},
            "status": "publishing",
            "revoked": False,
        })
        (conc_ws / ".cache" / "releases.json").write_text(json.dumps(creg, ensure_ascii=False, indent=2), encoding="utf-8")
        chk_unfin = json.loads(run_py(WRITER_SCRIPT, ["check-status", "--output", str(conc_ws)]).stdout)
        assert chk_unfin["active_writer_releases"] == []
        assert not stg_clean.exists()
        assert not (stg_extra / "a.md").exists() and (stg_extra / "user_extra.md").read_text(encoding="utf-8") == "do_not_delete_unknown"
        creg_after = json.loads((conc_ws / ".cache" / "releases.json").read_text(encoding="utf-8"))
        assert creg_after["releases"][-1]["revoked"] is True and creg_after["releases"][-1]["revoked_reason"] == "interrupted_publish_kept_extra_files"

        # 5) Writer ownership guard (#5): pre-existing unmanaged .cache/writer_outline.md or writer_audit_snapshot.json MUST NOT be overwritten/deleted!
        own_ws = tmp_path / "own_ws"
        own_ws.mkdir()
        (own_ws / ".cache").mkdir()
        shutil.copy2(reuse_fs / "meta.json", own_ws / "meta.json")
        shutil.copy2(reuse_fs / "facts.jsonl", own_ws / "facts.jsonl")
        shutil.copy2(reuse_fs / "user_decisions.json", own_ws / "user_decisions.json")
        (own_ws / ".cache" / "writer_audit_snapshot.json").write_text('{"user": true}', encoding="utf-8")
        r_own_aud = run_py(WRITER_SCRIPT, ["prepare-workspace", "--output", str(own_ws)], expect_ok=False)
        assert "OVERWRITE_FORBIDDEN" in r_own_aud.stderr and (own_ws / ".cache" / "writer_audit_snapshot.json").read_text(encoding="utf-8") == '{"user": true}'
        (own_ws / ".cache" / "writer_audit_snapshot.json").unlink()
        (own_ws / ".cache" / "writer_outline.md").write_text("用户自写提纲", encoding="utf-8")
        run_py(WRITER_SCRIPT, ["prepare-workspace", "--output", str(own_ws)])
        r_own_ol = run_py(WRITER_SCRIPT, ["record-outline", "--output", str(own_ws), "--stdin"], stdin_text="## 新提纲", expect_ok=False)
        assert "OVERWRITE_FORBIDDEN" in r_own_ol.stderr and (own_ws / ".cache" / "writer_outline.md").read_text(encoding="utf-8") == "用户自写提纲"

        # 6) Transient upstream .store_txn.json excludes from active without permanent revocation (#7), then recovers cleanly!
        (reuse_fs / ".store_txn.json").write_text('{"state": "prepared", "ops": []}', encoding="utf-8")
        chk_trans = json.loads(run_py(WRITER_SCRIPT, ["check-status", "--output", str(reuse_fs)]).stdout)
        assert chk_trans["active_writer_releases"] == [] and len(chk_trans["temporarily_unavailable_releases"]) == 1
        assert chk_trans["newly_revoked_releases"] == []
        (reuse_fs / ".store_txn.json").unlink()
        chk_restored = json.loads(run_py(WRITER_SCRIPT, ["check-status", "--output", str(reuse_fs)]).stdout)
        assert len(chk_restored["active_writer_releases"]) == 1

        # 7) Canonical bidirectional AB / BA concurrent check-status test (#8: no deadlock when A references B and B references A)
        bi_a = tmp_path / "bi_a"
        bi_b = tmp_path / "bi_b"
        run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(reuse_src), "--output", str(bi_a), "--role", "研发", "--period", "2026"])
        run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(reuse_src), "--output", str(bi_b), "--role", "研发", "--period", "2026"])
        for bi_d in (bi_a, bi_b):
            bm = {Path(f["path"]).name: f for f in json.loads((bi_d / ".cache" / "manifest.json").read_text(encoding="utf-8"))["files"]}
            run_py(FACT_SCRIPT, ["upsert", "--output", str(bi_d), "--stdin"], stdin_text=json.dumps({
                "topic": "配置中心", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026-Q1",
                "claim": "主导完成统一配置中心上线", "metric_detail": None,
                "sources": [{"source_type": "document", "file": "r1.md", "loc": "L1", "quote": "2026年Q1本人主导完成统一配置中心上线", "content_hash": bm["r1.md"]["sha256"]}],
                "verify_state": "confirmed",
            }, ensure_ascii=False) + "\n")
            publish_via_review(bi_d)
        # bi_a writes referencing bi_b, AND bi_b writes referencing bi_a!
        run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(bi_b), "--output", str(bi_a)])
        od_a = json.loads(run_py(WRITER_SCRIPT, ["record-outline", "--output", str(bi_a), "--stdin"], stdin_text="## 提纲\n- [F-001]").stdout)["outline_digest"]
        deliver_writer_bundle(bi_a, "final", od_a, "# 总结\n[F-001]\n", "无\n", "# PPT\n[F-001]\n")
        run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(bi_a), "--output", str(bi_b)])
        od_b = json.loads(run_py(WRITER_SCRIPT, ["record-outline", "--output", str(bi_b), "--stdin"], stdin_text="## 提纲\n- [F-001]").stdout)["outline_digest"]
        deliver_writer_bundle(bi_b, "final", od_b, "# 总结\n[F-001]\n", "无\n", "# PPT\n[F-001]\n")
        with concurrent.futures.ThreadPoolExecutor(max_workers=2) as bi_pool:
            f_a = bi_pool.submit(run_py, WRITER_SCRIPT, ["check-status", "--output", str(bi_a)])
            f_b = bi_pool.submit(run_py, WRITER_SCRIPT, ["check-status", "--output", str(bi_b)])
            ra = json.loads(f_a.result(timeout=15).stdout)
            rb = json.loads(f_b.result(timeout=15).stdout)
        assert len(ra["active_writer_releases"]) == 1 and len(rb["active_writer_releases"]) == 1

        # 8) Regression tests for remaining Codex round-3 findings:
        # 8a) Interrupted os.link before os.unlink (same inode on target + staged for not-existed target) recovers cleanly!
        link_crash = tmp_path / "link_crash"
        link_crash.mkdir()
        (link_crash / ".txn_0_1_0000").write_text(meta_init, encoding="utf-8")
        (link_crash / ".txn_1_1_aaaa").write_text("", encoding="utf-8")
        (link_crash / ".txn_2_1_bbbb").write_text(decs_init, encoding="utf-8")
        os.link(link_crash / ".txn_0_1_0000", link_crash / "meta.json")
        (link_crash / ".store_txn.json").write_text(json.dumps({
            "state": "prepared",
            "ops": [
                {"target": "meta.json", "staged": ".txn_0_1_0000", "sha256": hashlib.sha256(meta_init.encode("utf-8")).hexdigest(), "pre_state": {"existed": False, "sha256": ""}},
                {"target": "facts.jsonl", "staged": ".txn_1_1_aaaa", "sha256": hashlib.sha256(b"").hexdigest(), "pre_state": {"existed": False, "sha256": ""}},
                {"target": "user_decisions.json", "staged": ".txn_2_1_bbbb", "sha256": hashlib.sha256(decs_init.encode("utf-8")).hexdigest(), "pre_state": {"existed": False, "sha256": ""}},
            ],
        }), encoding="utf-8")
        run_py(FACT_SCRIPT, ["recover", "--output", str(link_crash)])
        assert (link_crash / "meta.json").exists() and not (link_crash / ".txn_0_1_0000").exists() and not (link_crash / ".store_txn.json").exists()

        # 8b) Recover rejects post-crash file swapped with different inode/mtime even if same sha256!
        swap_ws = tmp_path / "swap_ws"
        swap_ws.mkdir()
        (swap_ws / "meta.json").write_text(meta_init, encoding="utf-8")
        (swap_ws / "facts.jsonl").write_text("", encoding="utf-8")
        (swap_ws / "user_decisions.json").write_text(decs_init, encoding="utf-8")
        decs_st = (swap_ws / "user_decisions.json").lstat()
        # Replace with a brand new inode carrying same sha256!
        (swap_ws / "user_decisions.json").unlink()
        (swap_ws / "user_decisions.json").write_text(decs_init, encoding="utf-8")
        new_decs = json.dumps({"decisions": {"F-001": {"decision": "confirm"}}}, ensure_ascii=False)
        (swap_ws / ".txn_0_1_cccc").write_text(new_decs, encoding="utf-8")
        (swap_ws / ".store_txn.json").write_text(json.dumps({
            "state": "prepared",
            "ops": [{
                "target": "user_decisions.json",
                "staged": ".txn_0_1_cccc",
                "sha256": hashlib.sha256(new_decs.encode("utf-8")).hexdigest(),
                "pre_state": {
                    "existed": True,
                    "sha256": hashlib.sha256(decs_init.encode("utf-8")).hexdigest(),
                    "dev_ino": [decs_st.st_dev, decs_st.st_ino],
                    "mtime_ns": decs_st.st_mtime_ns,
                },
            }],
        }), encoding="utf-8")
        run_py(FACT_SCRIPT, ["recover", "--output", str(swap_ws)], expect_ok=False)
        assert (swap_ws / "user_decisions.json").read_text(encoding="utf-8") == decs_init

        # 8c) Protected .cache/managed_files.json passed via --input-files is rejected untouched!
        mg_p = own_ws / ".cache" / "managed_files.json"
        mg_before = mg_p.read_bytes()
        r_mg = run_py(WRITER_SCRIPT, ["prepare-workspace", "--output", str(own_ws), "--input-files", str(mg_p)], expect_ok=False)
        assert "OVERWRITE_FORBIDDEN" in r_mg.stderr and mg_p.read_bytes() == mg_before

        # 8d) Valid published Organizer v1 followed by trailing failed infra publish entry STILL works for render & Writer!
        treg_p = reuse_fs / ".cache" / "releases.json"
        treg = json.loads(treg_p.read_text(encoding="utf-8"))
        treg["releases"].append({
            "release_id": "整理交付:版本_v2:failtail",
            "release_root": "整理交付",
            "version": "版本_v2",
            "rel_dir": "整理交付/版本_v2",
            "file_hashes": {"x": "0" * 64},
            "status": "failed",
            "revoked": True,
            "revoked_reason": "interrupted_publish",
        })
        treg_p.write_text(json.dumps(treg, ensure_ascii=False, indent=2), encoding="utf-8")
        # Both publish_via_review (reuses v1!) and check-status + new Writer prepare-workspace succeed!
        re_v1 = publish_via_review(reuse_fs)
        assert re_v1["reused"] is True and re_v1["version"] == "版本_v1"
        chk_tail = json.loads(run_py(WRITER_SCRIPT, ["check-status", "--output", str(reuse_fs)]).stdout)
        assert len(chk_tail["active_writer_releases"]) == 1
        run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(reuse_fs), "--output", str(tmp_path / "tail_writer")])

        # 8e) Transient unreadable upstream release file returns temporarily_unavailable WITHOUT permanently revoking!
        if os.geteuid() != 0:
            v1_org_file = reuse_fs / "整理交付" / "版本_v1" / "年度工作事实库.md"
            old_mode = v1_org_file.stat().st_mode & 0o777
            try:
                v1_org_file.chmod(0o000)
                chk_io = json.loads(run_py(WRITER_SCRIPT, ["check-status", "--output", str(reuse_fs)]).stdout)
                assert chk_io["active_writer_releases"] == [] and len(chk_io["temporarily_unavailable_releases"]) == 1
                assert chk_io["newly_revoked_releases"] == []
            finally:
                v1_org_file.chmod(old_mode)
            chk_io_ok = json.loads(run_py(WRITER_SCRIPT, ["check-status", "--output", str(reuse_fs)]).stdout)
            assert len(chk_io_ok["active_writer_releases"]) == 1

            # 8f) Interrupted Writer 'publishing' release with transient io_error stays 'publishing' (NOT revoked!) and auto-finalizes after I/O recovers!
            wr_reg_p = reuse_fs / ".cache" / "releases.json"
            wr_reg_data = json.loads(wr_reg_p.read_text(encoding="utf-8"))
            w_entry = [r for r in wr_reg_data["releases"] if r.get("release_root") == "写作交付" and not r.get("revoked")][-1]
            w_entry["status"] = "publishing"
            wr_reg_p.write_text(json.dumps(wr_reg_data, ensure_ascii=False, indent=2), encoding="utf-8")
            w_file = reuse_fs / w_entry["rel_dir"] / "年终总结_终稿.md"
            w_mode = w_file.stat().st_mode & 0o777
            try:
                w_file.chmod(0o000)
                chk_pub_io = json.loads(run_py(WRITER_SCRIPT, ["check-status", "--output", str(reuse_fs)]).stdout)
                assert chk_pub_io["active_writer_releases"] == []
                mid_reg = json.loads(wr_reg_p.read_text(encoding="utf-8"))
                mid_w = [r for r in mid_reg["releases"] if r.get("release_id") == w_entry["release_id"]][0]
                assert mid_w["status"] == "publishing" and mid_w["revoked"] is False
            finally:
                w_file.chmod(w_mode)
            chk_pub_ok = json.loads(run_py(WRITER_SCRIPT, ["check-status", "--output", str(reuse_fs)]).stdout)
            assert len(chk_pub_ok["active_writer_releases"]) == 1
            after_reg = json.loads(wr_reg_p.read_text(encoding="utf-8"))
            after_w = [r for r in after_reg["releases"] if r.get("release_id") == w_entry["release_id"]][0]
            assert after_w["status"] == "published" and after_w["revoked"] is False

        # 8g) Crash recovery for pending managed cache writes (temp inode binding!):
        # 8g-1: Same inode+hash as pending_tmp_dev/ino -> adopted & resumed cleanly!
        pend_ws = tmp_path / "pend_writer"
        pend_ws.mkdir()
        (pend_ws / ".cache").mkdir()
        shutil.copy2(reuse_fs / "meta.json", pend_ws / "meta.json")
        shutil.copy2(reuse_fs / "facts.jsonl", pend_ws / "facts.jsonl")
        shutil.copy2(reuse_fs / "user_decisions.json", pend_ws / "user_decisions.json")
        pend_ws_txt = json.dumps({"suite": "wanglaosi-yearend-master", "mode": "lightweight", "protected_source_dirs": [], "protected_input_files": [], "outline_sha256": ""}, ensure_ascii=False)
        (pend_ws / ".cache" / "writer_state.json").write_text(pend_ws_txt, encoding="utf-8")
        pws_st = (pend_ws / ".cache" / "writer_state.json").lstat()
        (pend_ws / ".cache" / "managed_files.json").write_text(json.dumps({
            "files": {
                ".cache/writer_state.json": {
                    "kind": "writer_state",
                    "pending_sha256": hashlib.sha256(pend_ws_txt.encode("utf-8")).hexdigest(),
                    "pending_tmp_rel": ".cache/.tmp_1_1111",
                    "pending_tmp_dev": pws_st.st_dev,
                    "pending_tmp_ino": pws_st.st_ino,
                    "sha256": "", "dev": None, "ino": None,
                }
            }
        }, ensure_ascii=False), encoding="utf-8")
        run_py(WRITER_SCRIPT, ["prepare-workspace", "--output", str(pend_ws)])

        # 8g-2: External/user file placed at target with MATCHING hash BEFORE install (different inode!) MUST NOT be adopted!
        ext_ws = tmp_path / "ext_samehash_ws"
        ext_ws.mkdir()
        (ext_ws / ".cache").mkdir()
        shutil.copy2(reuse_fs / "meta.json", ext_ws / "meta.json")
        shutil.copy2(reuse_fs / "facts.jsonl", ext_ws / "facts.jsonl")
        shutil.copy2(reuse_fs / "user_decisions.json", ext_ws / "user_decisions.json")
        (ext_ws / ".cache" / "writer_state.json").write_text(pend_ws_txt, encoding="utf-8")
        fake_tmp = ext_ws / ".cache" / ".tmp_99_dead"
        fake_tmp.write_text("", encoding="utf-8")
        ft_st = fake_tmp.lstat()
        (ext_ws / ".cache" / "managed_files.json").write_text(json.dumps({
            "files": {
                ".cache/writer_state.json": {
                    "kind": "writer_state",
                    "pending_sha256": hashlib.sha256(pend_ws_txt.encode("utf-8")).hexdigest(),
                    "pending_tmp_rel": ".cache/.tmp_99_dead",
                    "pending_tmp_dev": ft_st.st_dev,
                    "pending_tmp_ino": ft_st.st_ino,
                    "sha256": "", "dev": None, "ino": None,
                }
            }
        }, ensure_ascii=False), encoding="utf-8")
        r_ext_ws = run_py(WRITER_SCRIPT, ["prepare-workspace", "--output", str(ext_ws)], expect_ok=False)
        assert "OVERWRITE_FORBIDDEN" in r_ext_ws.stderr
        assert (ext_ws / ".cache" / "writer_state.json").read_text(encoding="utf-8") == pend_ws_txt

        # 8g-3: Organizer crash after writing content to .tmp_* BEFORE install + later secret rescan -> cleans leftover .tmp_* AND purges any installed orphan!
        pend_src = tmp_path / "pend_src"
        pend_out = tmp_path / "pend_out"
        pend_src.mkdir()
        pdoc = pend_src / "p1.md"
        pdoc.write_text("普通内容\n", encoding="utf-8")
        run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(pend_src), "--output", str(pend_out)])
        orphan_rel = ".cache/extracted/crash_pending_dummy.txt"
        orphan_txt = "此前未完成登记的提取正文中包含涉密内容"
        (pend_out / orphan_rel).write_text(orphan_txt, encoding="utf-8")
        orp_st = (pend_out / orphan_rel).lstat()
        leftover_tmp = pend_out / ".cache" / "extracted" / ".tmp_777_leaked"
        leftover_tmp_txt = "临时拷贝涉密正文，尚未link至正式路径"
        leftover_tmp.write_text(leftover_tmp_txt, encoding="utf-8")
        lt_st = leftover_tmp.lstat()
        pmreg = json.loads((pend_out / ".cache" / "managed_files.json").read_text(encoding="utf-8"))
        pmreg["files"][orphan_rel] = {
            "kind": "extracted",
            "pending_sha256": hashlib.sha256(orphan_txt.encode("utf-8")).hexdigest(),
            "pending_tmp_rel": ".cache/extracted/.tmp_222_done",
            "pending_tmp_dev": orp_st.st_dev,
            "pending_tmp_ino": orp_st.st_ino,
            "sha256": "", "dev": None, "ino": None,
        }
        pmreg["files"][".cache/extracted/uninstalled_secret.txt"] = {
            "kind": "extracted",
            "pending_sha256": hashlib.sha256(leftover_tmp_txt.encode("utf-8")).hexdigest(),
            "pending_tmp_rel": ".cache/extracted/.tmp_777_leaked",
            "pending_tmp_dev": lt_st.st_dev,
            "pending_tmp_ino": lt_st.st_ino,
            "sha256": "", "dev": None, "ino": None,
        }
        (pend_out / ".cache" / "managed_files.json").write_text(json.dumps(pmreg, ensure_ascii=False), encoding="utf-8")
        pdoc.write_text("绝对机密 不得外传。\n", encoding="utf-8")
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(pend_src), "--output", str(pend_out)])
        assert not (pend_out / orphan_rel).exists(), "Installed pending_tmp_dev/ino orphan extracted file was not purged!"
        assert not leftover_tmp.exists(), "Uninstalled .tmp_* copy in .cache/extracted/ was not wiped during reconciliation!"

        # 8h) Fault-injection tests for partial .tmp_*, read_error on .tmp_*, post-link failure inside write_managed_file, and post-replace inode swap:
        # 8h-1: Partial .tmp_* content and transient OSError MUST retain pending_* record (never drop silently!)
        import unittest.mock as _mock
        fault_ws = tmp_path / "fault_ws"
        fault_ws.mkdir()
        (fault_ws / ".cache").mkdir()
        part_tmp = fault_ws / ".cache" / ".tmp_part_111"
        part_tmp.write_text("partial_bytes", encoding="utf-8")
        pt_st = part_tmp.lstat()
        freg_part = {
            "files": {
                ".cache/partial_target.txt": {
                    "kind": "extracted",
                    "pending_sha256": hashlib.sha256(b"full_expected_bytes").hexdigest(),
                    "pending_tmp_rel": ".cache/.tmp_part_111",
                    "pending_tmp_dev": pt_st.st_dev,
                    "pending_tmp_ino": pt_st.st_ino,
                    "sha256": "", "dev": None, "ino": None,
                }
            }
        }
        (fault_ws / ".cache" / "managed_files.json").write_text(json.dumps(freg_part, ensure_ascii=False), encoding="utf-8")
        res_part_reg, _ = wg_mod.reconcile_pending_managed_files(fault_ws)
        assert ".cache/partial_target.txt" in res_part_reg["files"]
        assert res_part_reg["files"][".cache/partial_target.txt"].get("pending_cleanup_note", "").startswith("mismatch:")
        assert part_tmp.exists(), "Partial .tmp_* with mismatched hash should not be silently dropped without record!"

        if os.geteuid() != 0:
            part_tmp.write_text("full_expected_bytes", encoding="utf-8")
            pt_st2 = part_tmp.lstat()
            part_tmp.chmod(0o000)
            try:
                res_io_reg, _ = wg_mod.reconcile_pending_managed_files(fault_ws)
                assert ".cache/partial_target.txt" in res_io_reg["files"]
                assert res_io_reg["files"][".cache/partial_target.txt"].get("pending_cleanup_note", "").startswith("io_error:")
            finally:
                part_tmp.chmod(0o600)
            res_retry_reg, _ = wg_mod.reconcile_pending_managed_files(fault_ws)
            assert ".cache/partial_target.txt" not in res_retry_reg["files"] and not part_tmp.exists()

        # 8h-1b: Preserving orphaned_temps across write retry, target-confirm + io_error, and safe_unlink_managed
        orphan_ws = tmp_path / "fault_ws_orphan"
        (orphan_ws / ".cache").mkdir(parents=True)

        # (A) write_managed_file retry on same target after mismatch temp must preserve temp in orphaned_temps
        tmp_a = orphan_ws / ".cache" / ".tmp_retry_a"
        tmp_a.write_bytes(b"stale_partial_a")
        st_a = tmp_a.lstat()
        exp_a = hashlib.sha256(b"expected_a_bytes").hexdigest()
        (orphan_ws / ".cache" / "managed_files.json").write_text(
            json.dumps({
                "files": {
                    ".cache/retry_target.txt": {
                        "kind": "extracted",
                        "pending_sha256": exp_a,
                        "pending_tmp_rel": ".cache/.tmp_retry_a",
                        "pending_tmp_dev": st_a.st_dev,
                        "pending_tmp_ino": st_a.st_ino,
                        "sha256": "", "dev": None, "ino": None,
                    }
                },
                "orphaned_temps": [],
            }, ensure_ascii=False),
            encoding="utf-8",
        )
        wg_mod.write_managed_file(orphan_ws, ".cache/retry_target.txt", "fresh_clean_a", kind="extracted")
        assert (orphan_ws / ".cache" / "retry_target.txt").read_text(encoding="utf-8") == "fresh_clean_a"
        reg_after_retry = wg_mod.load_managed_registry(orphan_ws)
        assert any(
            o.get("tmp_rel") == ".cache/.tmp_retry_a" and o.get("status") == "mismatch"
            for o in reg_after_retry.get("orphaned_temps", [])
        ), f"Expected .tmp_retry_a in orphaned_temps after write retry: {reg_after_retry}"
        tmp_a.write_bytes(b"expected_a_bytes")
        reg_a_clean, _ = wg_mod.reconcile_pending_managed_files(orphan_ws)
        assert not tmp_a.exists() and reg_a_clean.get("orphaned_temps") == []

        # (B) Target already promoted + pending_tmp_rel unlink hits io_error -> target finalized, temp kept in orphaned_temps
        tgt_b = orphan_ws / ".cache" / "installed_b.txt"
        tmp_b = orphan_ws / ".cache" / ".tmp_inst_b"
        tmp_b.write_bytes(b"installed_b_bytes")
        os.link(str(tmp_b), str(tgt_b))
        st_b = tmp_b.lstat()
        exp_b = hashlib.sha256(b"installed_b_bytes").hexdigest()
        reg_b_init = wg_mod.load_managed_registry(orphan_ws)
        reg_b_init["files"][".cache/installed_b.txt"] = {
            "kind": "extracted",
            "pending_sha256": exp_b,
            "pending_tmp_rel": ".cache/.tmp_inst_b",
            "pending_tmp_dev": st_b.st_dev,
            "pending_tmp_ino": st_b.st_ino,
            "sha256": "", "dev": None, "ino": None,
        }
        (orphan_ws / ".cache" / "managed_files.json").write_text(json.dumps(reg_b_init, ensure_ascii=False), encoding="utf-8")
        with _mock.patch.object(os, "unlink", side_effect=PermissionError("injected unlink io_error")):
            reg_b_res, _ = wg_mod.reconcile_pending_managed_files(orphan_ws)
        meta_b = reg_b_res["files"].get(".cache/installed_b.txt", {})
        assert meta_b.get("sha256") == exp_b and "pending_tmp_rel" not in meta_b
        assert any(
            o.get("tmp_rel") == ".cache/.tmp_inst_b" and o.get("status") == "io_error"
            for o in reg_b_res.get("orphaned_temps", [])
        ), f"Expected .tmp_inst_b preserved in orphaned_temps: {reg_b_res}"
        reg_b_clean, _ = wg_mod.reconcile_pending_managed_files(orphan_ws)
        assert not tmp_b.exists() and tgt_b.exists() and reg_b_clean.get("orphaned_temps") == []

        # (C) safe_unlink_managed on target with mismatch pending temp -> preserves temp in orphaned_temps until cleared
        tgt_c = orphan_ws / ".cache" / "unlink_c.txt"
        tgt_c.write_bytes(b"old_c_bytes")
        st_tgt_c = tgt_c.lstat()
        tmp_c = orphan_ws / ".cache" / ".tmp_unlink_c"
        tmp_c.write_bytes(b"mismatch_c_bytes")
        st_tmp_c = tmp_c.lstat()
        exp_c = hashlib.sha256(b"expected_c_bytes").hexdigest()
        reg_c_init = wg_mod.load_managed_registry(orphan_ws)
        reg_c_init["files"][".cache/unlink_c.txt"] = {
            "kind": "extracted",
            "sha256": hashlib.sha256(b"old_c_bytes").hexdigest(),
            "dev": st_tgt_c.st_dev,
            "ino": st_tgt_c.st_ino,
            "pending_sha256": exp_c,
            "pending_tmp_rel": ".cache/.tmp_unlink_c",
            "pending_tmp_dev": st_tmp_c.st_dev,
            "pending_tmp_ino": st_tmp_c.st_ino,
        }
        (orphan_ws / ".cache" / "managed_files.json").write_text(json.dumps(reg_c_init, ensure_ascii=False), encoding="utf-8")
        reg_c_live = wg_mod.load_managed_registry(orphan_ws)
        assert wg_mod.safe_unlink_managed(orphan_ws, ".cache/unlink_c.txt", reg_c_live) is True
        wg_mod.save_managed_registry(orphan_ws, reg_c_live)
        assert not tgt_c.exists()
        reg_c_after = wg_mod.load_managed_registry(orphan_ws)
        assert ".cache/unlink_c.txt" not in reg_c_after["files"]
        assert any(
            o.get("tmp_rel") == ".cache/.tmp_unlink_c" and o.get("status") == "mismatch"
            for o in reg_c_after.get("orphaned_temps", [])
        ), f"Expected .tmp_unlink_c preserved in orphaned_temps: {reg_c_after}"
        tmp_c.write_bytes(b"expected_c_bytes")
        reg_c_clean, _ = wg_mod.reconcile_pending_managed_files(orphan_ws)
        assert not tmp_c.exists() and reg_c_clean.get("orphaned_temps") == []

        # (D) Cross-directory mismatch (tmp_rel parent != target_rel parent): must stay retained across consecutive retries
        (orphan_ws / ".cache" / "sub_d").mkdir(exist_ok=True)
        tmp_d = orphan_ws / ".cache" / "sub_d" / ".tmp_cross_d"
        tmp_d.write_bytes(b"cross_dir_bytes")
        st_d = tmp_d.lstat()
        exp_d = hashlib.sha256(b"cross_dir_bytes").hexdigest()
        reg_d_init = wg_mod.load_managed_registry(orphan_ws)
        reg_d_init["files"][".cache/cross_target.txt"] = {
            "kind": "extracted",
            "pending_sha256": exp_d,
            "pending_tmp_rel": ".cache/sub_d/.tmp_cross_d",
            "pending_tmp_dev": st_d.st_dev,
            "pending_tmp_ino": st_d.st_ino,
            "sha256": "", "dev": None, "ino": None,
        }
        (orphan_ws / ".cache" / "managed_files.json").write_text(json.dumps(reg_d_init, ensure_ascii=False), encoding="utf-8")
        wg_mod.write_managed_file(orphan_ws, ".cache/cross_target.txt", "clean_d", kind="extracted")
        for _retry in range(2):
            reg_d_retry, _ = wg_mod.reconcile_pending_managed_files(orphan_ws)
            assert tmp_d.exists(), "Cross-directory temp must NEVER be unlinked on retry!"
            assert any(
                o.get("tmp_rel") == ".cache/sub_d/.tmp_cross_d"
                and o.get("target_rel") == ".cache/cross_target.txt"
                and o.get("status") == "mismatch"
                for o in reg_d_retry.get("orphaned_temps", [])
            ), f"Cross-directory mismatch temp lost or changed status on retry: {reg_d_retry}"

        # 8h-2: Simulated failure AFTER os.link in write_managed_file retains ownership instead of rolling back!
        orig_stat = os.stat
        link_fail_target = ".cache/post_link_fail.txt"
        def _stat_raise_after_link(p, *a, **kw):
            if str(p) == "post_link_fail.txt" and kw.get("follow_symlinks") is False and (fault_ws / link_fail_target).exists():
                raise OSError("simulated post-link stat failure")
            return orig_stat(p, *a, **kw)
        with _mock.patch.object(wg_mod.os, "stat", side_effect=_stat_raise_after_link):
            try:
                wg_mod.write_managed_file(fault_ws, link_fail_target, "installed_content", kind="extracted")
                raise AssertionError("Expected simulated OSError")
            except OSError:
                pass
        assert (fault_ws / link_fail_target).exists()
        re_reg_after_fail = wg_mod.load_managed_registry(fault_ws)
        assert link_fail_target in re_reg_after_fail["files"] and re_reg_after_fail["files"][link_fail_target]["dev"] is not None

        # 8h-3: Swapping target inode AFTER replace before st_final check raises MANAGED_FILE_CHANGED (never records external inode!)
        orig_replace = os.replace
        swap_rel = ".cache/swap_after_replace.txt"
        wg_mod.write_managed_file(fault_ws, swap_rel, "v1", kind="extracted")
        def _replace_and_swap(src, dst, *a, **kw):
            orig_replace(src, dst, *a, **kw)
            if str(dst) == "swap_after_replace.txt":
                # Swap target with external file of same content
                p_swap = fault_ws / swap_rel
                p_swap.unlink()
                p_swap.write_text("v2", encoding="utf-8")
        with _mock.patch.object(wg_mod.os, "replace", side_effect=_replace_and_swap):
            try:
                wg_mod.write_managed_file(fault_ws, swap_rel, "v2", kind="extracted")
                raise AssertionError("Expected MANAGED_FILE_CHANGED on inode swap")
            except wg_mod.WorkspaceError as exc:
                assert exc.code == "MANAGED_FILE_CHANGED"

    print("  PASS: All Part D safety isolation, zero-write, non-overwrite, markitdown containment & writer_guard tests passed.")


def make_xls_biff5(path: Path, sheet_name: str, cells: List[tuple]) -> None:
    """Create a genuine binary BIFF5 .xls stream file readable by vendored xlrd."""
    import struct
    path.parent.mkdir(parents=True, exist_ok=True)
    def rec(rid: int, payload: bytes) -> bytes:
        return struct.pack("<HH", rid, len(payload)) + payload

    bof_wb = rec(0x0809, struct.pack("<HHHH", 0x0500, 0x0005, 0x0000, 0x0000))
    codepage = rec(0x0042, struct.pack("<H", 936))
    eof = rec(0x000A, b"")

    bof_sh = rec(0x0809, struct.pack("<HHHH", 0x0500, 0x0010, 0x0000, 0x0000))
    sh_recs = [bof_sh]
    for r, c, v in cells:
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            sh_recs.append(rec(0x0203, struct.pack("<HHHd", r, c, 0, float(v))))
        else:
            b = str(v).encode("gbk")
            sh_recs.append(rec(0x0204, struct.pack("<HHHH", r, c, 0, len(b)) + b))
    sh_recs.append(eof)
    sheet_bytes = b"".join(sh_recs)

    sname_b = sheet_name.encode("gbk")
    bs_dummy = rec(0x0085, struct.pack("<IHB", 0, 0, len(sname_b)) + sname_b)
    offset = len(bof_wb) + len(codepage) + len(bs_dummy) + len(eof)
    bs_real = rec(0x0085, struct.pack("<IHB", offset, 0, len(sname_b)) + sname_b)
    path.write_bytes(bof_wb + codepage + bs_real + eof + sheet_bytes)


def part_e_v2_capabilities_and_ppt() -> None:
    print("[Part E] Running v2 tests: vendored pypdf/xlrd, read-chunk, table audit/calc, vision, tone, critic cap, docx/pptx/html...")
    import xml.etree.ElementTree as ET
    import importlib.util as _iu

    # 1. Three copies of workspace_guard.py are byte-identical & vendor libraries present with zero .pyc
    assert ORG_GUARD.read_bytes() == WRITER_GUARD.read_bytes() == PPT_WORKSPACE_GUARD.read_bytes()
    assert (VENDOR_DIR / "pypdf" / "__init__.py").is_file() and (VENDOR_DIR / "xlrd" / "__init__.py").is_file()
    assert (VENDOR_DIR / "licenses" / "pypdf_LICENSE").is_file() and (VENDOR_DIR / "licenses" / "xlrd_LICENSE").is_file()

    with tempfile.TemporaryDirectory(prefix="yearend_v2_") as td:
        tmp_path = Path(td).resolve()
        src = tmp_path / "src_v2"
        src.mkdir()

        # 2. Legacy .xls, long doc (>12k chars), scanned/image file, report-only tone files, and rich xlsx table
        make_xls_biff5(src / "老报表.xls", "营收汇总", [
            (0, 0, "项目"), (0, 1, "对比期"), (0, 2, "本期"), (0, 3, "去年达标率"), (0, 4, "今年达标率"),
            (1, 0, "核心产品线"), (1, 1, 100), (1, 2, 120), (1, 3, 0.72), (1, 4, 0.75),
            (2, 0, "小计"), (2, 1, 100), (2, 2, 120),
        ])

        long_lines = [f"第{i}条记录：完成阶段任务{i}。" for i in range(1, 1100)]
        long_lines.append("尾部关键结论：最终实测响应降到 120ms。")
        (src / "长过程记录.txt").write_text("\n".join(long_lines), encoding="utf-8")

        # Personal weekly report vs tech spec vs department compilation
        (src / "01_3月个人周报.md").write_text(
            "本周我主要推进了客服接口联调，并梳理了上线风险，去年曾节约500万元。\n我主要完成自动化回归脚本落地。\n",
            encoding="utf-8",
        )
        (src / "02_系统技术方案.md").write_text(
            "架构选型独有词Alpha：采用微服务与双写方案，预计提升吞吐。\n",
            encoding="utf-8",
        )
        (src / "03_部门汇总周报.md").write_text(
            "部门汇报汇总：全组共计完成 12 个需求。\n",
            encoding="utf-8",
        )

        # Tiny valid 1x1 PNG image for vision queue test
        png_bytes = (
            b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01"
            b"\x08\x02\x00\x00\x00\x90wS\xde\x00\x00\x00\x0cIDATx\x9cc`\xf8\xcf\xc0\x00\x00\x03\x01\x01\x00"
            b"\x18\xdd\x8d\xb0\x00\x00\x00\x00IEND\xaeB`\x82"
        )
        (src / "看板截图.png").write_bytes(png_bytes)

        # Workbook with merged cell, 0, empty cell, subtotal, no-cache formula, and mixed basis
        wb_p = src / "综合台账.xlsx"
        with zipfile.ZipFile(wb_p, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
            zf.writestr("xl/workbook.xml", '<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="指标表" sheetId="1" r:id="rId1"/></sheets></workbook>')
            zf.writestr("xl/_rels/workbook.xml.rels", '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
            sh_xml = (
                '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
                '<row r="1"><c r="A1" t="inlineStr"><is><t>分部</t></is></c><c r="B1" t="inlineStr"><is><t>实际完成</t></is></c><c r="C1" t="inlineStr"><is><t>预算目标</t></is></c></row>'
                '<row r="2"><c r="A2" t="inlineStr"><is><t>华东区</t></is></c><c r="B2"><v>90</v></c><c r="C2"><v>100</v></c></row>'
                '<row r="3"><c r="A3" t="inlineStr"><is><t>华南区</t></is></c><c r="B3"><v>0</v></c><c r="C3"><v>50</v></c></row>'
                '<row r="4"><c r="A4" t="inlineStr"><is><t>小计</t></is></c><c r="B4"><f>SUM(B2:B3)</f></c></row>'
                '</sheetData><mergeCells count="1"><mergeCell ref="A2:A3"/></mergeCells></worksheet>'
            )
            zf.writestr("xl/worksheets/sheet1.xml", sh_xml)

        # Standalone macOS PDFKit probe if on darwin
        if sys.platform == "darwin":
            sys.path.insert(0, str(ORGANIZER_DIR / "scripts"))
            import scan_and_extract as sae_mod
            assert callable(sae_mod.extract_pdf_via_pdfkit)

        org_ws = tmp_path / "org_ws"
        boot = json.loads(run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(src), "--output", str(org_ws), "--role", "产品研发", "--period", "2026"]).stdout)
        manifest = json.loads((org_ws / ".cache" / "manifest.json").read_text(encoding="utf-8"))
        assert manifest["optional_packages"]["pypdf"] is True and manifest["optional_packages"]["xlrd"] is True

        # Check read-excel on .xls & read-chunk on truncated long file
        xls_read = run_py(SCAN_SCRIPT, ["read-excel", "--file", str(src / "老报表.xls"), "--output", str(org_ws)]).stdout
        assert "收入" not in xls_read and "核心产品线" in xls_read and "120" in xls_read
        chunk_out = run_py(SCAN_SCRIPT, ["read-chunk", "--file", str(src / "长过程记录.txt"), "--start", "11000", "--length", "12000", "--output", str(org_ws)]).stdout
        assert "最终实测响应降到 120ms" in chunk_out

        # Check table_audit audit-table + calc-metric (yoy, pp, share, completion, zero-denom)
        aud_tbl = json.loads(run_py(TABLE_AUDIT_SCRIPT, ["audit-table", "--file", str(wb_p), "--sheet", "指标表", "--output", str(org_ws)]).stdout)
        assert len(aud_tbl["merged_ranges"]) == 1 and len(aud_tbl["subtotal_rows"]) == 1 and len(aud_tbl["no_cache_formulas"]) == 1
        assert len(aud_tbl["warnings"]) >= 4

        yoy_res = json.loads(run_py(TABLE_AUDIT_SCRIPT, ["calc-metric", "--metric", "yoy", "--file", str(src / "老报表.xls"), "--cells", "B2", "C2", "--output", str(org_ws)]).stdout)
        assert yoy_res["result_str"] == "20" and yoy_res["unit"] == "%" and yoy_res["file_sha256"]

        pp_res1 = json.loads(run_py(TABLE_AUDIT_SCRIPT, ["calc-metric", "--metric", "pp", "--values", "72%", "75%"]).stdout)
        pp_res2 = json.loads(run_py(TABLE_AUDIT_SCRIPT, ["calc-metric", "--metric", "pp", "--file", str(src / "老报表.xls"), "--cells", "D2", "E2", "--output", str(org_ws)]).stdout)
        assert pp_res1["result_str"] == "+3" and pp_res1["unit"] == "个百分点"
        assert pp_res2["result_str"] == "+3" and pp_res2["unit"] == "个百分点"

        share_res = json.loads(run_py(TABLE_AUDIT_SCRIPT, ["calc-metric", "--metric", "share", "--values", "30", "120"]).stdout)
        comp_res = json.loads(run_py(TABLE_AUDIT_SCRIPT, ["calc-metric", "--metric", "completion", "--file", str(wb_p), "--sheet", "指标表", "--cells", "B2", "C2", "--output", str(org_ws)]).stdout)
        assert share_res["result_str"] == "25" and comp_res["result_str"] == "90"
        run_py(TABLE_AUDIT_SCRIPT, ["calc-metric", "--metric", "yoy", "--values", "0", "120"], expect_ok=False)
        # Regression checks: scientific notation (1E3->2000 == 100%), suppressed-sign [原值:-10], mixed % vs bare unit reject
        sci_res = json.loads(run_py(TABLE_AUDIT_SCRIPT, ["calc-metric", "--metric", "yoy", "--values", "1E3", "2000"]).stdout)
        neg_res = json.loads(run_py(TABLE_AUDIT_SCRIPT, ["calc-metric", "--metric", "share", "--values", "10 [原值:-10, 格式:0;0]", "20"]).stdout)
        assert sci_res["result_str"] == "100" and neg_res["result_str"] == "-50"
        run_py(TABLE_AUDIT_SCRIPT, ["calc-metric", "--metric", "share", "--values", "50%", "0.5"], expect_ok=False)
        # Regression check: multi-section & literal Excel percentage formats -> +3pp (not +30000pp or +300pp)
        pp_multi = json.loads(run_py(TABLE_AUDIT_SCRIPT, [
            "calc-metric", "--metric", "pp", "--values",
            "72% [原值:0.72, 格式:0%;-0%;0%]", "75% [原值:0.75, 格式:0%;-0%;0%]",
        ]).stdout)
        pp_lit_q = json.loads(run_py(TABLE_AUDIT_SCRIPT, [
            "calc-metric", "--metric", "pp", "--values",
            '72% [原值:72, 格式:0"%"]', '75% [原值:75, 格式:0"%"]',
        ]).stdout)
        pp_lit_b = json.loads(run_py(TABLE_AUDIT_SCRIPT, [
            "calc-metric", "--metric", "pp", "--values",
            r"72% [原值:72, 格式:0\%;-0\%;0\%]", r"75% [原值:75, 格式:0\%;-0\%;0\%]",
        ]).stdout)
        pp_color1 = json.loads(run_py(TABLE_AUDIT_SCRIPT, [
            "calc-metric", "--metric", "pp", "--values",
            "72% [原值:0.72, 格式:[Red]0%]", "75% [原值:0.75, 格式:[Red]0%]",
        ]).stdout)
        pp_color2 = json.loads(run_py(TABLE_AUDIT_SCRIPT, [
            "calc-metric", "--metric", "pp", "--values",
            "75% [原值:-0.75, 格式:0%;[Red]-0%]", "72% [原值:-0.72, 格式:0%;[Red]-0%]",
        ]).stdout)
        assert pp_multi["result_str"] == "+3" and pp_multi["unit"] == "个百分点"
        assert pp_lit_q["result_str"] == "+3" and pp_lit_b["result_str"] == "+3"
        assert pp_color1["result_str"] == "+3" and pp_color2["result_str"] == "+3"

        # Regression check: multi-line CSV logical coordinates vs physical line numbers
        ml_csv = tmp_path / "multiline.csv"
        ml_csv.write_text('项目,数值\n"第一行\n第二行",100\n第三行,120\n', encoding="utf-8")
        csv_yoy = json.loads(run_py(TABLE_AUDIT_SCRIPT, ["calc-metric", "--metric", "yoy", "--file", str(ml_csv), "--cells", "B2", "B3"]).stdout)
        assert csv_yoy["result_str"] == "20"
        assert [op["loc"] for op in csv_yoy["operands"]] == ["L3", "L4"], f"Expected L3,L4 got {csv_yoy['operands']}"

        # Check vision_queue + record-vision: valid image + second secret image lock-down
        assert any(Path(v["path"]).name == "看板截图.png" for v in manifest["vision_queue"])
        (src / "涉密截图.png").write_bytes(png_bytes + b"\x00sec")
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(src), "--output", str(org_ws)])
        vis_unsup = json.loads(run_py(FACT_SCRIPT, ["record-vision", "--output", str(org_ws), "--stdin"], stdin_text=json.dumps({
            "file": str(src / "看板截图.png"), "unit": "image", "model_supports_vision": False, "transcript": "",
        }, ensure_ascii=False)).stdout)
        assert vis_unsup["status"] == "unsupported" and vis_unsup["message"] == "当前模型不支持识图"

        # Secret detected on 涉密截图.png locks it permanently even if clean transcript resubmitted
        run_py(FACT_SCRIPT, ["record-vision", "--output", str(org_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "file": str(src / "涉密截图.png"), "unit": "image", "model_supports_vision": True, "transcript": "内部资料：未公开预算",
        }, ensure_ascii=False))
        run_py(FACT_SCRIPT, ["record-vision", "--output", str(org_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "file": str(src / "涉密截图.png"), "unit": "image", "model_supports_vision": True, "transcript": "试图覆盖成无涉密正文",
        }, ensure_ascii=False))
        # Clear scan pause triggered by 涉密截图 & reconcile vision secret revocation flag before continuing
        run_py(FACT_SCRIPT, ["reconcile", "--output", str(org_ws)])
        wf_sec = json.loads((org_ws / ".cache" / "workflow_state.json").read_text(encoding="utf-8"))
        run_py(FACT_SCRIPT, ["ack-pause", "--output", str(org_ws), "--scan-id", wf_sec["scan_id"], "--note", "已排除涉密截图"])

        vis_ok = json.loads(run_py(FACT_SCRIPT, ["record-vision", "--output", str(org_ws), "--stdin"], stdin_text=json.dumps({
            "file": str(src / "看板截图.png"), "unit": "image", "model_supports_vision": True, "transcript": "Q3 接口看板显示完成接口联调 18 项",
        }, ensure_ascii=False)).stdout)
        assert vis_ok["status"] == "extracted"
        # Clean rescan keeps active vision_extracted file intact AND keeps vision secret withhold locked!
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(src), "--output", str(org_ws)])
        assert (org_ws / vis_ok["extracted_text_file"]).exists()
        manifest = json.loads((org_ws / ".cache" / "manifest.json").read_text(encoding="utf-8"))
        sec_rec = next(f for f in manifest["files"] if Path(f["path"]).name == "涉密截图.png")
        assert sec_rec["withheld_for_secret"] is True and sec_rec["extracted_text_file"] == ""
        assert all(Path(v["path"]).name != "涉密截图.png" for v in manifest["vision_queue"])
        sec_receipt = json.loads((org_ws / ".cache" / "scan_receipt.json").read_text(encoding="utf-8"))
        assert any(Path(sf["path"]).name == "涉密截图.png" for sf in sec_receipt["secret_signal_files"])
        wf_sec_rescan = json.loads((org_ws / ".cache" / "workflow_state.json").read_text(encoding="utf-8"))
        assert wf_sec_rescan["should_pause"] is True

        # Check report-only style profile (only 01_3月个人周报.md, strips 500万元, excludes Alpha)
        sc_names = [Path(p).name for p in manifest["style_candidate_files"]]
        assert sc_names == ["01_3月个人周报.md"], f"Expected only personal report in style_candidate_files, got {sc_names}"
        sprof = json.loads(run_py(FACT_SCRIPT, ["build-style-profile", "--output", str(org_ws)]).stdout)
        sprof_txt = json.dumps(sprof, ensure_ascii=False)
        assert "推进" in sprof["frequent_action_verbs"] and "500" not in sprof_txt and "Alpha" not in sprof_txt and "<NUM>" in sprof_txt
        # Idempotent second scan after 涉密截图 had triggered pause in manifest: ensure clean pause state stays cleared if unchanged
        wf_sec2 = json.loads((org_ws / ".cache" / "workflow_state.json").read_text(encoding="utf-8"))
        if wf_sec2.get("should_pause") and not wf_sec2.get("checkpoint_a_cleared"):
            run_py(FACT_SCRIPT, ["ack-pause", "--output", str(org_ws), "--scan-id", wf_sec2["scan_id"], "--note", "confirm"])

        # Upsert verified facts from weekly report, xls calculation, and vision image, then publish Organizer v1
        wk_entry = next(f for f in manifest["files"] if Path(f["path"]).name == "01_3月个人周报.md")
        xls_entry = next(f for f in manifest["files"] if Path(f["path"]).name == "老报表.xls")
        img_entry = next(f for f in manifest["files"] if Path(f["path"]).name == "看板截图.png")
        batch_jsonl = "\n".join([
            json.dumps({
                "client_key": "k1", "topic": "核心产品线交付", "subject": "本人", "fact_type": "personal_action",
                "status": "completed", "period": "2026-03", "claim": "本人推进客服接口联调与风险梳理",
                "metric_detail": None,
                "sources": [{"source_type": "document", "file": wk_entry["path"], "loc": "Line 1", "quote": "推进了客服接口联调", "content_hash": wk_entry["sha256"]}],
                "verify_state": "confirmed",
            }, ensure_ascii=False),
            json.dumps({
                "client_key": "k2", "topic": "核心产品线交付", "subject": "团队", "fact_type": "metric",
                "status": "completed", "period": "2026", "claim": "团队负责核心产品线同比增长20%",
                "metric_detail": yoy_res["metric_detail_template"],
                "sources": [{"source_type": "document", "file": xls_entry["path"], "loc": "Sheet:营收汇总!C2", "quote": "120", "content_hash": xls_entry["sha256"]}],
                "verify_state": "confirmed",
            }, ensure_ascii=False),
            json.dumps({
                "client_key": "k3", "topic": "核心产品线交付", "subject": "本人", "fact_type": "personal_action",
                "status": "completed", "period": "2026-Q3", "claim": "看板显示Q3完成接口联调18项",
                "metric_detail": None,
                "sources": [{"source_type": "document", "file": img_entry["path"], "loc": "image", "quote": "完成接口联调 18 项", "content_hash": img_entry["sha256"]}],
                "verify_state": "confirmed",
            }, ensure_ascii=False),
        ])
        run_py(FACT_SCRIPT, ["upsert", "--output", str(org_ws), "--stdin"], stdin_text=batch_jsonl)
        publish_via_review(org_ws)

        # 3. Writer v2: style_profile handoff, critic max 2 rounds, unresolved blocker -> draft only, then final + docx/html/txt
        wr_ws = tmp_path / "wr_ws"
        wr_prep = json.loads(run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(org_ws), "--output", str(wr_ws)]).stdout)
        assert wr_prep["style_profile"] and wr_prep["style_profile"]["candidate_count"] == 1
        od1 = json.loads(run_py(WRITER_SCRIPT, ["record-outline", "--output", str(wr_ws), "--stdin"], stdin_text="## 提纲一\n- [F-001] [F-002]\n").stdout)["outline_digest"]

        # Critic 2-round limit + unresolved blocker gate
        c1 = json.loads(run_py(WRITER_SCRIPT, ["record-critic", "--output", str(wr_ws), "--stdin"], stdin_text=json.dumps({
            "outline_digest": od1, "mode": "subagent", "blocking_count": 1, "revision_applied": True, "issues": ["口径补充"],
        }, ensure_ascii=False)).stdout)
        assert c1["remaining_revision_rounds"] == 1
        c2 = json.loads(run_py(WRITER_SCRIPT, ["record-critic", "--output", str(wr_ws), "--stdin"], stdin_text=json.dumps({
            "outline_digest": od1, "mode": "subagent", "blocking_count": 1, "revision_applied": True, "issues": ["仍缺边界说明"],
        }, ensure_ascii=False)).stdout)
        assert c2["remaining_revision_rounds"] == 0 and c2["can_finalize"] is False
        # Round 3 MUST fail CRITIC_MAX_ROUNDS_EXCEEDED
        r3 = run_py(WRITER_SCRIPT, ["record-critic", "--output", str(wr_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "outline_digest": od1, "mode": "subagent", "blocking_count": 1, "revision_applied": True,
        }, ensure_ascii=False))
        assert "CRITIC_MAX_ROUNDS_EXCEEDED" in r3.stderr

        # Delivering/auditing 'final' while blocker unresolved fails; 'draft' succeeds
        r_blk = run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od1,
            "body_markdown": "# 总结\n本人推进了客服接口联调 [F-001]，团队核心产品线同比增长20% [F-002]。\n",
            "checklist_markdown": "无\n",
            "ppt_handoff_markdown": "# Handoff\n- 完成联调 [F-001]\n",
        }, ensure_ascii=False))
        assert "UNRESOLVED_CRITIC_BLOCKERS" in r_blk.stderr
        draft_deliv = deliver_writer_bundle(
            wr_ws, "draft", od1,
            "# 工作稿\n本人推进了客服接口联调 [F-001]。\n",
            "- 仍有待定口径\n",
            "# Handoff\n- 完成联调 [F-001]\n",
        )
        assert draft_deliv["version"] == "版本_v1"

        # Clean outline -> critic resolved -> final deliver with docx, html, txt!
        od2 = json.loads(run_py(WRITER_SCRIPT, ["record-outline", "--output", str(wr_ws), "--stdin"], stdin_text="## 正式提纲\n- [F-001] [F-002] [F-003]\n").stdout)["outline_digest"]
        run_py(WRITER_SCRIPT, ["record-critic", "--output", str(wr_ws), "--stdin"], stdin_text=json.dumps({
            "outline_digest": od2, "mode": "new_session", "blocking_count": 0, "revision_applied": True, "issues": [],
        }, ensure_ascii=False))
        body_final = (
            "# 2026 年度工作总结\n\n## 核心工作成果\n"
            "本人推进了客服接口联调与风险梳理 [F-001]，看板显示Q3完成接口联调18项 [F-003]。团队核心产品线同比增长20% [F-002]。\n\n"
            "| 指标 | 对比期 | 本期 | 变化 |\n| --- | --- | --- | --- |\n| 核心产品线 | 100 | 120 | +20% |\n"
        )
        handoff_final = "# 述职 PPT 交接摘要\n- 核心产品线团队增长 20% [F-002]\n- 本人推进联调 18 项 [F-001] [F-003]\n"
        aud_fin = json.loads(run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_ws), "--stdin"], stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od2,
            "body_markdown": body_final, "checklist_markdown": "已全部核对。\n", "ppt_handoff_markdown": handoff_final,
        }, ensure_ascii=False)).stdout)
        deliv_fin = json.loads(run_py(WRITER_SCRIPT, ["deliver", "--output", str(wr_ws), "--stdin"], stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od2, "bundle_digest": aud_fin["bundle_digest"],
            "export_formats": ["docx", "html", "txt"],
            "body_markdown": body_final, "checklist_markdown": "已全部核对。\n", "ppt_handoff_markdown": handoff_final,
        }, ensure_ascii=False)).stdout)
        docx_p = Path(deliv_fin["files"]["年终总结_终稿.docx"])
        html_p = Path(deliv_fin["files"]["年终总结_终稿.html"])
        txt_p = Path(deliv_fin["files"]["年终总结_终稿.txt"])
        assert docx_p.exists() and html_p.exists() and txt_p.exists()
        with zipfile.ZipFile(docx_p, "r") as dzf:
            doc_xml = dzf.read("word/document.xml").decode("utf-8")
            ET.fromstring(doc_xml.encode("utf-8"))
            assert "核心工作成果" in doc_xml and "<w:tbl>" in doc_xml
            assert 'w:header="720"' in doc_xml and 'w:footer="720"' in doc_xml and 'w:gutter="0"' in doc_xml
        # Re-recording exact same outline must NOT clear critic_state
        od1_again = json.loads(run_py(WRITER_SCRIPT, ["record-outline", "--output", str(wr_ws), "--stdin"], stdin_text="## 正式提纲\n- [F-001] [F-002] [F-003]\n").stdout)["outline_digest"]
        assert od1_again == od2
        wst_check = json.loads((wr_ws / ".cache" / "writer_state.json").read_text(encoding="utf-8"))
        assert (wst_check.get("critic_state") or {}).get("revisions_applied") == 1
        assert "核心工作成果" in html_p.read_text(encoding="utf-8") and "核心产品线" in txt_p.read_text(encoding="utf-8")

        # Pure read-only inspect-status leaves Writer workspace byte-identical
        wr_snap_before = dir_snapshot(wr_ws)
        ins_wr = json.loads(run_py(WRITER_SCRIPT, ["inspect-status", "--output", str(wr_ws)]).stdout)
        assert ins_wr["readonly"] is True and len(ins_wr["active_writer_releases"]) == 2
        assert dir_snapshot(wr_ws) == wr_snap_before

        # 4. wanglaosi-yearend-ppt: zero-write inspect on external wr_ws, QA checks, native .pptx + HTML preview + revocation propagation
        ppt_ws = tmp_path / "ppt_ws"
        ppt_prep = json.loads(run_py(PPT_GUARD_SCRIPT, ["prepare-workspace", "--writer-dir", str(wr_ws), "--output", str(ppt_ws)]).stdout)
        assert ppt_prep["doc_kind"] == "final" and ppt_prep["writer_release_id"] == deliv_fin["release_id"]
        assert dir_snapshot(wr_ws) == wr_snap_before

        # QA rejects single-point chart & oversized title
        bad_deck = {
            "theme": "workplace_clean",
            "meta": {"title": "测试汇报", "doc_kind": "final"},
            "slides": [
                {"layout": "cover", "title": "超长标题" * 20, "citations": ["[F-001]"]},
                {"layout": "data_chart", "title": "单点图表拦截", "chart": {"title": "单点", "categories": ["2026"], "values": [120]}, "citations": ["[F-002]"]},
            ],
        }
        r_bad_ppt = run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps(bad_deck, ensure_ascii=False))
        assert "PPT_QA_FAILED" in r_bad_ppt.stderr and "DATA_CHART_INSUFFICIENT_POINTS" in r_bad_ppt.stderr

        good_deck = {
            "theme": "workplace_clean",
            "meta": {"title": "2026 年度个人工作述职汇报", "doc_kind": "final"},
            "slides": [
                {"layout": "cover", "kicker": "2026 年度述职", "title": "2026 年度工作总结与述职汇报", "subtitle": "王老思 · 产品研发 · 2026", "notes": "各位评委好，今天汇报 2026 年工作。", "citations": ["[F-001]"]},
                {
                    "layout": "overview_kpi", "title": "完成客服联调推进与团队指标增长",
                    "kpis": [
                        {"label": "个人联调看板", "value": "18 项", "note": "Q3 完成联调"},
                        {"label": "核心产品线同比增长", "value": "+20%", "note": "团队业绩 100→120"},
                    ],
                    "bullets": ["本人推进客服接口联调与风险梳理 [F-001]"],
                    "notes": "先看年度总览核心成果。", "citations": ["[F-001]", "[F-002]"],
                },
                {
                    "layout": "data_chart", "title": "核心产品线对比期与本期实绩对比",
                    "chart": {"title": "核心产品线对比", "unit": "分", "series_name": "年度实绩", "categories": ["对比期", "本期"], "values": [1234567, 1234568]},
                    "bullets": ["同比计算：(120-100)/100 = 20% [F-002]", "零值测试：0"],
                    "notes": "对比期 100 到本期 120，同比增长 20%。", "citations": ["[F-002]"],
                },
                {
                    "layout": "comparison_table", "title": "重点工作与分工边界明细",
                    "table": {"headers": ["事项", "责任主体", "结果", "依据"], "rows": [["客服联调", "本人", 0, "[F-003]"], ["产品线营收", "团队", "+20%", "[F-002]"]]},
                    "notes": "清晰拆清个人动作与团队结果。", "citations": ["[F-002]", "[F-003]"],
                },
                {
                    "layout": "reflection_plan", "title": "真实不足复盘与明年工作计划",
                    "left_block": {"heading": "真实不足", "items": ["部分长文档初审前需回读尾部"]},
                    "right_block": {"heading": "明年计划", "items": ["把联调检查清单前置固化"]},
                    "notes": "最后汇报明年改进点。", "citations": ["[F-001]"],
                },
            ],
        }
        ppt_deliv = json.loads(run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_ws), "--stdin"], stdin_text=json.dumps(good_deck, ensure_ascii=False)).stdout)
        pptx_file = Path(ppt_deliv["files"]["年终述职汇报.pptx"])
        ppt_html = Path(ppt_deliv["files"]["述职演示_演讲者预览.html"])
        assert ppt_deliv["version"] == "版本_v1" and pptx_file.exists() and ppt_html.exists()
        assert dir_snapshot(wr_ws) == wr_snap_before

        # Deep verify OOXML structure of .pptx + schema roots + precision + embedded xlsx + HTML presenter controls
        sys.path.insert(0, str(PPT_DIR / "scripts"))
        import ppt_builder as pb_mod
        pptx_raw = pptx_file.read_bytes()
        pb_mod.verify_ooxml_package(pptx_raw)
        with zipfile.ZipFile(io.BytesIO(pptx_raw), "r") as pzf:
            assert "<a:tbl>" in pzf.read("ppt/slides/slide4.xml").decode("utf-8")
            ch_xml = pzf.read("ppt/charts/chart1.xml").decode("utf-8")
            assert "<c:barChart>" in ch_xml and "1234567" in ch_xml and "1234568" in ch_xml and "<c:externalData" in ch_xml
            assert "ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx" in pzf.namelist()
            assert "<p:presentationPr" in pzf.read("ppt/presProps.xml").decode("utf-8")
            assert "<p:viewPr" in pzf.read("ppt/viewProps.xml").decode("utf-8")
            thm_root = ET.fromstring(pzf.read("ppt/theme/theme1.xml"))
            for list_tag in ("fillStyleLst", "lnStyleLst", "effectStyleLst", "bgFillStyleLst"):
                found_el = next(el for el in thm_root.iter() if el.tag.endswith("}" + list_tag))
                assert len(list(found_el)) >= 3
            assert "各位评委好" in pzf.read("ppt/notesSlides/notesSlide1.xml").decode("utf-8")
        ppt_html_txt = ppt_html.read_text(encoding="utf-8")
        assert "togglePresenter" in ppt_html_txt and "toggleOverview" in ppt_html_txt and "?? ''" in ppt_html_txt

        # Reject nonexistent [F-999] AND per-slide uncited metric in fact_store mode
        bad_cite_deck = json.loads(json.dumps(good_deck, ensure_ascii=False))
        bad_cite_deck["slides"][0]["citations"] = ["[F-999]"]
        r_unk = run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps(bad_cite_deck, ensure_ascii=False))
        assert "UNKNOWN_FACT_CITED" in r_unk.stderr

        uncited_slide_deck = {
            "theme": "workplace_clean",
            "meta": {"title": "缺页级引用拦截", "doc_kind": "final"},
            "slides": [
                {"layout": "cover", "title": "开场", "citations": ["[F-001]"]},
                {"layout": "overview_kpi", "title": "完成情况", "kpis": [{"label": "交付", "value": "180项"}]},
            ],
        }
        r_unc = run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps(uncited_slide_deck, ensure_ascii=False))
        assert "UNCITED_SLIDE_IN_PPT" in r_unc.stderr
        uncited_cover_title_deck = {
            "theme": "workplace_clean",
            "meta": {"title": "封面标题含指标拦截", "doc_kind": "final"},
            "slides": [
                {"layout": "cover", "title": "全年完成180项交付"},
                {"layout": "overview_kpi", "title": "完成情况", "kpis": [{"label": "交付", "value": "180项"}], "citations": ["[F-001]"]},
            ],
        }
        r_unc_cov = run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps(uncited_cover_title_deck, ensure_ascii=False))
        assert "UNCITED_SLIDE_IN_PPT" in r_unc_cov.stderr
        uncited_cover_2000_deck = {
            "theme": "workplace_clean",
            "meta": {"title": "2000项拦截", "doc_kind": "final"},
            "slides": [
                {"layout": "cover", "title": "全年交付2000项"},
                {"layout": "overview_kpi", "title": "完成情况", "kpis": [{"label": "交付", "value": "180项"}], "citations": ["[F-001]"]},
            ],
        }
        r_unc_2k = run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps(uncited_cover_2000_deck, ensure_ascii=False))
        assert "UNCITED_SLIDE_IN_PPT" in r_unc_2k.stderr
        uncited_cover_dec_deck = {
            "theme": "workplace_clean",
            "meta": {"title": "小数金额拦截", "doc_kind": "final"},
            "slides": [
                {"layout": "cover", "title": "全年完成营收2000.5万元"},
                {"layout": "overview_kpi", "title": "完成情况", "kpis": [{"label": "交付", "value": "180项"}], "citations": ["[F-001]"]},
            ],
        }
        r_unc_dec = run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps(uncited_cover_dec_deck, ensure_ascii=False))
        assert "UNCITED_SLIDE_IN_PPT" in r_unc_dec.stderr
        valid_cover_year_deck = {
            "theme": "workplace_clean",
            "meta": {"title": "纯年份封面允许", "doc_kind": "final"},
            "slides": [
                {"layout": "cover", "title": "2026年工作总结"},
                {"layout": "overview_kpi", "title": "完成情况", "kpis": [{"label": "交付", "value": "18项"}], "citations": ["[F-001]"]},
            ],
        }
        run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_ws), "--stdin"], stdin_text=json.dumps(valid_cover_year_deck, ensure_ascii=False))

        # Style profile reconcile invalidation allows rebuild, never overwrites hand-edited profile, AND Writer ignores stale hand-edited profile
        sp_src = tmp_path / "sp_src"
        sp_src.mkdir()
        (sp_src / "01_周报.md").write_text("本周我推进了系统稳定性专项改造。\n", encoding="utf-8")
        sp_ws = tmp_path / "sp_ws"
        run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(sp_src), "--output", str(sp_ws), "--role", "研发", "--period", "2026"])
        run_py(FACT_SCRIPT, ["build-style-profile", "--output", str(sp_ws)])
        (sp_src / "01_周报.md").write_text("本周我推进了系统稳定性专项改造，并补齐了监控告警。\n", encoding="utf-8")
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(sp_src), "--output", str(sp_ws)])
        run_py(FACT_SCRIPT, ["reconcile", "--output", str(sp_ws)])
        sp_stale_obj = json.loads((sp_ws / ".cache" / "style_profile.json").read_text(encoding="utf-8"))
        assert sp_stale_obj["stale"] is True
        sp_rebuilt = json.loads(run_py(FACT_SCRIPT, ["build-style-profile", "--output", str(sp_ws)]).stdout)
        assert sp_rebuilt["stale"] is False and sp_rebuilt["candidate_count"] == 1
        # Hand-edited style_profile.json (stale=False, referencing prior sha) stays untouched on reconcile AND is ignored by Writer
        (sp_ws / ".cache" / "style_profile.json").write_text(json.dumps({
            "schema_version": "1.0", "stale": False, "candidate_count": 1,
            "bound_sources": {str((sp_src / "01_周报.md").resolve()): "0" * 64},
            "snippets": [{"source": "01_周报.md", "de_facted_excerpt": "不应被采纳的旧片段"}],
        }, ensure_ascii=False), encoding="utf-8")
        run_py(FACT_SCRIPT, ["reconcile", "--output", str(sp_ws)])
        assert "不应被采纳的旧片段" in (sp_ws / ".cache" / "style_profile.json").read_text(encoding="utf-8")
        publish_via_review(sp_ws)
        sp_wr = tmp_path / "sp_wr"
        sp_wr_prep = json.loads(run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(sp_ws), "--output", str(sp_wr)]).stdout)
        assert sp_wr_prep["style_profile"] is None
        # Corrupt vision_status.json must fail scan loudly with VISION_STATUS_UNREADABLE
        (sp_ws / ".cache" / "vision_status.json").write_text("{corrupt", encoding="utf-8")
        r_vis_bad = run_py(SCAN_SCRIPT, ["scan", "--sources", str(sp_src), "--output", str(sp_ws)], expect_ok=False)
        assert "VISION_STATUS_UNREADABLE" in r_vis_bad.stderr

        # Release-bound protection paths + protected_input_files enforcement even after writer_state switches, AND legacy unbound Writer release rejection
        src_a = tmp_path / "src_a"
        src_b = tmp_path / "src_b"
        src_a.mkdir(); src_b.mkdir()
        lw_wr = tmp_path / "lw_wr"
        run_py(WRITER_SCRIPT, ["prepare-workspace", "--sources", str(src_a), "--output", str(lw_wr)])
        (lw_wr / "PPT交付").mkdir()
        draft_a = lw_wr / "PPT交付" / "draft_a.md"
        draft_a.write_text("# 个人原稿\n完成核心联调。\n", encoding="utf-8")
        run_py(WRITER_SCRIPT, ["prepare-workspace", "--sources", str(src_a), "--input-files", str(draft_a), "--output", str(lw_wr)])
        lw_od = json.loads(run_py(WRITER_SCRIPT, ["record-outline", "--output", str(lw_wr), "--stdin"], stdin_text="## 提纲\n- 完成联调\n").stdout)["outline_digest"]
        deliver_writer_bundle(lw_wr, "draft", lw_od, "# 稿\n完成核心联调。\n", "无\n", "# Handoff\n- 完成联调\n")
        run_py(WRITER_SCRIPT, ["prepare-workspace", "--sources", str(src_b), "--output", str(lw_wr)])
        r_prot_src = run_py(PPT_GUARD_SCRIPT, ["prepare-workspace", "--writer-dir", str(lw_wr), "--output", str(src_a)], expect_ok=False)
        assert "NEEDS_USER_OUTPUT_DIR" in r_prot_src.stderr
        r_prot_inp = run_py(PPT_GUARD_SCRIPT, ["prepare-workspace", "--writer-dir", str(lw_wr), "--reuse-writer"], expect_ok=False)
        assert "OVERWRITE_FORBIDDEN" in r_prot_inp.stderr
        # Legacy Writer release missing protected_source_dirs/protected_input_files metadata must be rejected
        lw_rel_p = lw_wr / ".cache" / "releases.json"
        lw_rel = json.loads(lw_rel_p.read_text(encoding="utf-8"))
        for ritem in lw_rel["releases"]:
            ritem.get("metadata", {}).pop("protected_source_dirs", None)
            ritem.get("metadata", {}).pop("protected_input_files", None)
        lw_rel_p.write_text(json.dumps(lw_rel, ensure_ascii=False, indent=2), encoding="utf-8")
        r_leg = run_py(PPT_GUARD_SCRIPT, ["prepare-workspace", "--writer-dir", str(lw_wr), "--output", str(tmp_path / "leg_ppt")], expect_ok=False)
        assert "LEGACY_WRITER_RELEASE_UNBOUND" in r_leg.stderr

        # Temporary offline / EIO unreadable Organizer release reports unavailable (NOT permanent revoked) & recovers cleanly
        org_ws_bak = tmp_path / "org_ws_bak"
        org_ws.rename(org_ws_bak)
        unavail_chk = json.loads(run_py(PPT_GUARD_SCRIPT, ["check-status", "--output", str(ppt_ws)]).stdout)
        assert len(unavail_chk["temporarily_unavailable_ppt_releases"]) == 2 and len(unavail_chk["newly_revoked_ppt_releases"]) == 0
        org_ws_bak.rename(org_ws)
        recov_chk = json.loads(run_py(PPT_GUARD_SCRIPT, ["check-status", "--output", str(ppt_ws)]).stdout)
        assert len(recov_chk["active_ppt_releases"]) == 2 and len(recov_chk["newly_revoked_ppt_releases"]) == 0
        import ppt_guard as pg_mod
        from unittest.mock import patch as _mock_patch
        orig_inspect = pg_mod.wg.inspect_releases_readonly
        def _fake_io_err_inspect(out_d, rel_root):
            res = orig_inspect(out_d, rel_root)
            if res["active_releases"]:
                item = dict(res["active_releases"][-1])
                item["unavailable_state"] = "io_error"
                item["unavailable_reason"] = "read_error:mock_eio"
                res["active_releases"] = []
                res["unavailable_releases"] = [item]
            return res
        with _mock_patch.object(pg_mod.wg, "inspect_releases_readonly", side_effect=_fake_io_err_inspect):
            v_org, vc_org, _, _ = pg_mod._evaluate_fact_store_readonly(org_ws, expected_rel_id="", expected_snap="")
            assert v_org == "unavailable" and vc_org == "ORGANIZER_RELEASE_IO_UNAVAILABLE"
        import errno as _errno
        orig_read_txt = pg_mod.wg.read_text_nofollow
        def _fake_meta_eio(base_d, rel_p, *a, **kw):
            if rel_p == "meta.json":
                raise OSError(_errno.EIO, "mock eio reading meta.json")
            return orig_read_txt(base_d, rel_p, *a, **kw)
        with _mock_patch.object(pg_mod.wg, "read_text_nofollow", side_effect=_fake_meta_eio):
            v_meta, vc_meta, _, _ = pg_mod._evaluate_fact_store_readonly(org_ws, expected_rel_id="", expected_snap="")
            assert v_meta == "unavailable" and vc_meta == "UPSTREAM_IO_UNAVAILABLE"

        sa_h = tmp_path / "sa_handoff_dir" / "ppt_handoff.md"
        sa_h.parent.mkdir()
        sa_h.write_text("# Standalone\n- 完成 1 项\n", encoding="utf-8")
        sa_ws = tmp_path / "sa_ppt_ws"
        run_py(PPT_GUARD_SCRIPT, ["prepare-workspace", "--handoff", str(sa_h), "--output", str(sa_ws)])
        run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(sa_ws), "--stdin"], stdin_text=json.dumps(good_deck, ensure_ascii=False))
        sa_chk = json.loads(run_py(PPT_GUARD_SCRIPT, ["check-status", "--output", str(sa_ws)]).stdout)
        assert len(sa_chk["active_ppt_releases"]) == 1

        # Upstream secret rescan immediately blocks PPT EVEN BEFORE reconcile runs!
        pre_pptx_sha = hashlib.sha256(pptx_raw).hexdigest()
        (src / "01_3月个人周报.md").write_text("内部资料 不得外传：修改为涉密。", encoding="utf-8")
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(src), "--output", str(org_ws)])
        r_pre_rec = run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps(good_deck, ensure_ascii=False))
        assert "UPSTREAM_WRITER_REVOKED" in r_pre_rec.stderr or "CHECKPOINT_A_UNRESOLVED" in r_pre_rec.stderr
        run_py(FACT_SCRIPT, ["reconcile", "--output", str(org_ws)])
        ppt_chk = json.loads(run_py(PPT_GUARD_SCRIPT, ["check-status", "--output", str(ppt_ws)]).stdout)
        assert len(ppt_chk["newly_revoked_ppt_releases"]) == 2 and len(ppt_chk["active_ppt_releases"]) == 0
        assert hashlib.sha256(pptx_file.read_bytes()).hexdigest() == pre_pptx_sha

        # Built-in 3 flagship Dashi-adapted themes (valid OOXML + HTML preview + AGPL-3.0 LICENSE in ppt skill)
        ppt_lic_txt = (PPT_DIR / "LICENSE").read_text(encoding="utf-8")
        assert "GNU AFFERO GENERAL PUBLIC LICENSE" in ppt_lic_txt
        ppt_tp_txt = (PPT_DIR / "THIRD_PARTY_LICENSES.md").read_text(encoding="utf-8")
        assert "Copyright (c) 2026 chuspeeism" in ppt_tp_txt
        assert "d2b75389ca056a3a8fb5b997b79a098acce0c189" in ppt_tp_txt

        import ppt_builder as _pb_mod
        # WCAG AA >= 4.5:1 across all 6 themes (badges + rendered surface/warning/footer text pairs)
        for tid, pal in _pb_mod.THEMES.items():
            dark_ink = pal["cover_bg"] if _pb_mod._wcag_luminance(pal["cover_bg"]) < 0.05 else "0F172A"
            for bk in ("primary", "accent", "accent2", "warn_accent"):
                fg = _pb_mod._contrast_on(pal[bk], dark_ink, "FFFFFF")
                cr = _pb_mod._wcag_contrast_ratio(pal[bk], fg)
                assert cr >= 4.5, f"{tid}.{bk} contrast ratio {cr:.2f} < 4.5"
                assert _pb_mod._wcag_contrast_ratio(_pb_mod._readable_fg(pal[bk], pal["surface"], pal), pal["surface"]) >= 4.5
                assert _pb_mod._wcag_contrast_ratio(_pb_mod._readable_fg(pal[bk], pal["surface_tint"], pal), pal["surface_tint"]) >= 4.5
            assert _pb_mod._wcag_contrast_ratio(pal["warn_accent"], pal["warn_soft"]) >= 4.5, f"{tid} warn_accent/warn_soft < 4.5"
            assert _pb_mod._wcag_contrast_ratio(_pb_mod._readable_fg(pal["warn_accent"], pal["warn_soft"], pal), pal["warn_soft"]) >= 4.5
            assert _pb_mod._wcag_contrast_ratio(pal["cover_muted"], pal["cover_bg"]) >= 4.5, f"{tid} cover_muted/cover_bg < 4.5"
            for tk in ("primary", "accent", "text", "muted"):
                for bgk in ("bg", "surface", "accent_soft"):
                    cr = _pb_mod._wcag_contrast_ratio(pal[tk], pal[bgk])
                    assert cr >= 4.5, f"{tid} {tk}/{bgk} contrast ratio {cr:.2f} < 4.5"

        # Cobalt magazine narrowed title box validation + renderer geometry lock (670,000 EMU ceiling)
        c37_deck = {
            "theme": "dashi_cobalt_magazine",
            "meta": {"title": "测试钴蓝长标题溢出门禁", "doc_kind": "draft"},
            "slides": [{"layout": "overview_kpi", "title": "一" * 37, "kpis": [{"label": "指标", "value": "10", "note": "稳健"}], "bullets": ["进展：完成验收"]}],
        }
        v_c37 = _pb_mod.validate_deck(c37_deck)
        assert v_c37["ok"] is False, "37 CJK chars on dashi_cobalt narrow box must fail QA gate"
        cb_w, cb_pt, cb_h = _pb_mod._content_title_layout("一" * 37, _pb_mod.THEMES["dashi_cobalt_magazine"])
        assert _pb_mod._est_paras_height_emu([{"text": "一" * 37, "size_pt": cb_pt, "line_spacing": 1.18, "space_after_pt": 0}], cb_w) <= cb_h

        for th_id, skin_name in (
            ("dashi_research_light", "dashi_research"),
            ("dashi_atlas_dark", "dashi_atlas"),
            ("dashi_cobalt_magazine", "dashi_cobalt"),
        ):
            th_deck = {
                "theme": th_id,
                "meta": {"title": f"主题验证 {th_id}", "doc_kind": "final"},
                "slides": [
                    {"layout": "cover", "title": "2026 年度个人工作述职汇报", "subtitle": "业务成果 · 工程效能 · 下年规划", "citations": ["F-001"]},
                    {"layout": "overview_kpi", "title": "核心交付规模达成预期", "kpis": [{"label": "上线模块", "value": "18项", "note": "全量稳定"}], "bullets": ["进展：完成主流程重构 [F-001]"], "citations": ["F-001"]},
                    {"layout": "project_cards", "title": "重点专项拆解", "cards": [{"heading": "支付架构升级", "role_tag": "本人主导", "points": ["延迟：降至 42ms [F-001]"]}, {"heading": "自动化对账", "role_tag": "团队协作", "points": ["覆盖：日均 120 万笔 [F-001]"]}], "citations": ["F-001"]},
                    {"layout": "timeline_steps", "title": "季度推进路线", "steps": [{"phase": "Q1", "heading": "底座重构", "points": ["完成网关改造 [F-001]"]}, {"phase": "Q2", "heading": "灰度放量", "points": ["全量零故障 [F-001]"]}, {"phase": "Q3", "heading": "全域扩容", "points": ["吞吐翻倍 [F-001]"]}, {"phase": "Q4", "heading": "常态治理", "points": ["零故障收官 [F-001]"]}], "citations": ["F-001"]},
                    {"layout": "comparison_table", "title": "关键口径前后对比", "table": {"headers": ["指标项", "优化前", "优化后"], "rows": [["P99 延迟", "180ms", "42ms"], ["人工核对", "3h/日", "0"]]}, "citations": ["F-001"]},
                    {"layout": "data_chart", "title": "季度吞吐提升对比", "chart": {"title": "峰值 QPS", "unit": "万/s", "categories": ["Q1", "Q2", "Q3"], "values": [2.1, 3.8, 5.4], "series_name": "QPS"}, "bullets": ["同比提升：峰值承载力翻倍 [F-001]"], "citations": ["F-001"]},
                ],
            }
            assert _pb_mod.validate_deck(th_deck)["ok"] is True
            pb_bytes = _pb_mod.build_pptx_bytes(th_deck)
            with zipfile.ZipFile(io.BytesIO(pb_bytes), "r") as pz:
                assert pz.testzip() is None
            ph_html = _pb_mod.build_html_preview_bytes(th_deck).decode("utf-8")
            assert f'data-skin="{skin_name}"' in ph_html
            assert ".presenter .kicker {{ color: #93c5fd; }}" in ph_html or ".presenter .kicker { color: #93c5fd; }" in ph_html
            assert _pb_mod._wcag_contrast_ratio("93C5FD", "1E293B") >= 4.5
            assert "skinName === 'dashi_atlas'" in ph_html and "'] ' + rawK + ' _'" in ph_html
            assert "skinName === 'dashi_cobalt'" in ph_html and "'  ──  ' + rawK" in ph_html

        # Writer release pinning (--writer-release) prevents silent jump from v1 to v2
        pin_ws = tmp_path / "pin_writer_ws"
        pin_wr = run_py(WRITER_SCRIPT, ["prepare-workspace", "--output", str(pin_ws)])
        pin_out = json.loads(pin_wr.stdout)["actual_output_dir"]
        od_p = json.loads(run_py(WRITER_SCRIPT, ["record-outline", "--output", pin_out, "--stdin"], stdin_text="## 提纲\n- 模块上线\n").stdout)["outline_digest"]
        h_v1 = "# 交接 v1\n- 完成 1 项核心模块上线\n"
        h_v2 = "# 交接 v2\n- 完成 2 项核心模块上线\n"
        p_out1 = json.loads(run_py(WRITER_SCRIPT, ["prepare-audit", "--output", pin_out, "--stdin"], stdin_text=json.dumps({
            "doc_kind": "draft", "outline_digest": od_p, "body_markdown": "# 稿1\n- 完成1项", "checklist_markdown": "待确认", "ppt_handoff_markdown": h_v1,
        }, ensure_ascii=False)).stdout)
        deliv1 = json.loads(run_py(WRITER_SCRIPT, ["deliver", "--output", pin_out, "--stdin"], stdin_text=json.dumps({
            "doc_kind": "draft", "outline_digest": od_p, "bundle_digest": p_out1["bundle_digest"], "export_formats": ["docx"],
            "body_markdown": "# 稿1\n- 完成1项", "checklist_markdown": "待确认", "ppt_handoff_markdown": h_v1,
        }, ensure_ascii=False)).stdout)
        p_out2 = json.loads(run_py(WRITER_SCRIPT, ["prepare-audit", "--output", pin_out, "--stdin"], stdin_text=json.dumps({
            "doc_kind": "draft", "outline_digest": od_p, "body_markdown": "# 稿2\n- 完成2项", "checklist_markdown": "待确认", "ppt_handoff_markdown": h_v2,
        }, ensure_ascii=False)).stdout)
        deliv2 = json.loads(run_py(WRITER_SCRIPT, ["deliver", "--output", pin_out, "--stdin"], stdin_text=json.dumps({
            "doc_kind": "draft", "outline_digest": od_p, "bundle_digest": p_out2["bundle_digest"], "export_formats": ["docx"],
            "body_markdown": "# 稿2\n- 完成2项", "checklist_markdown": "待确认", "ppt_handoff_markdown": h_v2,
        }, ensure_ascii=False)).stdout)
        v1_handoff = str(Path(deliv1["release_dir"]) / "ppt_handoff.md")
        r_use_h = run_py(PPT_GUARD_SCRIPT, ["prepare-workspace", "--handoff", v1_handoff], expect_ok=False)
        assert "USE_WRITER_DIR_INSTEAD" in r_use_h.stderr and "--writer-release" in r_use_h.stderr
        pin_ppt_ws = tmp_path / "pin_ppt_ws"
        prep_pin = json.loads(run_py(PPT_GUARD_SCRIPT, [
            "prepare-workspace", "--writer-dir", pin_out, "--writer-release", v1_handoff, "--output", str(pin_ppt_ws),
        ]).stdout)
        assert prep_pin["writer_release_id"] == deliv1["release_id"]
        assert Path(prep_pin["handoff_path"]).resolve() == Path(v1_handoff).resolve()
        assert deliv1.get("doc_kind") == "draft" and deliv2.get("doc_kind") == "draft"
        assert deliv2["release_id"] != deliv1["release_id"]
        prep_pin_v1 = json.loads(run_py(PPT_GUARD_SCRIPT, [
            "prepare-workspace", "--writer-dir", pin_out, "--writer-release", "v1", "--output", str(tmp_path / "pin_ppt_ws_v1"),
        ]).stdout)
        assert prep_pin_v1["writer_release_id"] == deliv1["release_id"]
        prep_pin_zh = json.loads(run_py(PPT_GUARD_SCRIPT, [
            "prepare-workspace", "--writer-dir", pin_out, "--writer-release", "版本_v1", "--output", str(tmp_path / "pin_ppt_ws_zh"),
        ]).stdout)
        assert prep_pin_zh["writer_release_id"] == deliv1["release_id"]

    print("  PASS: All Part E v2 capabilities & wanglaosi-yearend-ppt tests passed.")


def part_f_template_engines() -> None:
    print("[Part F] Validating bundled Word & PPT template recognition and application...")
    import xml.etree.ElementTree as ET
    # 1. Shared ooxml_common.py byte-identical across self-contained skills + PPT_DIR SKILL.md links
    w_common = (WRITER_DIR / "scripts" / "ooxml_common.py").read_bytes()
    p_common = (PPT_DIR / "scripts" / "ooxml_common.py").read_bytes()
    assert w_common == p_common, "ooxml_common.py must stay identical between Writer and PPT skills"

    ppt_md = PPT_DIR / "SKILL.md"
    ppt_txt = ppt_md.read_text(encoding="utf-8")
    m = re.match(r"^---\n(.*?)\n---\n", ppt_txt, re.S)
    assert m, f"Missing YAML frontmatter in {ppt_md}"
    sname = re.search(r"^name:\s*(.+)$", m.group(1), re.M).group(1).strip().strip('"').strip("'")  # type: ignore[union-attr]
    assert sname == PPT_DIR.name
    assert (PPT_DIR / "agents" / "openai.yaml").exists()
    for link in re.findall(r"\]\((references/[^)]+|scripts/[^)]+)\)", ppt_txt):
        assert (PPT_DIR / link).exists(), f"Broken link '{link}' in {ppt_md}"

    with tempfile.TemporaryDirectory(prefix="wl_part_f_") as tmp:
        tmp_path = Path(tmp)
        tpl_dir = tmp_path / "templates"
        tpl_dir.mkdir()

        # 2. Synthetic Word (.docx) template with header, w:pBdr, and w:tbl
        docx_tpl = tpl_dir / "corp_report_template.docx"
        body_xml = (
            '<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="4" w:color="C00000"/></w:pBdr></w:pPr>'
            "<w:r><w:t>【年度主题标题】</w:t></w:r></w:p>"
            "<w:p><w:r><w:t>【正文核心摘要】</w:t></w:r></w:p>"
            "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>指标</w:t></w:r></w:p></w:tc>"
            "<w:tc><w:p><w:r><w:t>结果</w:t></w:r></w:p></w:tc></w:tr>"
            "<w:tr><w:tc><w:p><w:r><w:t>占位项</w:t></w:r></w:p></w:tc>"
            "<w:tc><w:p><w:r><w:t>0</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
        )
        make_docx_custom(docx_tpl, body_xml=body_xml, header="公司内部汇报模板")
        docx_tpl_sha = hashlib.sha256(docx_tpl.read_bytes()).hexdigest()

        # Read-only inspect-template
        ins_w = json.loads(run_py(WRITER_SCRIPT, ["inspect-template", "--template", str(docx_tpl)]).stdout)
        assert ins_w["template_sha256"] == docx_tpl_sha
        tbl_blocks = [st for st in ins_w["structure"] if st.get("kind") == "table"]
        assert len(ins_w["slots"]) >= 2 and len(tbl_blocks) == 1
        assert hashlib.sha256(docx_tpl.read_bytes()).hexdigest() == docx_tpl_sha
        title_slot = next(s["slot_id"] for s in ins_w["slots"] if "【年度主题标题】" in s["text"])
        body_slot = next(s["slot_id"] for s in ins_w["slots"] if "【正文核心摘要】" in s["text"])
        tbl_path = tbl_blocks[0]["tbl_path"]

        # Upstream Organizer workspace with kept [F-001] and excluded [F-002]
        src = tmp_path / "sources"
        src.mkdir()
        (src / "01_工作月报.md").write_text(
            "# 2026年工作月报\n- 交付核心订单系统180项。\n- 旧口径待删除指标99项。\n",
            encoding="utf-8",
        )
        org_ws = tmp_path / "org_ws"
        run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(src), "--output", str(org_ws), "--role", "产品经理", "--period", "2026"])
        org_mf = json.loads((org_ws / ".cache" / "manifest.json").read_text(encoding="utf-8"))
        wk_entry = next(f for f in org_mf["files"] if Path(f["path"]).name == "01_工作月报.md")
        facts_jsonl = "\n".join([
            json.dumps({
                "fact_id": "F-001", "topic": "交付", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026",
                "claim": "交付核心订单系统180项", "metric_detail": None,
                "sources": [{"source_type": "document", "file": wk_entry["path"], "loc": "Line 2", "quote": "交付核心订单系统180项", "content_hash": wk_entry["sha256"]}],
                "verify_state": "confirmed",
            }, ensure_ascii=False),
            json.dumps({
                "fact_id": "F-002", "topic": "旧口径", "subject": "本人", "fact_type": "metric", "status": "completed", "period": "2026",
                "claim": "旧口径指标99项", "metric_detail": None,
                "sources": [{"source_type": "document", "file": wk_entry["path"], "loc": "Line 3", "quote": "旧口径待删除指标99项", "content_hash": wk_entry["sha256"]}],
                "verify_state": "confirmed",
            }, ensure_ascii=False),
        ]) + "\n"
        run_py(FACT_SCRIPT, ["upsert", "--output", str(org_ws), "--stdin"], stdin_text=facts_jsonl)
        run_py(FACT_SCRIPT, ["apply-decision", "--output", str(org_ws), "--fact-id", "F-002", "--decision", "exclude", "--reason", "测试排除"])
        publish_via_review(org_ws)

        # Protected output dir check: template placed inside Writer release dir blocks delivery with OVERWRITE_FORBIDDEN
        bad_tpl_ws = tmp_path / "bad_tpl_ws"
        run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(org_ws), "--output", str(bad_tpl_ws)])
        colliding_tpl = bad_tpl_ws / "写作交付" / "colliding_tpl.docx"
        colliding_tpl.parent.mkdir(parents=True, exist_ok=True)
        colliding_tpl.write_bytes(docx_tpl.read_bytes())
        colliding_sha_before = hashlib.sha256(colliding_tpl.read_bytes()).hexdigest()
        run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(org_ws), "--docx-template", str(colliding_tpl), "--output", str(bad_tpl_ws)])
        od_bad = json.loads(run_py(WRITER_SCRIPT, ["record-outline", "--output", str(bad_tpl_ws), "--stdin"], stdin_text="## 提纲\n- 交付180项\n").stdout)["outline_digest"]
        bad_deliv_plan = {"expected_template_sha256": colliding_sha_before, "edits": [{"slot_id": title_slot, "value": "标题 [F-001]"}]}
        aud_coll = json.loads(run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(bad_tpl_ws), "--stdin"], stdin_text=json.dumps({
            "doc_kind": "draft", "outline_digest": od_bad,
            "body_markdown": "# 总结\n交付180项 [F-001]。\n", "checklist_markdown": "- [F-001]\n", "ppt_handoff_markdown": "# H\n- 180 [F-001]\n",
            "docx_template_plan": bad_deliv_plan,
        }, ensure_ascii=False)).stdout)
        r_prot_tpl = run_py(WRITER_SCRIPT, ["deliver", "--output", str(bad_tpl_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "draft", "outline_digest": od_bad, "bundle_digest": aud_coll["bundle_digest"],
            "body_markdown": "# 总结\n交付180项 [F-001]。\n", "checklist_markdown": "- [F-001]\n", "ppt_handoff_markdown": "# H\n- 180 [F-001]\n",
            "docx_template_plan": bad_deliv_plan,
        }, ensure_ascii=False))
        assert "OVERWRITE_FORBIDDEN" in r_prot_tpl.stderr
        assert hashlib.sha256(colliding_tpl.read_bytes()).hexdigest() == colliding_sha_before

        # Prepare Writer workspace bound to docx template
        wr_ws = tmp_path / "writer_ws"
        prep_w = json.loads(
            run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(org_ws), "--docx-template", str(docx_tpl), "--output", str(wr_ws)]).stdout
        )
        assert prep_w["docx_template"]["sha256"] == docx_tpl_sha
        assert (wr_ws / ".cache" / "docx_template_inspect.json").exists()
        od = json.loads(run_py(WRITER_SCRIPT, ["record-outline", "--output", str(wr_ws), "--stdin"], stdin_text="## 提纲\n- 交付核心订单系统180项\n").stdout)["outline_digest"]

        good_body = "# 2026年工作总结\n全年交付核心订单系统180项 [F-001]。\n"
        good_chk = "- [F-001] 180项，来源：01_工作月报.md\n"
        good_handoff = "# PPT Handoff\n## 第1页\n- 交付核心订单系统180项 [F-001]\n"
        good_docx_plan = {
            "expected_template_sha256": docx_tpl_sha,
            "edits": [
                {"slot_id": title_slot, "value": "2026年度工作总结 [F-001]"},
                {"slot_id": body_slot, "value": "全年高质量交付核心订单系统180项 [F-001]。"},
            ],
            "table_updates": [
                {"tbl_path": tbl_path, "template_row_idx": 1, "keep_header_rows": 1, "rows": [["核心交付 [F-001]", "180项"]]},
            ],
        }

        # Guard: final rejects 【待补 in docx_template_plan
        bad_ph_plan = {
            "expected_template_sha256": docx_tpl_sha,
            "edits": [{"slot_id": title_slot, "value": "【待补：标题】[F-001]"}],
        }
        r_ph = run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od,
            "body_markdown": good_body, "checklist_markdown": good_chk, "ppt_handoff_markdown": good_handoff,
            "docx_template_plan": bad_ph_plan,
        }, ensure_ascii=False))
        assert "UNRESOLVED_PLACEHOLDER_IN_FINAL" in r_ph.stderr

        # Guard: excluded [F-002] inside docx_template_plan fails
        bad_excl_plan = {
            "expected_template_sha256": docx_tpl_sha,
            "edits": [{"slot_id": title_slot, "value": "错误引用 [F-002]"}],
        }
        r_excl = run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od,
            "body_markdown": good_body, "checklist_markdown": good_chk, "ppt_handoff_markdown": good_handoff,
            "docx_template_plan": bad_excl_plan,
        }, ensure_ascii=False))
        assert "EXCLUDED_FACT_CITED" in r_excl.stderr

        # Draft deliver first (tests PPT draft block before final)
        aud_draft = json.loads(run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_ws), "--stdin"], stdin_text=json.dumps({
            "doc_kind": "draft", "outline_digest": od,
            "body_markdown": good_body, "checklist_markdown": good_chk, "ppt_handoff_markdown": good_handoff,
            "docx_template_plan": good_docx_plan,
        }, ensure_ascii=False)).stdout)
        run_py(WRITER_SCRIPT, ["deliver", "--output", str(wr_ws), "--stdin"], stdin_text=json.dumps({
            "doc_kind": "draft", "outline_digest": od, "bundle_digest": aud_draft["bundle_digest"],
            "body_markdown": good_body, "checklist_markdown": good_chk, "ppt_handoff_markdown": good_handoff,
            "docx_template_plan": good_docx_plan,
        }, ensure_ascii=False))

        # Final prepare-audit -> mutated docx_template_plan triggers BUNDLE_DRIFTED -> clean final deliver
        aud_final = json.loads(run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_ws), "--stdin"], stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od,
            "body_markdown": good_body, "checklist_markdown": good_chk, "ppt_handoff_markdown": good_handoff,
            "docx_template_plan": good_docx_plan,
        }, ensure_ascii=False)).stdout)
        mutated_plan = json.loads(json.dumps(good_docx_plan, ensure_ascii=False))
        mutated_plan["edits"][0]["value"] = "篡改标题 [F-001]"
        r_drift = run_py(WRITER_SCRIPT, ["deliver", "--output", str(wr_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od, "bundle_digest": aud_final["bundle_digest"],
            "body_markdown": good_body, "checklist_markdown": good_chk, "ppt_handoff_markdown": good_handoff,
            "docx_template_plan": mutated_plan,
        }, ensure_ascii=False))
        assert "BUNDLE_DRIFTED" in r_drift.stderr

        deliv_final = json.loads(run_py(WRITER_SCRIPT, ["deliver", "--output", str(wr_ws), "--stdin"], stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od, "bundle_digest": aud_final["bundle_digest"],
            "body_markdown": good_body, "checklist_markdown": good_chk, "ppt_handoff_markdown": good_handoff,
            "docx_template_plan": good_docx_plan,
        }, ensure_ascii=False)).stdout)
        assert deliv_final["version"] == "版本_v2"
        v2_dir = wr_ws / "写作交付" / "版本_v2"
        out_docx = v2_dir / "年终总结_终稿.docx"
        assert out_docx.exists() and (v2_dir / "docx_template_plan.json").exists()
        with zipfile.ZipFile(out_docx, "r") as zf:
            doc_xml = zf.read("word/document.xml").decode("utf-8")
            assert "2026年度工作总结" in doc_xml
            assert "180项" in doc_xml
            assert "w:pBdr" in doc_xml
            assert "word/header1.xml" in zf.namelist()
        assert hashlib.sha256(docx_tpl.read_bytes()).hexdigest() == docx_tpl_sha

        # 3. Synthetic PPT (.pptx) template with [Content_Types].xml, 2 slides, and notesSlide
        pptx_tpl = tpl_dir / "corp_deck_template.pptx"
        with zipfile.ZipFile(pptx_tpl, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr(
                "[Content_Types].xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
                '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
                '<Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
                '<Override PartName="/ppt/notesSlides/notesSlide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>'
                "</Types>",
            )
            zf.writestr(
                "ppt/presentation.xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                '<p:sldIdLst><p:sldId id="256" r:id="rId1"/><p:sldId id="257" r:id="rId2"/></p:sldIdLst>'
                "</p:presentation>",
            )
            zf.writestr(
                "ppt/_rels/presentation.xml.rels",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>'
                '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>'
                "</Relationships>",
            )
            for s_idx, ph_text in ((1, "【PPT封面主标题】"), (2, "【内容页核心指标】")):
                zf.writestr(
                    f"ppt/slides/slide{s_idx}.xml",
                    '<?xml version="1.0" encoding="UTF-8"?>'
                    '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
                    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                    f"<p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>{ph_text}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld>"
                    "</p:sld>",
                )
            zf.writestr(
                "ppt/slides/_rels/slide2.xml.rels",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide2.xml"/>'
                "</Relationships>",
            )
            zf.writestr(
                "ppt/notesSlides/notesSlide2.xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<p:notes xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
                'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                "<p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>原备注文本</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld>"
                "</p:notes>",
            )
        pptx_tpl_sha = hashlib.sha256(pptx_tpl.read_bytes()).hexdigest()

        # Read-only inspect-template
        ins_p = json.loads(run_py(PPT_GUARD_SCRIPT, ["inspect-template", "--template", str(pptx_tpl)]).stdout)
        assert ins_p["template_sha256"] == pptx_tpl_sha and len(ins_p["slides"]) == 2
        assert hashlib.sha256(pptx_tpl.read_bytes()).hexdigest() == pptx_tpl_sha
        s1_slot = ins_p["slides"][0]["slots"][0]["slot_id"]
        s2_slot = ins_p["slides"][1]["slots"][0]["slot_id"]

        # Draft Writer release blocks final PPT template build
        wr_draft_ws = tmp_path / "wr_draft_only"
        run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(org_ws), "--output", str(wr_draft_ws)])
        od_d = json.loads(run_py(WRITER_SCRIPT, ["record-outline", "--output", str(wr_draft_ws), "--stdin"], stdin_text="## 提纲\n- 交付180项\n").stdout)["outline_digest"]
        deliver_writer_bundle(wr_draft_ws, "draft", od_d, good_body, good_chk, good_handoff)
        ppt_ws = tmp_path / "ppt_ws"
        run_py(PPT_GUARD_SCRIPT, ["prepare-workspace", "--writer-dir", str(wr_draft_ws), "--template", str(pptx_tpl), "--output", str(ppt_ws)])
        assert (ppt_ws / ".cache" / "pptx_template_inspect.json").exists()
        good_ppt_payload = {
            "meta": {"title": "2026年终述职汇报", "doc_kind": "final"},
            "template_plan": {
                "expected_template_sha256": pptx_tpl_sha,
                "slides": [
                    {"source_slide": 1, "edits": {s1_slot: "2026年终述职汇报"}, "citations": ["[F-001]"]},
                    {"source_slide": 2, "edits": {s2_slot: "核心订单系统交付180项 [F-001]"}, "notes": "口播补充：180项全量上线 [F-001]"},
                ],
            },
        }
        r_draft_blk = run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps(good_ppt_payload, ensure_ascii=False))
        assert "FINAL_PPT_FROM_DRAFT_FORBIDDEN" in r_draft_blk.stderr

        # Bind to final Writer release + verify all template QA gates
        run_py(PPT_GUARD_SCRIPT, ["prepare-workspace", "--writer-dir", str(wr_ws), "--template", str(pptx_tpl), "--output", str(ppt_ws)])

        zero_cite_payload = {
            "meta": {"title": "零引用拦截", "doc_kind": "final"},
            "template_plan": {
                "expected_template_sha256": pptx_tpl_sha,
                "slides": [{"source_slide": 1, "edits": {s1_slot: "2026汇报"}}],
            },
        }
        assert "ZERO_CITATIONS_IN_PPT" in run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps(zero_cite_payload, ensure_ascii=False)).stderr

        excl_cite_payload = {
            "meta": {"title": "排除引用拦截", "doc_kind": "final"},
            "template_plan": {
                "expected_template_sha256": pptx_tpl_sha,
                "slides": [{"source_slide": 1, "edits": {s1_slot: "旧口径99项 [F-002]"}}],
            },
        }
        assert "EXCLUDED_FACT_CITED" in run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps(excl_cite_payload, ensure_ascii=False)).stderr

        uncited_slide_payload = {
            "meta": {"title": "页级漏标拦截", "doc_kind": "final"},
            "template_plan": {
                "expected_template_sha256": pptx_tpl_sha,
                "slides": [
                    {"source_slide": 1, "edits": {s1_slot: "2026年终述职"}, "citations": ["[F-001]"]},
                    {"source_slide": 2, "edits": {s2_slot: "交付180项无引用"}},
                ],
            },
        }
        assert "UNCITED_SLIDE_IN_PPT" in run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps(uncited_slide_payload, ensure_ascii=False)).stderr

        ph_ppt_payload = {
            "meta": {"title": "待补拦截", "doc_kind": "final"},
            "template_plan": {
                "expected_template_sha256": pptx_tpl_sha,
                "slides": [{"source_slide": 1, "edits": {s1_slot: "【待补：主标题】"}, "citations": ["[F-001]"]}],
            },
        }
        assert "UNRESOLVED_PLACEHOLDER_IN_FINAL" in run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps(ph_ppt_payload, ensure_ascii=False)).stderr

        # Valid template PPT build (also verifies plan.notes written into native notesSlide XML!)
        res_ppt = json.loads(run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_ws), "--stdin"], stdin_text=json.dumps(good_ppt_payload, ensure_ascii=False)).stdout)
        assert res_ppt["version"] == "版本_v1"
        pv1 = ppt_ws / "PPT交付" / "版本_v1"
        out_pptx = pv1 / "年终述职汇报.pptx"
        assert out_pptx.exists() and (pv1 / "template_plan.json").exists() and (pv1 / "述职演示_演讲者预览.html").exists()
        with zipfile.ZipFile(out_pptx, "r") as zf:
            assert "核心订单系统交付180项" in zf.read("ppt/slides/slide2.xml").decode("utf-8")
            nroot_xml = ET.fromstring(zf.read("ppt/notesSlides/notesSlide2.xml"))
            assert any(
                (el.text or "").find("口播补充：180项全量上线") != -1
                for el in nroot_xml.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}t")
            ), "notesSlide text must live inside DrawingML <a:t>!"
        assert hashlib.sha256(pptx_tpl.read_bytes()).hexdigest() == pptx_tpl_sha

        # 4. Codex-audit security & anti-bypass regression suite:
        # 4a. Engine direct CLIs refuse overwriting existing files/symlinks/hardlinks; guard inspect-template has no --out-json
        docx_eng_cli = WRITER_DIR / "scripts" / "docx_template_engine.py"
        pptx_eng_cli = PPT_DIR / "scripts" / "ppt_template_engine.py"
        existing_out = tmp_path / "already_exists.json"
        existing_out.write_text("do_not_clobber", encoding="utf-8")
        run_py(docx_eng_cli, ["inspect", "--template", str(docx_tpl), "--out-json", str(existing_out)], expect_ok=False)
        assert existing_out.read_text(encoding="utf-8") == "do_not_clobber"
        sym_out = tmp_path / "sym_target.json"
        sym_out.symlink_to(existing_out)
        run_py(pptx_eng_cli, ["inspect", "--template", str(pptx_tpl), "--out-json", str(sym_out)], expect_ok=False)
        assert existing_out.read_text(encoding="utf-8") == "do_not_clobber"
        hl_tpl = tmp_path / "hardlink_tpl.docx"
        try:
            os.link(docx_tpl, hl_tpl)
            plan_f = tmp_path / "min_plan.json"
            plan_f.write_text(json.dumps({"edits": []}), encoding="utf-8")
            run_py(docx_eng_cli, ["apply", "--template", str(docx_tpl), "--plan", str(plan_f), "--output", str(hl_tpl)], expect_ok=False)
            assert hashlib.sha256(docx_tpl.read_bytes()).hexdigest() == docx_tpl_sha
        except OSError:
            pass
        r_no_oj = run_py(WRITER_SCRIPT, ["inspect-template", "--template", str(docx_tpl), "--out-json", str(existing_out)], expect_ok=False)
        assert "unrecognized arguments" in r_no_oj.stderr

        # 4b. Writer: export_formats without docx blocked; zero-cite docx_template_plan blocked; toc_text_replacements key-order swap triggers BUNDLE_DRIFTED
        r_nodocx = run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od, "export_formats": ["html"],
            "body_markdown": good_body, "checklist_markdown": good_chk, "ppt_handoff_markdown": good_handoff,
            "docx_template_plan": good_docx_plan,
        }, ensure_ascii=False))
        assert "export_formats" in r_nodocx.stderr
        r_zdoc = run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od,
            "body_markdown": good_body, "checklist_markdown": good_chk, "ppt_handoff_markdown": good_handoff,
            "docx_template_plan": {"expected_template_sha256": docx_tpl_sha, "edits": [{"slot_id": title_slot, "value": "无引用标题"}]},
        }, ensure_ascii=False))
        assert "ZERO_CITATIONS_IN_DOCX_TEMPLATE" in r_zdoc.stderr

        toc_plan_a = dict(good_docx_plan, toc_text_replacements={"A": "B", "AB": "X"})
        toc_plan_b = dict(good_docx_plan, toc_text_replacements={"AB": "X", "A": "B"})
        aud_toc = json.loads(run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_ws), "--stdin"], stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od,
            "body_markdown": good_body, "checklist_markdown": good_chk, "ppt_handoff_markdown": good_handoff,
            "docx_template_plan": toc_plan_a,
        }, ensure_ascii=False)).stdout)
        r_toc_drift = run_py(WRITER_SCRIPT, ["deliver", "--output", str(wr_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od, "bundle_digest": aud_toc["bundle_digest"],
            "body_markdown": good_body, "checklist_markdown": good_chk, "ppt_handoff_markdown": good_handoff,
            "docx_template_plan": toc_plan_b,
        }, ensure_ascii=False))
        assert "BUNDLE_DRIFTED" in r_toc_drift.stderr

        # 4c. Unedited Word/PPT template content carrying 【待补 or excluded [F-002] MUST be blocked!
        dirty_docx_tpl = tpl_dir / "dirty_template.docx"
        make_docx_custom(dirty_docx_tpl, body_xml="<w:p><w:r><w:t>【标题】</w:t></w:r></w:p><w:p><w:r><w:t>未编辑残留【待补：字段】[F-002]</w:t></w:r></w:p>")
        wr_dirty = tmp_path / "wr_dirty"
        run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(org_ws), "--docx-template", str(dirty_docx_tpl), "--output", str(wr_dirty)])
        ins_dirty = json.loads((wr_dirty / ".cache" / "docx_template_inspect.json").read_text(encoding="utf-8"))
        od_dirty = json.loads(run_py(WRITER_SCRIPT, ["record-outline", "--output", str(wr_dirty), "--stdin"], stdin_text="## 提纲\n- 交付\n").stdout)["outline_digest"]
        r_dirty_doc = run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_dirty), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od_dirty,
            "body_markdown": good_body, "checklist_markdown": good_chk, "ppt_handoff_markdown": good_handoff,
            "docx_template_plan": {"edits": [{"slot_id": ins_dirty["slots"][0]["slot_id"], "value": "正常 [F-001]"}]},
        }, ensure_ascii=False))
        assert "UNRESOLVED_PLACEHOLDER_IN_FINAL" in r_dirty_doc.stderr

        # 4d. PPT top-level `edits` catches UNCITED_SLIDE_IN_PPT, and pure-prose slide with slot S01_001 is NOT falsely flagged!
        r_top_unc = run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "meta": {"title": "顶层edits页级检测", "doc_kind": "final"},
            "template_plan": {"expected_template_sha256": pptx_tpl_sha, "edits": {s1_slot: "2026年工作总结 [F-001]", s2_slot: "交付180项漏标"}},
        }, ensure_ascii=False))
        assert "UNCITED_SLIDE_IN_PPT" in r_top_unc.stderr
        pure_prose_res = json.loads(run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_ws), "--stdin"], stdin_text=json.dumps({
            "meta": {"title": "纯文案页允许", "doc_kind": "final"},
            "template_plan": {
                "expected_template_sha256": pptx_tpl_sha,
                "slides": [
                    {"source_slide": 1, "edits": {s1_slot: "纯文字封面临时页"}},
                    {"source_slide": 2, "edits": {s2_slot: "交付180项 [F-001]"}},
                ],
            },
        }, ensure_ascii=False)).stdout)
        assert pure_prose_res["version"] == "版本_v2"

        # 4e. PPT --handoff inside a managed Writer workspace MUST fail USE_WRITER_DIR_INSTEAD AND legacy standalone state rejected
        wr_handoff_path = wr_ws / "写作交付" / "版本_v2" / "ppt_handoff.md"
        r_ho_bypass = run_py(PPT_GUARD_SCRIPT, ["prepare-workspace", "--handoff", str(wr_handoff_path), "--output", str(tmp_path / "ppt_bypass")], expect_ok=False)
        assert "USE_WRITER_DIR_INSTEAD" in r_ho_bypass.stderr
        legacy_sa_ws = tmp_path / "legacy_sa_ppt"
        ext_ho_dir = tmp_path / "ext_ho_dir"
        ext_ho_dir.mkdir()
        sa_ext_ho = ext_ho_dir / "ext_ho.md"
        sa_ext_ho.write_text("# Ext Handoff\n", encoding="utf-8")
        run_py(PPT_GUARD_SCRIPT, ["prepare-workspace", "--handoff", str(sa_ext_ho), "--output", str(legacy_sa_ws)])
        legacy_st_p = legacy_sa_ws / ".cache" / "ppt_state.json"
        legacy_st_obj = json.loads(legacy_st_p.read_text(encoding="utf-8"))
        legacy_st_obj["handoff_path"] = str(wr_handoff_path)
        legacy_st_obj["handoff_sha256"] = hashlib.sha256(wr_handoff_path.read_bytes()).hexdigest()
        legacy_st_p.write_text(json.dumps(legacy_st_obj, ensure_ascii=False, indent=2), encoding="utf-8")
        r_leg_rev = run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(legacy_sa_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "theme": "workplace_clean", "meta": {"title": "旧独立绑定绕过拦截", "doc_kind": "final"},
            "slides": [{"layout": "cover", "title": "2026年汇报"}],
        }, ensure_ascii=False))
        assert "UPSTREAM_WRITER_REVOKED" in r_leg_rev.stderr

        # 4g. Round-2 Codex checks: non-scalar dict value, footnotes/delText, broken [Content_Types].xml, strip_notes, split-run chart, user-edited cache protection
        r_dict_val = run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od,
            "body_markdown": good_body, "checklist_markdown": good_chk, "ppt_handoff_markdown": good_handoff,
            "docx_template_plan": {"expected_template_sha256": docx_tpl_sha, "edits": [{"slot_id": title_slot, "value": {"b": 1, "a": 2}}]},
        }, ensure_ascii=False))
        assert "INVALID_PAYLOAD" in r_dict_val.stderr

        # Word footnotes【待补】and deleted tracked change <w:delText>[F-001]</w:delText>
        fn_tpl = tpl_dir / "fn_del_template.docx"
        make_docx_custom(
            fn_tpl,
            body_xml='<w:p><w:r><w:t>【标题】</w:t></w:r><w:del><w:r><w:delText>[F-001]</w:delText></w:r></w:del></w:p>',
        )
        with zipfile.ZipFile(fn_tpl, "a") as zfa:
            zfa.writestr(
                "word/footnotes.xml",
                '<?xml version="1.0" encoding="UTF-8"?><w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                '<w:footnote w:id="1"><w:p><w:r><w:t>脚注残留【待补：来源】</w:t></w:r></w:p></w:footnote></w:footnotes>',
            )
        wr_fn = tmp_path / "wr_fn"
        run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(org_ws), "--docx-template", str(fn_tpl), "--output", str(wr_fn)])
        ins_fn = json.loads((wr_fn / ".cache" / "docx_template_inspect.json").read_text(encoding="utf-8"))
        od_fn = json.loads(run_py(WRITER_SCRIPT, ["record-outline", "--output", str(wr_fn), "--stdin"], stdin_text="## 提纲\n- 交付\n").stdout)["outline_digest"]
        r_fn_ph = run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_fn), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od_fn,
            "body_markdown": good_body, "checklist_markdown": good_chk, "ppt_handoff_markdown": good_handoff,
            "docx_template_plan": {"edits": [{"slot_id": ins_fn["slots"][0]["slot_id"], "value": "正常 [F-001]"}]},
        }, ensure_ascii=False))
        assert "UNRESOLVED_PLACEHOLDER_IN_FINAL" in r_fn_ph.stderr
        r_del_only = run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_fn), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "draft", "outline_digest": od_fn,
            "body_markdown": good_body, "checklist_markdown": good_chk, "ppt_handoff_markdown": good_handoff,
            "docx_template_plan": {"edits": [{"slot_id": ins_fn["slots"][0]["slot_id"], "value": "仅有修订删除引用"}]},
        }, ensure_ascii=False))
        assert "ZERO_CITATIONS_IN_DOCX_TEMPLATE" in r_del_only.stderr

        # Corrupted or schema-invalid [Content_Types].xml fails early at inspect-template
        bad_ct_doc = tpl_dir / "bad_ct.docx"
        make_docx_custom(bad_ct_doc, body_xml="<w:p><w:r><w:t>x</w:t></w:r></w:p>")
        with zipfile.ZipFile(bad_ct_doc, "r") as zin:
            items_copy = [(it.filename, zin.read(it.filename)) for it in zin.infolist() if it.filename != "[Content_Types].xml"]
        with zipfile.ZipFile(bad_ct_doc, "w") as zout:
            for fn_i, data_i in items_copy:
                zout.writestr(fn_i, data_i)
            zout.writestr("[Content_Types].xml", "<Types><broken")
        r_bct = run_py(WRITER_SCRIPT, ["inspect-template", "--template", str(bad_ct_doc)], expect_ok=False)
        assert "DOCX_TEMPLATE_ERROR" in r_bct.stderr
        other_ct_doc = tpl_dir / "other_ct.docx"
        make_docx_custom(other_ct_doc, body_xml="<w:p><w:r><w:t>x</w:t></w:r></w:p>")
        with zipfile.ZipFile(other_ct_doc, "r") as zin:
            items_copy2 = [(it.filename, zin.read(it.filename)) for it in zin.infolist() if it.filename != "[Content_Types].xml"]
        with zipfile.ZipFile(other_ct_doc, "w") as zout:
            for fn_i, data_i in items_copy2:
                zout.writestr(fn_i, data_i)
            zout.writestr("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8"?><Other/>')
        assert "DOCX_TEMPLATE_ERROR" in run_py(WRITER_SCRIPT, ["inspect-template", "--template", str(other_ct_doc)], expect_ok=False).stderr

        # Round-3 Codex assertions: dict rows/runs rejected; w:trPr/w:del & nested w:del/w:p skipped; prepare-workspace audit rollback; ct:Types + notesSlide local xmlns shadow
        r_dict_row = run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od,
            "body_markdown": good_body, "checklist_markdown": good_chk, "ppt_handoff_markdown": good_handoff,
            "docx_template_plan": {
                "expected_template_sha256": docx_tpl_sha,
                "table_updates": [{"tbl_path": tbl_path, "rows": [{"b": "收入", "a": "成本"}]}],
            },
        }, ensure_ascii=False))
        assert "INVALID_PAYLOAD" in r_dict_row.stderr
        r_dict_runs = run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od,
            "body_markdown": good_body, "checklist_markdown": good_chk, "ppt_handoff_markdown": good_handoff,
            "docx_template_plan": {
                "expected_template_sha256": docx_tpl_sha,
                "append_before_body_index": {"anchor_body_index": 0, "items": [{"clone_body_index": 0, "runs": {"a": "1"}}]},
            },
        }, ensure_ascii=False))
        assert "INVALID_PAYLOAD" in r_dict_runs.stderr

        # Word deleted table row (w:trPr/w:del) & nested <w:del><w:p> MUST NOT satisfy citation checks!
        del_row_tpl = tpl_dir / "del_row_tpl.docx"
        make_docx_custom(
            del_row_tpl,
            body_xml=(
                "<w:p><w:r><w:t>【标题】</w:t></w:r></w:p>"
                "<w:del><w:p><w:r><w:t>被删除段落 [F-001]</w:t></w:r></w:p></w:del>"
                "<w:tbl><w:tr><w:trPr><w:del/></w:trPr><w:tc><w:p><w:r><w:t>被删行 [F-001]</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
            ),
        )
        wr_delrow = tmp_path / "wr_delrow"
        run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(org_ws), "--docx-template", str(del_row_tpl), "--output", str(wr_delrow)])
        ins_dr = json.loads((wr_delrow / ".cache" / "docx_template_inspect.json").read_text(encoding="utf-8"))
        od_dr = json.loads(run_py(WRITER_SCRIPT, ["record-outline", "--output", str(wr_delrow), "--stdin"], stdin_text="## 提纲\n- 交付\n").stdout)["outline_digest"]
        r_dr_zero = run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_delrow), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "draft", "outline_digest": od_dr,
            "body_markdown": good_body, "checklist_markdown": good_chk, "ppt_handoff_markdown": good_handoff,
            "docx_template_plan": {"edits": [{"slot_id": ins_dr["slots"][0]["slot_id"], "value": "无有效引用标题"}]},
        }, ensure_ascii=False))
        assert "ZERO_CITATIONS_IN_DOCX_TEMPLATE" in r_dr_zero.stderr

        # Writer prepare-workspace failure on modified audit leaves BOTH old writer_state.json AND old inspect cache intact!
        json.loads(run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_delrow), "--stdin"], stdin_text=json.dumps({
            "doc_kind": "draft", "outline_digest": od_dr,
            "body_markdown": good_body, "checklist_markdown": good_chk, "ppt_handoff_markdown": good_handoff,
            "docx_template_plan": {"edits": [{"slot_id": ins_dr["slots"][0]["slot_id"], "value": "正常草稿 [F-001]"}]},
        }, ensure_ascii=False)).stdout)
        pre_fail_state = (wr_delrow / ".cache" / "writer_state.json").read_text(encoding="utf-8")
        pre_fail_insp = (wr_delrow / ".cache" / "docx_template_inspect.json").read_text(encoding="utf-8")
        (wr_delrow / ".cache" / "writer_audit_snapshot.json").write_text("{user_modified_audit", encoding="utf-8")
        r_prep_fail = run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(org_ws), "--docx-template", str(docx_tpl), "--output", str(wr_delrow)], expect_ok=False)
        assert "OVERWRITE_FORBIDDEN" in r_prep_fail.stderr
        assert (wr_delrow / ".cache" / "writer_state.json").read_text(encoding="utf-8") == pre_fail_state
        assert (wr_delrow / ".cache" / "docx_template_inspect.json").read_text(encoding="utf-8") == pre_fail_insp

        # Prefixed <ct:Types> + local xmlns:a rebound to PresentationML on <p:sp> still emits <ct:Override> and DrawingML <a:t>!
        prefixed_ppt_tpl = tpl_dir / "prefixed_notes_shadow.pptx"
        with zipfile.ZipFile(prefixed_ppt_tpl, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr(
                "[Content_Types].xml",
                '<?xml version="1.0" encoding="UTF-8"?><ct:Types xmlns:ct="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<ct:Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.presentationml.relationships+xml"/>'
                '<ct:Default Extension="xml" ContentType="application/xml"/>'
                '<ct:Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
                '<ct:Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
                '<ct:Override PartName="/ppt/notesSlides/notesSlide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/></ct:Types>',
            )
            zf.writestr("ppt/presentation.xml", '<?xml version="1.0" encoding="UTF-8"?><p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>')
            zf.writestr("ppt/_rels/presentation.xml.rels", '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>')
            zf.writestr("ppt/slides/slide1.xml", '<?xml version="1.0" encoding="UTF-8"?><p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>前缀与局部作用域页 [F-001]</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>')
            zf.writestr("ppt/slides/_rels/slide1.xml.rels", '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/></Relationships>')
            zf.writestr(
                "ppt/notesSlides/notesSlide1.xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<p:notes xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                '<p:cSld><p:spTree><p:sp xmlns:a="http://schemas.openxmlformats.org/presentationml/2006/main">'
                '<p:txBody xmlns:dml="http://schemas.openxmlformats.org/drawingml/2006/main">'
                '<dml:p xmlns:x="urn:test:ext"><dml:pPr><x:tag/></dml:pPr><dml:r><dml:rPr><x:rtag/></dml:rPr><dml:t>旧备注</dml:t></dml:r></dml:p>'
                '</p:txBody></p:sp></p:spTree></p:cSld></p:notes>',
            )
        ppt_pref_ws = tmp_path / "ppt_pref_ws"
        run_py(PPT_GUARD_SCRIPT, ["prepare-workspace", "--writer-dir", str(wr_ws), "--template", str(prefixed_ppt_tpl), "--output", str(ppt_pref_ws)])
        res_pref = json.loads(run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_pref_ws), "--stdin"], stdin_text=json.dumps({
            "meta": {"title": "前缀清单与局部作用域", "doc_kind": "final"},
            "template_plan": {"slides": [{"source_slide": 1, "notes": "局部作用域备注 [F-001]"}]},
        }, ensure_ascii=False)).stdout)
        with zipfile.ZipFile(res_pref["files"]["年终述职汇报.pptx"], "r") as zfp:
            ct_xml = ET.fromstring(zfp.read("[Content_Types].xml"))
            assert any(
                ov.attrib.get("PartName") == "/ppt/slides/slide1.xml"
                for ov in ct_xml.iter("{http://schemas.openxmlformats.org/package/2006/content-types}Override")
            ), "Prefixed <ct:Override> must keep Content-Types namespace!"
            n_xml = ET.fromstring(zfp.read("ppt/notesSlides/notesSlide1.xml"))
            assert any(
                el.text == "局部作用域备注 [F-001]"
                for el in n_xml.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}t")
            ), "Local shadowed xmlns must still write DrawingML <t>!"
            assert not any(
                el.text == "局部作用域备注 [F-001]"
                for el in n_xml.iter("{http://schemas.openxmlformats.org/presentationml/2006/main}t")
            )
            assert any(True for _ in n_xml.iter("{urn:test:ext}tag"))

        # Un-namespaced <Default/> inside <ct:Types> MUST fail early; standalone docx_template_engine rejects dict delete_body_indices
        unns_ct_ppt = tpl_dir / "unns_ct.pptx"
        with zipfile.ZipFile(prefixed_ppt_tpl, "r") as zpin:
            cp_items = [(it.filename, zpin.read(it.filename)) for it in zpin.infolist() if it.filename != "[Content_Types].xml"]
        with zipfile.ZipFile(unns_ct_ppt, "w") as zpout:
            for fn_p, d_p in cp_items:
                zpout.writestr(fn_p, d_p)
            zpout.writestr(
                "[Content_Types].xml",
                '<?xml version="1.0" encoding="UTF-8"?><ct:Types xmlns:ct="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></ct:Types>',
            )
        assert "PPTX_TEMPLATE_ERROR" in run_py(PPT_GUARD_SCRIPT, ["inspect-template", "--template", str(unns_ct_ppt)], expect_ok=False).stderr
        for bad_del in ({"0": False}, [0.9], ["0"], [-1]):
            del_bad_plan = tmp_path / "del_bad_plan.json"
            del_bad_plan.write_text(json.dumps({"delete_body_indices": bad_del}), encoding="utf-8")
            run_py(docx_eng_cli, ["apply", "--template", str(docx_tpl), "--plan", str(del_bad_plan), "--output", str(tmp_path / "bad_del_out.docx")], expect_ok=False)
            assert "INVALID_PAYLOAD" in run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps({
                "doc_kind": "final", "outline_digest": od,
                "body_markdown": good_body, "checklist_markdown": good_chk, "ppt_handoff_markdown": good_handoff,
                "docx_template_plan": {"expected_template_sha256": docx_tpl_sha, "delete_body_indices": bad_del},
            }, ensure_ascii=False)).stderr

        # Malformed toc_text_replacements, excess table_updates columns, and excess append runs must fail strictly
        docx_ins_data = json.loads((wr_ws / ".cache" / "docx_template_inspect.json").read_text(encoding="utf-8"))
        first_tbl_path = next(st["tbl_path"] for st in docx_ins_data["structure"] if st.get("kind") == "table")
        first_body_para_idx = next(st["body_index"] for st in docx_ins_data["structure"] if st.get("kind") == "paragraph")
        bad_struct_plans = [
            {"toc_text_replacements": 123},
            {"toc_text_replacements": None},
            {"toc_text_replacements": [[1]]},
            {"toc_text_replacements": [["", "x"]]},
            {"edits": None},
            {"table_updates": None},
            {"append_before_body_index": None},
            {"delete_body_indices": None},
            {"append_before_body_index": {"anchor_body_index": first_body_para_idx, "items": [{"clone_body_index": first_body_para_idx, "runs": ["ok"] + ["pad"] * 10 + [{"bad": 1}]}]}},
            {"table_updates": [{"tbl_path": first_tbl_path, "rows": None}]},
            {"table_updates": [{"tbl_path": first_tbl_path, "rows": [["c1", "c2"] + ["pad"] * 10 + [{"bad": 1}]]}]},
        ]
        for bp_i, bp_obj in enumerate(bad_struct_plans):
            bp_file = tmp_path / f"bad_struct_{bp_i}.json"
            bp_file.write_text(json.dumps(bp_obj), encoding="utf-8")
            run_py(docx_eng_cli, ["apply", "--template", str(docx_tpl), "--plan", str(bp_file), "--output", str(tmp_path / f"bad_struct_out_{bp_i}.docx")], expect_ok=False)
            bp_full = dict(bp_obj, expected_template_sha256=docx_tpl_sha)
            assert "INVALID_PAYLOAD" in run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps({
                "doc_kind": "final", "outline_digest": od,
                "body_markdown": good_body, "checklist_markdown": good_chk, "ppt_handoff_markdown": good_handoff,
                "docx_template_plan": bp_full,
            }, ensure_ascii=False)).stderr

        # Ensure [[0, "replacement"]] is not silently dropped inside TOC fields
        zero_toc_docx = tmp_path / "zero_toc_src.docx"
        zero_toc_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'
            '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:t>0</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
            '</w:body></w:document>'
        ).encode("utf-8")
        with zipfile.ZipFile(docx_tpl, "r") as zin, zipfile.ZipFile(zero_toc_docx, "w") as zout:
            for nm in zin.namelist():
                zout.writestr(nm, zero_toc_xml if nm == "word/document.xml" else zin.read(nm))
        zero_plan_f = tmp_path / "zero_toc_plan.json"
        zero_plan_f.write_text(json.dumps({"toc_text_replacements": [[0, "ZERO_DONE"]]}), encoding="utf-8")
        zero_out_f = tmp_path / "zero_toc_out.docx"
        run_py(docx_eng_cli, ["apply", "--template", str(zero_toc_docx), "--plan", str(zero_plan_f), "--output", str(zero_out_f)])
        with zipfile.ZipFile(zero_out_f, "r") as zchk:
            assert "ZERO_DONE" in zchk.read("word/document.xml").decode("utf-8")

        # Pure-memory pending-cleanup & existing-target orphan io_error rollback must raise PREPARE_ROLLBACK_FAILED on BOTH Writer and PPT
        for g_dir, g_mod, g_rel, g_kind in (
            (str(WRITER_DIR / "scripts"), "writer_guard", ".cache/writer_state.json", "writer_state"),
            (str(PPT_DIR / "scripts"), "ppt_guard", ".cache/ppt_state.json", "ppt_state"),
        ):
            for existing_tgt in (False, True):
                pend_rb_script = (
                    "import argparse, contextlib, json, os, pathlib, sys, tempfile\n"
                    "from unittest.mock import patch\n"
                    f"sys.path.insert(0, {g_dir!r})\n"
                    f"import {g_mod} as guard, workspace_guard as wg\n"
                    f"existing_mode = {existing_tgt!r}\n"
                    "with tempfile.TemporaryDirectory() as td:\n"
                    "    ws = pathlib.Path(td)\n"
                    "    disk_registry = {'schema_version': 1, 'files': {}, 'orphaned_temps': []}\n"
                    "    existing_f = ws / 'existing_state.json'\n"
                    "    if existing_mode:\n"
                    "        raw_old = b'{\"suite\": \"wl\"}'\n"
                    "        existing_f.write_bytes(raw_old)\n"
                    "        st = existing_f.stat()\n"
                    f"        disk_registry['files'][{g_rel!r}] = {{'kind': {g_kind!r}, 'dev': st.st_dev, 'ino': st.st_ino, 'mtime_ns': st.st_mtime_ns, 'size': st.st_size, 'sha256': wg.sha256_bytes(raw_old)}}\n"
                    "    def load_reg(*a, **kw): return json.loads(json.dumps(disk_registry))\n"
                    "    def save_reg(_out, reg): disk_registry.clear(); disk_registry.update(json.loads(json.dumps(reg)))\n"
                    "    def fail_after_pend(*a, **kw):\n"
                    "        bw = kw.get('before_write')\n"
                    "        if bw: bw('.cache/.tmp_x', 1, 2)\n"
                    "        raise OSError('injected failure after pending registration')\n"
                    "    def tgt_opener(*a, **kw):\n"
                    "        if existing_mode: return os.open(existing_f, os.O_RDONLY)\n"
                    "        raise FileNotFoundError('target missing')\n"
                    "    def assert_nf(base, relative):\n"
                    "        if existing_mode and relative == " + repr(g_rel) + ": return existing_f\n"
                    "        return base / relative\n"
                    "    patches = dict(\n"
                    "        validate_existing_workspace=lambda p, **kw: p,\n"
                    "        resolve_workspace_dir=lambda **kw: {'actual_output_dir': str(ws)},\n"
                    "        store_lock=lambda *a, **kw: contextlib.nullcontext(),\n"
                    "        ensure_dir_no_symlink=lambda *a, **kw: None,\n"
                    "        assert_no_symlink_chain=assert_nf,\n"
                    "        load_managed_registry=load_reg,\n"
                    "        save_managed_registry=save_reg,\n"
                    "        safe_atomic_write=fail_after_pend,\n"
                    "        _open_dir_chain_nofollow=lambda *a, **kw: os.open('.', os.O_RDONLY),\n"
                    "        _unlink_verified_pending_tmp=lambda *a, **kw: 'io_error',\n"
                    "        open_nofollow_regular=tgt_opener,\n"
                    "    )\n"
                    "    args = argparse.Namespace(output=str(ws), cwd='', sources=[], fact_store='', input_files=[], docx_template='',\n"
                    "                              reuse_fact_store=False, writer_dir='/__virtual_writer__', handoff='', template='', reuse_writer=False)\n"
                    "    with contextlib.ExitStack() as stk:\n"
                    "        stk.enter_context(patch.multiple(wg, **patches))\n"
                    "        stk.enter_context(patch.object(guard, '_check_protected_inputs_disjoint'))\n"
                    "        if hasattr(guard, '_inspect_writer_workspace_readonly'):\n"
                    "            stk.enter_context(patch.object(guard, '_inspect_writer_workspace_readonly', return_value={'source_dirs': [], 'writer_dir': args.writer_dir}))\n"
                    "        try:\n"
                    "            guard.cmd_prepare_workspace(args)\n"
                    "        except wg.WorkspaceError as exc:\n"
                    "            assert exc.code == 'PREPARE_ROLLBACK_FAILED', str(exc)\n"
                    "            if existing_mode:\n"
                    "                assert any(o.get('status') == 'io_error' for o in disk_registry.get('orphaned_temps', []))\n"
                    "            else:\n"
                    f"                assert {g_rel!r} in disk_registry['files']\n"
                    "            print('PEND_ROLLBACK_FAIL_OK')\n"
                    "            sys.exit(0)\n"
                    "    raise AssertionError('Expected PREPARE_ROLLBACK_FAILED')\n"
                )
                pend_res = subprocess.run([sys.executable, "-B", "-c", pend_rb_script], capture_output=True, text=True, check=True)
                assert "PEND_ROLLBACK_FAIL_OK" in pend_res.stdout

        # Clean rollback on state-write failure restores prior inspect cache; failed rollback raises PREPARE_ROLLBACK_FAILED!
        pre_rb_state = (wr_dirty / ".cache" / "writer_state.json").read_text(encoding="utf-8")
        pre_rb_insp = (wr_dirty / ".cache" / "docx_template_inspect.json").read_text(encoding="utf-8")
        rb_ok_script = (
            "import argparse, sys\n"
            f"sys.path.insert(0, {str(WRITER_DIR / 'scripts')!r})\n"
            "import writer_guard as wgd\n"
            "orig_safe = wgd._safe_write_writer_cache\n"
            "seen_st = {'n': 0}\n"
            "def fail_state_once(out_d, rel_p, content, kind):\n"
            "    if rel_p == wgd.WRITER_STATE_REL:\n"
            "        seen_st['n'] += 1\n"
            "        if seen_st['n'] == 1:\n"
            "            raise OSError('injected state write failure')\n"
            "    return orig_safe(out_d, rel_p, content, kind)\n"
            "wgd._safe_write_writer_cache = fail_state_once\n"
            f"args = argparse.Namespace(output={str(wr_dirty)!r}, fact_store={str(org_ws)!r}, sources=[], input_files=[], docx_template={str(docx_tpl)!r}, cwd='', reuse_fact_store=False)\n"
            "try:\n"
            "    wgd.cmd_prepare_workspace(args)\n"
            "except OSError as e:\n"
            "    assert 'injected state write failure' in str(e)\n"
            "    print('CLEAN_ROLLBACK_OK')\n"
            "    sys.exit(0)\n"
            "raise AssertionError('Expected OSError')\n"
        )
        rb_ok_res = subprocess.run([sys.executable, "-B", "-c", rb_ok_script], capture_output=True, text=True, check=True)
        assert "CLEAN_ROLLBACK_OK" in rb_ok_res.stdout
        assert (wr_dirty / ".cache" / "writer_state.json").read_text(encoding="utf-8") == pre_rb_state
        assert (wr_dirty / ".cache" / "docx_template_inspect.json").read_text(encoding="utf-8") == pre_rb_insp

        rb_chk_script = (
            "import argparse, sys\n"
            f"sys.path.insert(0, {str(WRITER_DIR / 'scripts')!r})\n"
            "import writer_guard as wgd\n"
            "orig_safe = wgd._safe_write_writer_cache\n"
            "seen = {'insp': 0}\n"
            "def boom_write(out_d, rel_p, content, kind):\n"
            "    if rel_p == wgd.WRITER_STATE_REL:\n"
            "        raise OSError('injected state write failure')\n"
            "    if kind == 'writer_docx_template_inspect':\n"
            "        seen['insp'] += 1\n"
            "        if seen['insp'] >= 2:\n"
            "            raise OSError('injected inspect restore failure')\n"
            "    return orig_safe(out_d, rel_p, content, kind)\n"
            "wgd._safe_write_writer_cache = boom_write\n"
            f"args = argparse.Namespace(output={str(wr_dirty)!r}, fact_store={str(org_ws)!r}, sources=[], input_files=[], docx_template={str(docx_tpl)!r}, cwd='', reuse_fact_store=False)\n"
            "try:\n"
            "    wgd.cmd_prepare_workspace(args)\n"
            "except wgd.wg.WorkspaceError as e:\n"
            "    assert e.code == 'PREPARE_ROLLBACK_FAILED', str(e)\n"
            "    print('ROLLBACK_FAIL_PROPAGATED')\n"
            "    sys.exit(0)\n"
            "raise AssertionError('Expected PREPARE_ROLLBACK_FAILED')\n"
        )
        rb_res = subprocess.run([sys.executable, "-B", "-c", rb_chk_script], capture_output=True, text=True, check=True)
        assert "ROLLBACK_FAIL_PROPAGATED" in rb_res.stdout
        # Reset wr_dirty cleanly after fault-injection test before clean unbind check
        run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(org_ws), "--docx-template", str(dirty_docx_tpl), "--output", str(wr_dirty)])

        # PPT strip_notes: stripped notes MUST NOT satisfy UNCITED_SLIDE_IN_PPT or leak into HTML
        r_sn_unc = run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "meta": {"title": "剥离备注后无引用", "doc_kind": "final"},
            "template_plan": {
                "expected_template_sha256": pptx_tpl_sha, "strip_notes": True,
                "slides": [
                    {"source_slide": 1, "edits": {s1_slot: "2026述职 [F-001]"}},
                    {"source_slide": 2, "edits": {s2_slot: "交付180项"}, "notes": "被剥离的备注 [F-001]"},
                ],
            },
        }, ensure_ascii=False))
        assert "UNCITED_SLIDE_IN_PPT" in r_sn_unc.stderr
        res_sn_ok = json.loads(run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_ws), "--stdin"], stdin_text=json.dumps({
            "meta": {"title": "剥离备注干净", "doc_kind": "final"},
            "template_plan": {
                "expected_template_sha256": pptx_tpl_sha, "strip_notes": True,
                "slides": [
                    {"source_slide": 1, "edits": {s1_slot: "2026述职 [F-001]"}, "notes": "SHOULD_NOT_APPEAR_IN_HTML"},
                ],
            },
        }, ensure_ascii=False)).stdout)
        html_sn = Path(res_sn_ok["files"]["述职演示_演讲者预览.html"]).read_text(encoding="utf-8")
        assert "SHOULD_NOT_APPEAR_IN_HTML" not in html_sn
        tplan_sn = Path(res_sn_ok["files"]["template_plan.json"]).read_text(encoding="utf-8")
        assert "SHOULD_NOT_APPEAR_IN_HTML" not in tplan_sn
        r_sn_cite_only = run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "meta": {"title": "剥离备注后仅citations无效", "doc_kind": "final"},
            "template_plan": {
                "expected_template_sha256": pptx_tpl_sha, "strip_notes": True,
                "slides": [
                    {"source_slide": 1, "edits": {s1_slot: "2026述职"}, "citations": ["[F-001]"]},
                ],
            },
        }, ensure_ascii=False))
        assert "ZERO_CITATIONS_IN_PPT" in r_sn_cite_only.stderr or "UNCITED_SLIDE_IN_PPT" in r_sn_cite_only.stderr

        # PPT split-run chart title【待补】caught!
        chart_ppt_tpl = tpl_dir / "chart_split_run.pptx"
        with zipfile.ZipFile(chart_ppt_tpl, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr(
                "[Content_Types].xml",
                '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.presentationml.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
                '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
                '<Override PartName="/ppt/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>',
            )
            zf.writestr("ppt/presentation.xml", '<?xml version="1.0" encoding="UTF-8"?><p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>')
            zf.writestr("ppt/_rels/presentation.xml.rels", '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>')
            zf.writestr("ppt/slides/slide1.xml", '<?xml version="1.0" encoding="UTF-8"?><p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>图表页 [F-001]</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>')
            zf.writestr("ppt/slides/_rels/slide1.xml.rels", '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>')
            zf.writestr("ppt/charts/chart1.xml", '<?xml version="1.0" encoding="UTF-8"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>【待</a:t></a:r><a:r><a:t>补：图表】</a:t></a:r></a:p></c:rich></c:tx></c:title></c:chart></c:chartSpace>')
        ppt_ch_ws = tmp_path / "ppt_ch_ws"
        run_py(PPT_GUARD_SCRIPT, ["prepare-workspace", "--writer-dir", str(wr_ws), "--template", str(chart_ppt_tpl), "--output", str(ppt_ch_ws)])
        r_ch_ph = run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_ch_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "meta": {"title": "图表待补拦截", "doc_kind": "final"},
            "template_plan": {"slides": [{"source_slide": 1, "citations": ["[F-001]"]}]},
        }, ensure_ascii=False))
        assert "UNRESOLVED_PLACEHOLDER_IN_FINAL" in r_ch_ph.stderr

        # 4f. User-modified inspect cache MUST NOT be deleted when unbinding; clean intact inspect cache removes cleanly & keeps prior template protection!
        (wr_fn / ".cache" / "docx_template_inspect.json").write_text("user_custom_content", encoding="utf-8")
        r_mod_del = run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(org_ws), "--output", str(wr_fn)], expect_ok=False)
        assert "OVERWRITE_FORBIDDEN" in r_mod_del.stderr and (wr_fn / ".cache" / "docx_template_inspect.json").read_text(encoding="utf-8") == "user_custom_content"

        run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(org_ws), "--output", str(wr_dirty)])
        assert not (wr_dirty / ".cache" / "docx_template_inspect.json").exists()
        wr_dirty_st = json.loads((wr_dirty / ".cache" / "writer_state.json").read_text(encoding="utf-8"))
        assert str(dirty_docx_tpl.resolve()) in wr_dirty_st["protected_input_files"]

        run_py(PPT_GUARD_SCRIPT, ["prepare-workspace", "--writer-dir", str(wr_ws), "--output", str(ppt_ws)])
        assert not (ppt_ws / ".cache" / "pptx_template_inspect.json").exists()
        ppt_st_after = json.loads((ppt_ws / ".cache" / "ppt_state.json").read_text(encoding="utf-8"))
        assert str(pptx_tpl.resolve()) in ppt_st_after["protected_input_files"]

        # Upstream secret rescan immediately blocks new PPT build AND check-status revokes template releases
        (src / "01_工作月报.md").write_text("绝密 严禁外传：测试撤销联动。\n", encoding="utf-8")
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(src), "--output", str(org_ws)])
        r_sec_blk = run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps(good_ppt_payload, ensure_ascii=False))
        assert "UPSTREAM_WRITER_REVOKED" in r_sec_blk.stderr or "CHECKPOINT_A_UNRESOLVED" in r_sec_blk.stderr
        run_py(FACT_SCRIPT, ["reconcile", "--output", str(org_ws)])
        ppt_chk = json.loads(run_py(PPT_GUARD_SCRIPT, ["check-status", "--output", str(ppt_ws)]).stdout)
        assert len(ppt_chk["newly_revoked_ppt_releases"]) == 3 and len(ppt_chk["active_ppt_releases"]) == 0

    print("  PASS: All Part F template recognition & application tests passed.")


def part_g_auto_material_roles_and_stage_timeline() -> None:
    print("[Part G] Running auto material-role detection, stage timeline rendering, and pure-project auto pipeline tests...")
    with tempfile.TemporaryDirectory(prefix="wl_part_g_") as tmp:
        tmp_path = Path(tmp)

        # 1. Pure project deliverables (NO daily/weekly/monthly reports): must auto-detect project_docs_primary,
        #    NEVER pause, render 阶段工作脉络 preserving quarterly + 期间未明 (ignoring os_mtime!), and allow full auto flow.
        p_src = tmp_path / "pure_project_docs"
        p_out = tmp_path / "pure_project_ws"
        p_src.mkdir()
        make_docx(p_src / "核心平台建设方案.docx", ["项目背景：推进统一平台重构，Q2完成一期上线，响应耗时下降35%。"])
        make_docx(p_src / "自动月报系统建设方案.docx", ["项目背景：建设自动化月度报表汇总平台。"])
        make_docx(p_src / "自动日报系统建设方案.docx", ["项目背景：建设自动化日报汇总平台。"])
        (p_src / "DailyActiveUsers方案.md").write_text("# 项目背景：日活指标建设方案\n- 本项工作于2026年3月完成埋点上线。\n", encoding="utf-8")
        make_xlsx(p_src / "业务台账.xlsx", {"台账": [["指标", "数值"], ["服务用户", 520]]})
        note_p = p_src / "评审纪要.md"
        note_p.write_text("# 会议纪要\n- 本周工作：参会人员架构组、产品组完成评审。\n- 会议结论：同意进入试运行。\n", encoding="utf-8")
        # Force misleading os_mtime (e.g. 2026-12-25) on 评审纪要.md to prove period does NOT adopt mtime!
        os.utime(note_p, (1798156800, 1798156800))

        boot_p = json.loads(run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(p_src), "--output", str(p_out), "--role", "研发工程师", "--period", "2026"]).stdout)
        rec_p = boot_p["receipt"]
        assert rec_p["should_pause"] is False
        assert rec_p["next_action"] == "PROCEED_TO_BATCH_UPSERT"
        assert rec_p["material_role_summary"]["has_periodic_logs"] is False
        assert rec_p["material_role_summary"]["recommended_mode"] == "project_docs_primary"
        assert rec_p["material_role_summary"]["counts"]["project_deliverable"] == 5
        assert rec_p["material_role_summary"]["counts"]["process_note"] == 1

        pmap = {Path(f["path"]).name: f for f in json.loads((p_out / ".cache" / "manifest.json").read_text(encoding="utf-8"))["files"]}
        assert pmap["DailyActiveUsers方案.md"]["material_role"] == "project_deliverable"
        assert pmap["自动月报系统建设方案.docx"]["material_role"] == "project_deliverable"
        assert pmap["自动日报系统建设方案.docx"]["material_role"] == "project_deliverable"
        assert pmap["评审纪要.md"]["material_role"] == "process_note"
        g_jsonl = p_out / ".cache" / "g_batch.jsonl"
        g_jsonl.write_text("\n".join([
            json.dumps({
                "topic": "核心平台重构", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026年第1季度",
                "claim": "本人主导完成架构方案设计", "metric_detail": None,
                "sources": [{"source_type": "document", "file": "核心平台建设方案.docx", "loc": "P1", "quote": "推进统一平台重构", "content_hash": pmap["核心平台建设方案.docx"]["sha256"]}],
                "verify_state": "confirmed",
            }, ensure_ascii=False),
            json.dumps({
                "topic": "核心平台重构", "subject": "团队", "fact_type": "team_result", "status": "completed", "period": "2026-W02",
                "claim": "完成第2周架构预研对齐", "metric_detail": None,
                "sources": [{"source_type": "document", "file": "自动月报系统建设方案.docx", "loc": "P1", "quote": "建设自动化月度报表汇总平台", "content_hash": pmap["自动月报系统建设方案.docx"]["sha256"]}],
                "verify_state": "confirmed",
            }, ensure_ascii=False),
            json.dumps({
                "topic": "核心平台重构", "subject": "团队", "fact_type": "team_result", "status": "completed", "period": "2026年3月",
                "claim": "完成埋点一期上线", "metric_detail": None,
                "sources": [{"source_type": "document", "file": "DailyActiveUsers方案.md", "loc": "L2", "quote": "本项工作于2026年3月完成埋点上线", "content_hash": pmap["DailyActiveUsers方案.md"]["sha256"]}],
                "verify_state": "confirmed",
            }, ensure_ascii=False),
            json.dumps({
                "topic": "核心平台重构", "subject": "团队", "fact_type": "metric", "status": "completed", "period": "2026-03",
                "claim": "服务用户口径待确认(520 vs 500)", "metric_detail": None,
                "sources": [{"source_type": "document", "file": "DailyActiveUsers方案.md", "loc": "L2", "quote": "完成埋点上线", "content_hash": pmap["DailyActiveUsers方案.md"]["sha256"]}],
                "verify_state": "conflict",
            }, ensure_ascii=False),
            json.dumps({
                "topic": "核心平台重构", "subject": "团队", "fact_type": "team_result", "status": "completed", "period": "2026-10",
                "claim": "十月完成全量稳态复验", "metric_detail": None,
                "sources": [{"source_type": "document", "file": "评审纪要.md", "loc": "L3", "quote": "同意进入试运行", "content_hash": pmap["评审纪要.md"]["sha256"]}],
                "verify_state": "needs_confirm",
            }, ensure_ascii=False),
            json.dumps({
                "topic": "核心平台重构", "subject": "团队", "fact_type": "team_result", "status": "completed", "period": "未知",
                "claim": "评审会议结论同意进入试运行", "metric_detail": None,
                "sources": [{"source_type": "document", "file": "评审纪要.md", "loc": "L3", "quote": "同意进入试运行", "content_hash": pmap["评审纪要.md"]["sha256"]}],
                "verify_state": "confirmed",
            }, ensure_ascii=False),
            json.dumps({
                "topic": "核心平台重构", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026-01-03",
                "claim": "完成新年首个线上架构基准验证", "metric_detail": None,
                "sources": [{"source_type": "document", "file": "自动日报系统建设方案.docx", "loc": "P1", "quote": "建设自动化日报汇总平台", "content_hash": pmap["自动日报系统建设方案.docx"]["sha256"]}],
                "verify_state": "confirmed",
            }, ensure_ascii=False),
        ]) + "\n", encoding="utf-8")
        run_py(FACT_SCRIPT, ["upsert", "--output", str(p_out), "--input", str(g_jsonl)])
        prep_res = json.loads(run_py(FACT_SCRIPT, ["prepare-review", "--output", str(p_out)]).stdout)
        assert prep_res["next_action"] == "PROCEED_TO_RENDER"
        rel_res = json.loads(run_py(FACT_SCRIPT, ["render", "--output", str(p_out), "--snapshot", prep_res["snapshot_digest"]]).stdout)
        fb_md = Path(rel_res["files"]["年度工作事实库.md"]).read_text(encoding="utf-8")
        assert "## 📅 阶段工作脉络（按业务期间自动汇总）" in fb_md
        # 2026年第1季度 -> 2026-Q1; 2026-W02 -> 2026-W02; 2026年3月 & 2026-03 merged under 2026-03; 2026-12 forged mtime MUST NOT appear!
        assert "### 2026-Q1" in fb_md and "### 2026-W02" in fb_md and "### 2026-03" in fb_md and fb_md.count("### 2026-03") == 1
        assert "### 2026-10" in fb_md and "### 期间未明（按项目归档）" in fb_md
        stage_sec = fb_md.split("## 📅 阶段工作脉络（按业务期间自动汇总）", 1)[1].split("\n## ", 1)[0]
        assert "### 2026-12" not in stage_sec and "2026-12" not in stage_sec
        assert fb_md.index("### 2026-Q1") < fb_md.index("### 2026-10")
        assert fb_md.index("### 2026-01-03") < fb_md.index("### 2026-W02") < fb_md.index("### 2026-10") < fb_md.index("### 期间未明（按项目归档）")
        assert "⚠️[冲突待核]" in fb_md and "`conflict`" in fb_md

        # Writer final with F-004 (conflict) ONLY in checklist + PPT final blocking conflict/placeholder, meta.title citation trick & template master
        run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(p_out), "--reuse-fact-store"])
        od_g = json.loads(run_py(WRITER_SCRIPT, ["record-outline", "--output", str(p_out), "--stdin"], stdin_text="# 提纲\n- [F-001]").stdout)["outline_digest"]
        run_py(WRITER_SCRIPT, ["record-critic", "--output", str(p_out), "--stdin"], stdin_text=json.dumps({"outline_digest": od_g, "mode": "subagent", "blocking_count": 0, "revision_applied": False, "issues": []}))
        body_g = "# 2026述职\n\n- 本人主导完成架构方案设计并上线一期埋点 [F-001] [F-003]。\n"
        chk_g = "# 核验清单\n\n- 争议指标待确认口径 [F-004]\n"
        hoff_g = "# PPT交接摘要\n\n- 核心进展：完成架构设计 [F-001] 与一期上线 [F-003]。\n"
        aud_g = json.loads(run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(p_out), "--stdin"], stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od_g, "body_markdown": body_g, "checklist_markdown": chk_g, "ppt_handoff_markdown": hoff_g,
        }, ensure_ascii=False)).stdout)
        deliv_g = json.loads(run_py(WRITER_SCRIPT, ["deliver", "--output", str(p_out), "--stdin"], stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od_g, "bundle_digest": aud_g["bundle_digest"], "export_formats": ["docx"],
            "body_markdown": body_g, "checklist_markdown": chk_g, "ppt_handoff_markdown": hoff_g,
        }, ensure_ascii=False)).stdout)
        assert Path(deliv_g["files"]["年终总结_终稿.docx"]).exists()

        run_py(PPT_GUARD_SCRIPT, ["prepare-workspace", "--writer-dir", str(p_out), "--reuse-writer"])
        bad_ppt_cfl = run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(p_out), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "theme": "workplace_clean", "meta": {"title": "2026汇报", "doc_kind": "final"},
            "slides": [{"layout": "cover", "title": "2026汇报", "citations": ["F-004"]}],
        }, ensure_ascii=False))
        assert "CONFLICT_FACT_IN_FINAL" in bad_ppt_cfl.stderr
        bad_ppt_ph = run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(p_out), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "theme": "workplace_clean", "meta": {"title": "2026汇报", "doc_kind": "final"},
            "slides": [{"layout": "cover", "title": "【待补：标题】", "citations": ["F-001"]}],
        }, ensure_ascii=False))
        assert "UNRESOLVED_PLACEHOLDER_IN_FINAL" in bad_ppt_ph.stderr
        bad_ppt_title = run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(p_out), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "theme": "workplace_clean", "meta": {"title": "2026汇报 [F-004]", "doc_kind": "final"},
            "slides": [{"layout": "cover", "title": "2026汇报", "citations": ["F-001"]}],
        }, ensure_ascii=False))
        assert "CONFLICT_FACT_IN_FINAL" in bad_ppt_title.stderr
        bad_ppt_title_only = run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(p_out), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "theme": "workplace_clean", "meta": {"title": "2026汇报 [F-001]", "doc_kind": "final"},
            "slides": [{"layout": "cover", "title": "2026汇报"}],
        }, ensure_ascii=False))
        assert "ZERO_CITATIONS_IN_PPT" in bad_ppt_title_only.stderr
        good_ppt_g = json.loads(run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(p_out), "--stdin"], stdin_text=json.dumps({
            "theme": "workplace_clean",
            "meta": {"title": "2026述职", "doc_kind": "final"},
            "slides": [
                {"layout": "cover", "title": "2026年度工作述职汇报 [F-001]"},
                {"layout": "section_divider", "title": "第一篇章：平台重构", "citations": ["F-001"]},
                {"layout": "statement", "title": "核心平台重构完成一期上线", "citations": ["F-001", "F-003"]},
            ],
        }, ensure_ascii=False)).stdout)
        good_pptx_p = Path(good_ppt_g["files"]["年终述职汇报.pptx"])
        assert good_pptx_p.exists()
        with zipfile.ZipFile(good_pptx_p, "r") as zf:
            n1 = zf.read("ppt/notesSlides/notesSlide1.xml").decode("utf-8")
            n2 = zf.read("ppt/notesSlides/notesSlide2.xml").decode("utf-8")
            assert "[F-001]" in n1 and "[F-001]" in n2

        # Template mode with ONLY citations (no notes) MUST persist citations into generated .pptx notes!
        clean_tpl = tmp_path / "clean_tpl_cites.pptx"
        clean_tpl.write_bytes(good_pptx_p.read_bytes())
        ppt_c_ws = tmp_path / "ppt_cites_ws"
        run_py(PPT_GUARD_SCRIPT, ["prepare-workspace", "--writer-dir", str(p_out), "--template", str(clean_tpl), "--output", str(ppt_c_ws)])
        tpl_c_out = json.loads(run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_c_ws), "--stdin"], stdin_text=json.dumps({
            "meta": {"title": "模板citations写入备注测试", "doc_kind": "final"},
            "template_plan": {
                "slides": [
                    {"source_slide": 1, "citations": ["F-001"]},
                    {"source_slide": 3, "citations": ["F-003"]},
                ]
            },
        }, ensure_ascii=False)).stdout)
        with zipfile.ZipFile(tpl_c_out["files"]["年终述职汇报.pptx"], "r") as zf:
            tn1 = zf.read("ppt/notesSlides/notesSlide1.xml").decode("utf-8")
            tn2 = zf.read("ppt/notesSlides/notesSlide2.xml").decode("utf-8")
            assert "[F-001]" in tn1 and "[F-003]" in tn2

        # With strip_notes=True, keeping [F-001] on slide while declaring ["F-001", "F-003"] drops F-003 -> MUST fail UNCITED_SLIDE_IN_PPT!
        clean_tpl_spec = json.loads((ppt_c_ws / ".cache" / "pptx_template_inspect.json").read_text(encoding="utf-8"))
        c_slot = clean_tpl_spec["slides"][0]["slots"][0]["slot_id"]
        r_sn_partial = run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_c_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "meta": {"title": "剥离备注后遗失部分引用", "doc_kind": "final"},
            "template_plan": {
                "strip_notes": True,
                "slides": [
                    {"source_slide": 1, "edits": {c_slot: "2026年度述职 [F-001]"}, "citations": ["F-001", "F-003"]},
                ],
            },
        }, ensure_ascii=False))
        assert "UNCITED_SLIDE_IN_PPT" in r_sn_partial.stderr

        # Split-run [F-004] in template notesSlide1.xml MUST NOT be broken when appending [F-001], so final MUST still reject conflict!
        split_notes_tpl = tmp_path / "split_notes_cfl_tpl.pptx"
        with zipfile.ZipFile(good_pptx_p, "r") as zi, zipfile.ZipFile(split_notes_tpl, "w", zipfile.ZIP_DEFLATED) as zo:
            for zitem in zi.infolist():
                zbytes = zi.read(zitem)
                if zitem.filename == "ppt/notesSlides/notesSlide1.xml":
                    zbytes = zbytes.replace(b"[F-001]", b"[F-</a:t></a:r><a:r><a:t>004]")
                zo.writestr(zitem, zbytes)
        ppt_sr_ws = tmp_path / "ppt_split_notes_ws"
        run_py(PPT_GUARD_SCRIPT, ["prepare-workspace", "--writer-dir", str(p_out), "--template", str(split_notes_tpl), "--output", str(ppt_sr_ws)])
        r_sr_cfl = run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_sr_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "meta": {"title": "拆分run冲突测试", "doc_kind": "final"},
            "template_plan": {"slides": [{"source_slide": 1, "citations": ["F-001"]}]},
        }, ensure_ascii=False))
        assert "CONFLICT_FACT_IN_FINAL" in r_sr_cfl.stderr

        # Template master with 【待补 must be caught by UNRESOLVED_PLACEHOLDER_IN_FINAL
        bad_master_tpl = tmp_path / "bad_master_tpl.pptx"
        with zipfile.ZipFile(bad_master_tpl, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>')
            zf.writestr("_rels/.rels", '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>')
            zf.writestr("ppt/presentation.xml", '<?xml version="1.0" encoding="UTF-8"?><p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst></p:presentation>')
            zf.writestr("ppt/_rels/presentation.xml.rels", '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>')
            zf.writestr("ppt/slideMasters/slideMaster1.xml", '<?xml version="1.0" encoding="UTF-8"?><p:sldMaster xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>母版残留【待补：页脚】</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>')
            zf.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>')
            zf.writestr("ppt/slideLayouts/slideLayout1.xml", '<?xml version="1.0" encoding="UTF-8"?><p:sldLayout xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree/></p:cSld></p:sldLayout>')
            zf.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>')
            zf.writestr("ppt/slides/slide1.xml", '<?xml version="1.0" encoding="UTF-8"?><p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>核心进展 [F-001]</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>')
            zf.writestr("ppt/slides/_rels/slide1.xml.rels", '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>')
        ppt_m_ws = tmp_path / "ppt_master_ws"
        run_py(PPT_GUARD_SCRIPT, ["prepare-workspace", "--writer-dir", str(p_out), "--template", str(bad_master_tpl), "--output", str(ppt_m_ws)])
        r_m_ph = run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_m_ws), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "meta": {"title": "母版待补测试", "doc_kind": "final"},
            "template_plan": {"slides": [{"source_slide": 1, "citations": ["F-001"]}]},
        }, ensure_ascii=False))
        assert "UNRESOLVED_PLACEHOLDER_IN_FINAL" in r_m_ph.stderr

        # 2. Hybrid docs (daily csv + duplicate order independence)
        h_src = tmp_path / "hybrid_docs"
        h_out = tmp_path / "hybrid_ws"
        h_src.mkdir()
        make_docx(h_src / "年度项目结项报告.docx", ["结项验收完成，核心模块上线。"])
        (h_src / "20260410_工作日报.csv").write_text("日期,事项\n2026-04-10,修复线上告警2次\n", encoding="utf-8")
        (h_src / "部门汇总_周报.md").write_text("# 部门汇报汇总\n- 本周工作：各团队完成联调。\n", encoding="utf-8")
        (h_src / "Weekly Report.md").write_text("# Weekly Update\n- Completed integration.\n", encoding="utf-8")
        (h_src / "客户周报.pptx").write_bytes(good_pptx_p.read_bytes())
        dup_bytes = "# 相同内容工作说明\n- 完成基础组件重构。\n".encode("utf-8")
        (h_src / "a_项目说明.md").write_bytes(dup_bytes)
        (h_src / "z_工作周报.md").write_bytes(dup_bytes)
        boot_h = json.loads(run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(h_src), "--output", str(h_out), "--role", "研发", "--period", "2026"]).stdout)
        h_man = json.loads((h_out / ".cache" / "manifest.json").read_text(encoding="utf-8"))
        assert boot_h["receipt"]["material_role_summary"]["has_periodic_logs"] is True
        assert boot_h["receipt"]["material_role_summary"]["recommended_mode"] == "hybrid_project_plus_logs"
        h_by_name = {Path(f["path"]).name: f for f in h_man["files"]}
        assert h_by_name["20260410_工作日报.csv"]["material_role"] == "periodic_log"
        assert h_by_name["Weekly Report.md"]["material_role"] == "periodic_log"
        assert h_by_name["客户周报.pptx"]["material_role"] == "periodic_log"
        assert h_by_name["年度项目结项报告.docx"]["material_role"] == "project_deliverable"
        assert h_by_name["部门汇总_周报.md"]["style_candidate"] is False
        assert h_by_name["z_工作周报.md"]["material_role"] == "periodic_log"

        # 3. Vision secret withhold MUST propagate across ALL same-sha256 duplicate copies & block prepare-review until reconcile
        import base64
        v_src = tmp_path / "vis_dup_src"
        v_out = tmp_path / "vis_dup_out"
        v_src.mkdir()
        png_1x1 = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==")
        (v_src / "img_a.png").write_bytes(png_1x1)
        (v_src / "img_b_copy.png").write_bytes(png_1x1)
        run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(v_src), "--output", str(v_out), "--role", "研发", "--period", "2026"])
        r_vsec = run_py(FACT_SCRIPT, ["record-vision", "--output", str(v_out), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "file": str(v_src / "img_a.png"), "unit": "image", "model_supports_vision": True, "transcript": "内部资料 严禁外传",
        }, ensure_ascii=False))
        assert r_vsec.returncode == 3
        v_man = json.loads((v_out / ".cache" / "manifest.json").read_text(encoding="utf-8"))
        assert all(f["withheld_for_secret"] is True and f["status"] == "excluded" for f in v_man["files"])
        assert v_man["vision_queue"] == []
        # Even after ack-pause, prepare-review MUST wait for reconcile while pending_release_revocation exists!
        v_wf = json.loads((v_out / ".cache" / "workflow_state.json").read_text(encoding="utf-8"))
        ack_v = json.loads(run_py(FACT_SCRIPT, ["ack-pause", "--output", str(v_out), "--scan-id", v_wf["scan_id"], "--note", "ack"]).stdout)
        assert ack_v["next_action"] == "RUN_RECONCILE_FIRST"
        run_py(FACT_SCRIPT, ["prepare-review", "--output", str(v_out)], expect_ok=False)
        run_py(FACT_SCRIPT, ["reconcile", "--output", str(v_out)])
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(v_src), "--output", str(v_out)])
        v_man2 = json.loads((v_out / ".cache" / "manifest.json").read_text(encoding="utf-8"))
        assert all(f["withheld_for_secret"] is True and f["status"] == "excluded" for f in v_man2["files"])

        # Renaming a withheld file on disk STILL purges historical fact/quote on reconcile (matched by content_hash)!
        vr_src = tmp_path / "vis_rename_src"
        vr_out = tmp_path / "vis_rename_out"
        vr_src.mkdir()
        (vr_src / "board_old.png").write_bytes(png_1x1)
        run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(vr_src), "--output", str(vr_out), "--role", "研发", "--period", "2026"])
        run_py(FACT_SCRIPT, ["record-vision", "--output", str(vr_out), "--stdin"], stdin_text=json.dumps({
            "file": str(vr_src / "board_old.png"), "unit": "image", "model_supports_vision": True, "transcript": "正常进度达成99%",
        }, ensure_ascii=False))
        vr_man = json.loads((vr_out / ".cache" / "manifest.json").read_text(encoding="utf-8"))
        bo_ent = vr_man["files"][0]
        vrb = vr_out / ".cache" / "vrb.jsonl"
        vrb.write_text(json.dumps({
            "topic": "看板", "subject": "本人", "fact_type": "metric", "status": "completed", "period": "2026-Q1",
            "claim": "正常进度达成99%", "metric_detail": None,
            "sources": [{"source_type": "document", "file": bo_ent["path"], "loc": "image", "quote": "正常进度达成99%", "content_hash": bo_ent["sha256"]}],
            "verify_state": "confirmed",
        }, ensure_ascii=False) + "\n", encoding="utf-8")
        run_py(FACT_SCRIPT, ["upsert", "--output", str(vr_out), "--input", str(vrb)])
        # Now trigger vision secret on board_old.png AND rename board_old.png -> board_new_name.png BEFORE reconcile!
        r_vr_sec = run_py(FACT_SCRIPT, ["record-vision", "--output", str(vr_out), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "file": str(vr_src / "board_old.png"), "unit": "image", "model_supports_vision": True, "transcript": "内部资料 泄露数据99%",
        }, ensure_ascii=False))
        assert r_vr_sec.returncode == 3
        vr_wf = json.loads((vr_out / ".cache" / "workflow_state.json").read_text(encoding="utf-8"))
        ack_vr = json.loads(run_py(FACT_SCRIPT, ["ack-pause", "--output", str(vr_out), "--scan-id", vr_wf["scan_id"], "--note", "ack"]).stdout)
        assert ack_vr["next_action"] == "RUN_RECONCILE_FIRST"
        run_py(FACT_SCRIPT, ["prepare-review", "--output", str(vr_out)], expect_ok=False)
        (vr_src / "board_old.png").rename(vr_src / "board_new_name.png")
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(vr_src), "--output", str(vr_out)])
        vr_wf2 = json.loads((vr_out / ".cache" / "workflow_state.json").read_text(encoding="utf-8"))
        ack_vr2 = json.loads(run_py(FACT_SCRIPT, ["ack-pause", "--output", str(vr_out), "--scan-id", vr_wf2["scan_id"], "--note", "ack2"]).stdout)
        assert ack_vr2["next_action"] == "RUN_RECONCILE_FIRST"
        run_py(FACT_SCRIPT, ["reconcile", "--output", str(vr_out)])
        vr_prep = json.loads(run_py(FACT_SCRIPT, ["prepare-review", "--output", str(vr_out)]).stdout)
        vr_rel = json.loads(run_py(FACT_SCRIPT, ["render", "--output", str(vr_out), "--snapshot", vr_prep["snapshot_digest"]]).stdout)
        vr_fb = Path(vr_rel["files"]["年度工作事实库.md"]).read_text(encoding="utf-8")
        assert "正常进度达成99%" not in vr_fb

        # Legacy bare-key conflicting known_paths (c_file -> non-prohibited file, c_hash -> withheld vision file with unchanged sha256)
        # MUST still immediately revoke/purge the withheld content_hash on reconcile!
        lc_src = tmp_path / "leg_conf_src"
        lc_out = tmp_path / "leg_conf_out"
        lc_src.mkdir()
        lc_a = lc_src / "dup.png"
        lc_a.write_bytes(png_1x1)
        (lc_src / "sub").mkdir()
        lc_b = lc_src / "sub" / "dup.png"
        png_b = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAEklEQVR42mP8z8BQzwAEjDAGACBsBAZf6v3SAAAAAElFTkSuQmCC")
        lc_b.write_bytes(png_b)
        run_py(FACT_SCRIPT, ["bootstrap", "--sources", str(lc_src), "--output", str(lc_out), "--role", "研发", "--period", "2026"])
        run_py(FACT_SCRIPT, ["record-vision", "--output", str(lc_out), "--stdin"], stdin_text=json.dumps({
            "file": str(lc_a), "unit": "image", "model_supports_vision": True, "transcript": "冲突隐匿摘录88%",
        }, ensure_ascii=False))
        lc_man = json.loads((lc_out / ".cache" / "manifest.json").read_text(encoding="utf-8"))
        lc_by_rel = {f["path"]: f for f in lc_man["files"]}
        a_key = next(k for k in lc_by_rel if not k.endswith("sub/dup.png"))
        b_key = next(k for k in lc_by_rel if k.endswith("sub/dup.png"))
        a_hash = lc_by_rel[a_key]["sha256"]
        lc_jsonl = lc_out / ".cache" / "lc.jsonl"
        lc_jsonl.write_text(json.dumps({
            "topic": "样本", "subject": "本人", "fact_type": "metric", "status": "completed", "period": "2026-Q1",
            "claim": "冲突隐匿摘录88%", "metric_detail": None,
            "sources": [{"source_type": "document", "file": a_key, "loc": "image", "quote": "冲突隐匿摘录88%", "content_hash": a_hash}],
            "verify_state": "confirmed",
        }, ensure_ascii=False) + "\n", encoding="utf-8")
        run_py(FACT_SCRIPT, ["upsert", "--output", str(lc_out), "--input", str(lc_jsonl)])
        # Convert to conflicting legacy bare-key known_paths in .cache/submission_map.json: dup.png -> b_key (clean), a_hash -> a_key (to be withheld)
        lc_sub_p = lc_out / ".cache" / "submission_map.json"
        lc_sub = json.loads(lc_sub_p.read_text(encoding="utf-8"))
        lc_sub["known_paths"] = {"dup.png": b_key, a_hash: a_key}
        lc_sub_p.write_text(json.dumps(lc_sub, ensure_ascii=False, indent=2), encoding="utf-8")
        lc_facts_p = lc_out / "facts.jsonl"
        lc_fact_obj = json.loads(lc_facts_p.read_text(encoding="utf-8").splitlines()[0])
        lc_fact_obj["sources"][0]["file"] = "dup.png"
        lc_facts_p.write_text(json.dumps(lc_fact_obj, ensure_ascii=False) + "\n", encoding="utf-8")
        # Trigger vision secret on lc_a WITHOUT changing its sha256!
        r_lc_sec = run_py(FACT_SCRIPT, ["record-vision", "--output", str(lc_out), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "file": str(lc_a), "unit": "image", "model_supports_vision": True, "transcript": "内部资料 严禁外传 冲突隐匿摘录88%",
        }, ensure_ascii=False))
        assert r_lc_sec.returncode == 3
        lc_wf = json.loads((lc_out / ".cache" / "workflow_state.json").read_text(encoding="utf-8"))
        run_py(FACT_SCRIPT, ["ack-pause", "--output", str(lc_out), "--scan-id", lc_wf["scan_id"], "--note", "ack_lc"])
        run_py(FACT_SCRIPT, ["reconcile", "--output", str(lc_out)])
        lc_prep = json.loads(run_py(FACT_SCRIPT, ["prepare-review", "--output", str(lc_out)]).stdout)
        lc_rel = json.loads(run_py(FACT_SCRIPT, ["render", "--output", str(lc_out), "--snapshot", lc_prep["snapshot_digest"]]).stdout)
        lc_fb = Path(lc_rel["files"]["年度工作事实库.md"]).read_text(encoding="utf-8")
        assert "冲突隐匿摘录88%" not in lc_fb

    print("  PASS: All Part G auto material-role, stage timeline, and hybrid vs pure-project tests passed.")


def part_h_packaging_and_universal_installer() -> None:
    print("[Part H] Validating 1+3 packaging, zero-guess installers, sidebar ZIPs, and runtime isolation...")
    import platform
    import tarfile

    build_sh = ROOT / "packaging" / "build_portable_bundle.sh"
    sys_name = platform.system()
    mach = platform.machine().lower()
    if sys_name == "Darwin":
        plat_flag = "macos-arm64" if mach in ("arm64", "aarch64") else "macos-x86_64"
    else:
        plat_flag = "linux-x64"

    with tempfile.TemporaryDirectory(prefix="wl_part_h_") as tmp:
        tmp_path = Path(tmp)
        rt_src = tmp_path / "rt_src" / "fake_rt"
        (rt_src / "bin").mkdir(parents=True)
        py_wrap = rt_src / "bin" / "python3"
        shutil.copy2(sys.executable, py_wrap)
        py_wrap.chmod(0o755)
        rt_arc = tmp_path / f"fake-{plat_flag}.tar.gz"
        with tarfile.open(rt_arc, "w:gz") as tf:
            tf.add(rt_src, arcname="fake_rt")

        bundle_dir = tmp_path / "dist_bundle"
        r_bld = subprocess.run(
            ["bash", str(build_sh), "--platform", plat_flag, "--reuse-runtime", str(rt_arc), str(bundle_dir)],
            capture_output=True, text=True,
        )
        assert r_bld.returncode == 0, f"build_portable_bundle.sh failed:\n{r_bld.stdout}\n{r_bld.stderr}"

        # 1. Verify all 4 skills + sidebar ZIPs + pure ASCII+CRLF Windows scripts
        for s in ("wanglaosi-yearend-master", "wanglaosi-yearend-organizer", "wanglaosi-yearend-writer", "wanglaosi-yearend-ppt"):
            assert (bundle_dir / "skills" / s / "SKILL.md").is_file()
            assert (bundle_dir / "skills" / s / "LICENSE").is_file()
        assert (bundle_dir / "点我准备离线环境.command").is_file()
        for win_cmd in ("install.cmd", "Start_Offline_Setup.cmd"):
            cb = (bundle_dir / win_cmd).read_bytes()
            txt_cmd = cb.decode("ascii")
            assert b"\r\n" in cb and b"\n" not in cb.replace(b"\r\n", b""), f"{win_cmd} must be pure ASCII+CRLF"
            assert not re.search(r"^\s*setlocal\b.*EnableDelayedExpansion", txt_cmd, re.I | re.M), f"{win_cmd} must not enable DelayedExpansion"
            assert re.search(r"^\s*setlocal\b.*\bDisableDelayedExpansion\b", txt_cmd, re.I | re.M), f"{win_cmd} must force DisableDelayedExpansion"
        inst_cmd_txt = (bundle_dir / "install.cmd").read_text(encoding="ascii")
        assert "TARGET_DIR=%~1" not in inst_cmd_txt, "install.cmd must reject bare positional directory"
        assert "call :check_self_target" in inst_cmd_txt and "call :check_ps_reparse" in inst_cmd_txt
        assert "GetFinalPathNameByHandleW" in inst_cmd_txt
        assert "-cnotmatch" in inst_cmd_txt
        assert not re.search(r"![A-Za-z_][A-Za-z0-9_]*!", inst_cmd_txt), "install.cmd must not use !VAR! without DelayedExpansion"
        run_cmd_txt = (bundle_dir / "skills" / "wanglaosi-yearend-organizer" / "scripts" / "run_py.cmd").read_text(encoding="ascii")
        assert "timeout=15" in run_cmd_txt
        assert "GetFileAttributesW" in run_cmd_txt and "0x0400" in run_cmd_txt and "GetFinalPathNameByHandleW" in run_cmd_txt
        assert "CHOSEN_PY_ARGS" in run_cmd_txt and "'py', '-0'" in run_cmd_txt and "$so.Wait(1500)" in run_cmd_txt and "$se.Result" not in run_cmd_txt
        assert "%%~aI" in run_cmd_txt and ".rt_unverified" in run_cmd_txt and "ReparsePoint" in run_cmd_txt and "O_EXCL" in run_cmd_txt
        run_sh_txt = (bundle_dir / "skills" / "wanglaosi-yearend-organizer" / "scripts" / "run_py.sh").read_text(encoding="utf-8")
        assert "O_NOFOLLOW" in run_sh_txt and "O_EXCL" in run_sh_txt and "is_own_unverified" in run_sh_txt
        assert "od -v" in run_sh_txt and "os.replace(tmp_mp, mp)" in run_sh_txt
        assert "_has_own_unverified" in run_sh_txt and "restore_marker_state" in run_sh_txt and ".rt_prev_target_home" in run_sh_txt
        assert 'call :consider_host "py" "-3"' not in run_cmd_txt and "_restore_marker_state" in run_cmd_txt and ".rt_prev_target_home" in run_cmd_txt
        assert "O_BINARY" in run_cmd_txt and "os.replace(tmp_mp, mp)" in run_cmd_txt
        ps_cmds = re.findall(r'powershell\s+-NoProfile\s+-Command\s+"[^"]*"', run_cmd_txt, re.I)
        assert len(ps_cmds) == 5, f"Expected 5 bounded PowerShell calls in run_py.cmd, got {len(ps_cmds)}"
        for ps_cmd in ps_cmds:
            assert '\\"' not in ps_cmd and "<" not in ps_cmd and ">" not in ps_cmd, f"Unsafe CMD/PS quoting or redirection in: {ps_cmd[:120]}"
        assert not re.search(r"^\s*setlocal\b.*EnableDelayedExpansion", run_cmd_txt, re.I | re.M)
        assert re.search(r"^\s*setlocal\b.*\bDisableDelayedExpansion\b", run_cmd_txt, re.I | re.M)
        assert not re.search(r"![A-Za-z_][A-Za-z0-9_]*!", run_cmd_txt), "run_py.cmd must not use !VAR! without DelayedExpansion"
        assert "*windows*.zip" not in run_cmd_txt
        assert 'if not "%~1"=="--check-env" goto' in run_cmd_txt

        # Verify --reuse-runtime rejects wrong-format, fake, and depth-2 Windows ZIP archives cleanly
        bad_reuse_dir = tmp_path / "bad_reuse_out"
        bad_zip_fake = tmp_path / "fake_win.zip"
        with zipfile.ZipFile(bad_zip_fake, "w") as bzf:
            bzf.writestr("dummy.txt", b"not_a_tarball")
        r_bad_fmt = subprocess.run(
            ["bash", str(ROOT / "packaging" / "build_portable_bundle.sh"), "--platform", plat_flag, "--reuse-runtime", str(bad_zip_fake), str(bad_reuse_dir)],
            capture_output=True, text=True,
        )
        assert r_bad_fmt.returncode != 0
        nested_win_zip = tmp_path / "nested_win_x64.zip"
        with zipfile.ZipFile(nested_win_zip, "w") as nzf:
            # Valid PE x86_64 header placed at depth 2 (outer/inner/python.exe) MUST be rejected!
            nzf.writestr("outer/inner/python.exe", b"MZ" + b"\x00" * 58 + b"\x40\x00\x00\x00PE\x00\x00\x64\x86" + b"\x00" * 16)
        r_nested_win = subprocess.run(
            ["bash", str(ROOT / "packaging" / "build_portable_bundle.sh"), "--platform", "windows-x64", "--reuse-runtime", str(nested_win_zip), str(tmp_path / "bad_win_out")],
            capture_output=True, text=True,
        )
        assert r_nested_win.returncode != 0

        sidebar_expected = {
            "01_主入口_王老思年终述职大师.zip": ("wanglaosi-yearend-master", "MIT License"),
            "02_整理建库_wanglaosi-yearend-organizer.zip": ("wanglaosi-yearend-organizer", "MIT License"),
            "03_写稿导出Word_wanglaosi-yearend-writer.zip": ("wanglaosi-yearend-writer", "MIT License"),
            "04_制作PPT_wanglaosi-yearend-ppt.zip": ("wanglaosi-yearend-ppt", "GNU AFFERO GENERAL PUBLIC LICENSE"),
        }
        for zname, (sname, lic_kw) in sidebar_expected.items():
            zp = bundle_dir / "侧栏导入" / zname
            assert zp.is_file(), f"Missing sidebar zip: {zp}"
            with zipfile.ZipFile(zp, "r") as zf:
                assert zf.testzip() is None
                names = set(zf.namelist())
                assert "SKILL.md" in names and "LICENSE" in names
                assert lic_kw in zf.read("LICENSE").decode("utf-8")
                assert sname in zf.read("SKILL.md").decode("utf-8")
                if sname != "wanglaosi-yearend-organizer":
                    assert not any("vendor/xlrd" in n for n in names)
                if sname == "wanglaosi-yearend-writer":
                    assert "scripts/word_editorial.py" in names
                if sname != "wanglaosi-yearend-ppt":
                    for zpy in names:
                        if zpy.endswith(".py"):
                            zpy_src = zf.read(zpy).decode("utf-8", errors="ignore")
                            for ppt_thm in ("dashi_research_light", "dashi_atlas_dark", "dashi_cobalt_magazine"):
                                assert ppt_thm not in zpy_src, f"PPT AGPL theme {ppt_thm} leaked into {sname}/{zpy}"

        # 2. Multi-brand fake HOME: no-arg / unknown-arg / missing-arg MUST NOT touch ANY directory!
        fake_home = tmp_path / "fake_home"
        brands = [".claude", ".codex", ".agents", ".gemini/config", ".workbuddy"]
        for b in brands:
            (fake_home / b).mkdir(parents=True)
        env_h = os.environ.copy()
        env_h["HOME"] = str(fake_home)
        env_h["PYTHONDONTWRITEBYTECODE"] = "1"

        for bad_args in ([], ["--bad-flag"], ["--target"]):
            rb = subprocess.run(["bash", str(bundle_dir / "install.sh"), *bad_args], capture_output=True, text=True, env=env_h)
            assert rb.returncode != 0
            for b in brands:
                assert not (fake_home / b / "skills").exists(), f"install.sh polluted {b} on args={bad_args}"

        # 3. Target pointing to bundle's own skills/ MUST NOT delete itself!
        r_self = subprocess.run(
            ["bash", str(bundle_dir / "install.sh"), "--target", str(bundle_dir / "skills")],
            capture_output=True, text=True, env=env_h,
        )
        assert r_self.returncode == 0
        assert (bundle_dir / "skills" / "wanglaosi-yearend-master" / "SKILL.md").is_file()

        # 4. Foreign unrelated directories (no SKILL.md, prefix mismatch, or body-only match) MUST NOT be overwritten!
        custom_skills = tmp_path / "custom_agent_skills"
        foreign = custom_skills / "wanglaosi-yearend-master"
        foreign.mkdir(parents=True)
        (foreign / "important_user_file.txt").write_text("KEEP_ME", encoding="utf-8")
        r_fgn = subprocess.run(
            ["bash", str(bundle_dir / "install.sh"), "--target", str(custom_skills)],
            capture_output=True, text=True, env=env_h,
        )
        assert r_fgn.returncode != 0
        assert (foreign / "important_user_file.txt").read_text(encoding="utf-8") == "KEEP_ME"

        prefix_dir = tmp_path / "prefix_agent_skills"
        p_ppt = prefix_dir / "wanglaosi-yearend-ppt"
        p_ppt.mkdir(parents=True)
        (p_ppt / "LICENSE").write_text("Custom", encoding="utf-8")
        (p_ppt / "SKILL.md").write_text("---\nname: wanglaosi-yearend-ppt-custom\nlicense: MIT\n---\nbody\n", encoding="utf-8")
        (p_ppt / "keep.txt").write_text("NO_OVERWRITE", encoding="utf-8")
        r_pfx = subprocess.run(["bash", str(bundle_dir / "install.sh"), "--target", str(prefix_dir)], capture_output=True, text=True, env=env_h)
        assert r_pfx.returncode != 0 and (p_ppt / "keep.txt").read_text(encoding="utf-8") == "NO_OVERWRITE"

        body_dir = tmp_path / "body_agent_skills"
        b_m = body_dir / "wanglaosi-yearend-master"
        b_m.mkdir(parents=True)
        (b_m / "LICENSE").write_text("Other", encoding="utf-8")
        (b_m / "SKILL.md").write_text("---\nname: unrelated\n---\nname: wanglaosi-yearend-master\n", encoding="utf-8")
        (b_m / "keep.txt").write_text("NO_OVERWRITE_BODY", encoding="utf-8")
        r_bdy = subprocess.run(["bash", str(bundle_dir / "install.sh"), "--target", str(body_dir)], capture_output=True, text=True, env=env_h)
        assert r_bdy.returncode != 0 and (b_m / "keep.txt").read_text(encoding="utf-8") == "NO_OVERWRITE_BODY"

        # Unclosed frontmatter or name-only spoof with Proprietary license MUST also be refused!
        spoof_dir = tmp_path / "spoof_agent_skills"
        s_unclosed = spoof_dir / "wanglaosi-yearend-master"
        s_unclosed.mkdir(parents=True)
        (s_unclosed / "agents").mkdir()
        (s_unclosed / "agents" / "openai.yaml").write_text("k: v\n", encoding="utf-8")
        (s_unclosed / "LICENSE").write_text("MIT License\n", encoding="utf-8")
        (s_unclosed / "SKILL.md").write_text("---\nname: wanglaosi-yearend-master\nlicense: MIT\ndescription: 王老思\nno_closing_fence\n", encoding="utf-8")
        (s_unclosed / "keep.txt").write_text("KEEP_UNCLOSED", encoding="utf-8")
        r_uncl = subprocess.run(["bash", str(bundle_dir / "install.sh"), "--target", str(spoof_dir)], capture_output=True, text=True, env=env_h)
        assert r_uncl.returncode != 0 and (s_unclosed / "keep.txt").read_text(encoding="utf-8") == "KEEP_UNCLOSED"

        s_prop = tmp_path / "prop_agent_skills" / "wanglaosi-yearend-master"
        s_prop.mkdir(parents=True)
        (s_prop / "agents").mkdir()
        (s_prop / "agents" / "openai.yaml").write_text("k: v\n", encoding="utf-8")
        (s_prop / "LICENSE").write_text("MIT License\n", encoding="utf-8")
        (s_prop / "SKILL.md").write_text("---\nname: wanglaosi-yearend-master\nlicense: Proprietary\ndescription: unrelated skill\n---\n", encoding="utf-8")
        (s_prop / "keep.txt").write_text("KEEP_PROP", encoding="utf-8")
        r_prop = subprocess.run(["bash", str(bundle_dir / "install.sh"), "--target", str(s_prop.parent)], capture_output=True, text=True, env=env_h)
        assert r_prop.returncode != 0 and (s_prop / "keep.txt").read_text(encoding="utf-8") == "KEEP_PROP"

        # Regex-dot, literal/quoted/spaced/escaped duplicate keys, AND comment-only owner spoofs MUST ALL be refused!
        for case_tag, lic_lines, desc_line in (
            ("dot_wild", "license: AGPL-3x0\n", "description: wanglaosi-yearend-master 调度\n"),
            ("dup_lic", "license: AGPL-3.0\nlicense: Proprietary\n", "description: wanglaosi-yearend-master 调度\n"),
            ("dup_quoted", "license: AGPL-3.0\n\"license\": Proprietary\n", "description: wanglaosi-yearend-master 调度\n"),
            ("dup_spaced", "license: AGPL-3.0\nlicense : Proprietary\n", "description: wanglaosi-yearend-master 调度\n"),
            ("dup_escaped", "license: AGPL-3.0\n\"li\\u0063ense\": Proprietary\n", "description: wanglaosi-yearend-master 调度\n"),
            ("comment_owner", "license: AGPL-3.0\n", "description: External skill # wanglaosi-yearend-master\n"),
            ("flow_seq", "license: AGPL-3.0\n", "description: [External, wanglaosi-yearend-master]\n"),
            ("flow_map", "license: AGPL-3.0\n", "description: {k: wanglaosi-yearend-master}\n"),
            ("quoted_desc", "license: AGPL-3.0\n", "description: \"wanglaosi-yearend-master\"\n"),
            ("colon_desc", "license: AGPL-3.0\n", "description: External: wanglaosi-yearend-master\n"),
            ("dash_desc", "license: AGPL-3.0\n", "description: - External wanglaosi-yearend-master\n"),
        ):
            s_ppt = tmp_path / f"spoof_{case_tag}" / "wanglaosi-yearend-ppt"
            (s_ppt / "scripts").mkdir(parents=True)
            (s_ppt / "scripts" / "ppt_guard.py").write_text("", encoding="utf-8")
            (s_ppt / "THIRD_PARTY_LICENSES.md").write_text("notice", encoding="utf-8")
            (s_ppt / "LICENSE").write_text("GNU AFFERO GENERAL PUBLIC LICENSE\n", encoding="utf-8")
            (s_ppt / "SKILL.md").write_text(f"---\nname: wanglaosi-yearend-ppt\n{lic_lines}{desc_line}---\n", encoding="utf-8")
            (s_ppt / "keep.txt").write_text("KEEP_" + case_tag, encoding="utf-8")
            r_sp = subprocess.run(["bash", str(bundle_dir / "install.sh"), "--target", str(s_ppt.parent)], capture_output=True, text=True, env=env_h)
            assert r_sp.returncode != 0 and (s_ppt / "keep.txt").read_text(encoding="utf-8") == "KEEP_" + case_tag

        # 5. Clean install + reinstall + --runtime-only check
        clean_skills = tmp_path / "clean_agent_skills"
        r_inst = subprocess.run(
            ["bash", str(bundle_dir / "install.sh"), "--target", str(clean_skills)],
            capture_output=True, text=True, env=env_h,
        )
        assert r_inst.returncode == 0, f"Clean install failed:\n{r_inst.stdout}\n{r_inst.stderr}"
        for s in ("wanglaosi-yearend-master", "wanglaosi-yearend-organizer", "wanglaosi-yearend-writer", "wanglaosi-yearend-ppt"):
            assert (clean_skills / s / "SKILL.md").is_file()
        for b in brands:
            assert not (fake_home / b / "skills").exists()

        # Reinstall idempotency
        r_reinst = subprocess.run(
            ["bash", str(bundle_dir / "install.sh"), "--target", str(clean_skills)],
            capture_output=True, text=True, env=env_h,
        )
        assert r_reinst.returncode == 0

        # --runtime-only skips skill copy
        rt_only_home = tmp_path / "rt_only_home"
        rt_only_home.mkdir()
        env_rt = dict(env_h, HOME=str(rt_only_home))
        r_rto = subprocess.run(
            ["bash", str(bundle_dir / "install.sh"), "--runtime-only"],
            capture_output=True, text=True, env=env_rt,
        )
        assert r_rto.returncode == 0
        assert (rt_only_home / ".yearend-master" / "offline_runtime").is_dir()

        # 6. License-clean --check-env on Writer & PPT MUST NOT expose Organizer's xlrd_supported
        for sk in ("wanglaosi-yearend-writer", "wanglaosi-yearend-ppt"):
            chk_env = json.loads(subprocess.run(
                ["bash", str(clean_skills / sk / "scripts" / "run_py.sh"), "--check-env"],
                capture_output=True, text=True, check=True, env=env_h,
            ).stdout)
            assert chk_env["ok"] is True and "xlrd_supported" not in chk_env and "pypdf_supported" not in chk_env

        # 6b. Packaged standalone extracted Writer (with word_editorial.py) & PPT run in SEPARATE processes with isolated sys.path
        w_smoke = subprocess.run(
            [
                sys.executable, "-B", "-c",
                (
                    "import sys; sys.path.insert(0, sys.argv[1]); "
                    "import export_formats as ef; "
                    "dx = ef.render_docx_bytes('# 独立包冒烟\\n\\n正文 [F-001]\\n', title='冒烟', theme='swiss_monograph'); "
                    "assert dx[:2] == b'PK' and len(dx) > 1000"
                ),
                str(clean_skills / "wanglaosi-yearend-writer" / "scripts"),
            ],
            capture_output=True, text=True, env=env_h,
        )
        assert w_smoke.returncode == 0, f"Packaged Writer standalone smoke failed: {w_smoke.stderr}"
        p_smoke = subprocess.run(
            [
                sys.executable, "-B", "-c",
                (
                    "import sys; sys.path.insert(0, sys.argv[1]); "
                    "import ppt_builder as pb; "
                    "px = pb.build_pptx_bytes({'theme': 'dashi_research_light', 'meta': {'title': '冒烟'}, 'slides': [{'layout': 'cover', 'title': '冒烟', 'citations': ['F-001']}]}); "
                    "assert px[:2] == b'PK' and len(px) > 1000"
                ),
                str(clean_skills / "wanglaosi-yearend-ppt" / "scripts"),
            ],
            capture_output=True, text=True, env=env_h,
        )
        assert p_smoke.returncode == 0, f"Packaged PPT standalone smoke failed: {p_smoke.stderr}"

        # 7. Strict wrong-platform rejection & atomic preservation of existing RUNTIME_HOME on corrupt archive
        wrong_home = tmp_path / "wrong_home"
        wrong_home.mkdir()
        wrong_dir = tmp_path / "wrong_plat_offline"
        wrong_dir.mkdir()
        (wrong_dir / "cpython-3.12-windows-x86_64.zip").write_bytes(b"NOT_A_DARWIN_TARBALL")
        env_wrong = dict(env_h, HOME=str(wrong_home), YEAREND_FORCE_BUNDLED="1", YEAREND_RUNTIME_HOME=str(tmp_path / "missing_rt"), YEAREND_OFFLINE_RUNTIME_DIR=str(wrong_dir))
        r_wrong = subprocess.run(
            ["bash", str(clean_skills / "wanglaosi-yearend-organizer" / "scripts" / "run_py.sh"), "--check-env"],
            capture_output=True, text=True, env=env_wrong,
        )
        assert r_wrong.returncode != 0 and "平台不匹配" in r_wrong.stderr

        # Corrupt matching archive AND failed backup-move must fail WITHOUT deleting existing RUNTIME_HOME!
        partial_rt = tmp_path / "partial_rt_home"
        partial_rt.mkdir(parents=True)
        (partial_rt / "sentinel.txt").write_text("KEEP_OLD_RUNTIME_CONTENTS", encoding="utf-8")
        corrupt_dir = tmp_path / "corrupt_rt"
        corrupt_dir.mkdir()
        (corrupt_dir / f"cpython-3.12-{plat_flag}.tar.gz").write_bytes(b"CORRUPT_DATA")
        env_corrupt = dict(env_h, HOME=str(wrong_home), YEAREND_FORCE_BUNDLED="1", YEAREND_RUNTIME_HOME=str(partial_rt), YEAREND_OFFLINE_RUNTIME_DIR=str(corrupt_dir))
        r_keep = subprocess.run(
            ["bash", str(clean_skills / "wanglaosi-yearend-organizer" / "scripts" / "run_py.sh"), "--check-env"],
            capture_output=True, text=True, env=env_corrupt,
        )
        assert r_keep.returncode != 0
        assert (partial_rt / "sentinel.txt").read_text(encoding="utf-8") == "KEEP_OLD_RUNTIME_CONTENTS"

        # Simulate real in-process os.rename swap rollback + unrelated .rt_bak_* preservation + corrupt-binary OSError repair!
        ro_parent = tmp_path / "ro_rt_parent"
        ro_parent.mkdir()
        ro_rt = ro_parent / "runtime"
        ro_rt.mkdir()
        (ro_rt / "sentinel_live.txt").write_text("MUST_SURVIVE_FAILED_SWAP", encoding="utf-8")
        ro_unrel_bak = ro_parent / f".rt_bak_{os.getpid()}"
        ro_unrel_bak.mkdir()
        (ro_unrel_bak / "other_rt.txt").write_text("DO_NOT_DELETE_OTHER_BAK", encoding="utf-8")

        ro_fail_off = ro_parent / "offline_runtime_fail_postprobe"
        ro_fail_off.mkdir()
        fake_py_tree = tmp_path / "fake_py_tree" / "py312" / "bin"
        fake_py_tree.mkdir(parents=True)
        shutil.copy2(sys.executable, fake_py_tree / "python3")
        (fake_py_tree / "python3").chmod(0o755)
        fake_ok_arc = ro_parent / f"cpython-3.12-{plat_flag}.tar.gz"
        with tarfile.open(fake_ok_arc, "w:gz") as tf:
            tf.add(fake_py_tree.parent, arcname="py312")

        postfail_tree = tmp_path / "postfail_tree" / "py312" / "bin"
        postfail_tree.mkdir(parents=True)
        pf_py = postfail_tree / "python3"
        pf_py.write_text(
            "#!/usr/bin/env bash\n"
            "if [ \"${1:-}\" = \"-B\" ] && [ \"${2:-}\" = \"-c\" ] && [[ \"$0\" == *\"/runtime/\"* ]]; then\n"
            "  exit 1\n"
            "fi\n"
            f"exec {shlex.quote(sys.executable)} \"$@\"\n",
            encoding="utf-8",
        )
        pf_py.chmod(0o755)
        postfail_arc = ro_fail_off / f"cpython-3.12-{plat_flag}.tar.gz"
        with tarfile.open(postfail_arc, "w:gz") as tf:
            tf.add(postfail_tree.parent, arcname="py312")

        env_ro = dict(
            env_h,
            HOME=str(wrong_home),
            YEAREND_FORCE_BUNDLED="1",
            YEAREND_RUNTIME_HOME=str(ro_rt),
            YEAREND_OFFLINE_RUNTIME_DIR=str(ro_fail_off),
        )
        r_ro = subprocess.run(
            ["bash", str(clean_skills / "wanglaosi-yearend-organizer" / "scripts" / "run_py.sh"), "--check-env"],
            capture_output=True, text=True, env=env_ro,
        )
        assert r_ro.returncode != 0, "Expected rollback failure on post-swap probe error"
        assert (ro_rt / "sentinel_live.txt").read_text(encoding="utf-8") == "MUST_SURVIVE_FAILED_SWAP"
        assert (ro_unrel_bak / "other_rt.txt").read_text(encoding="utf-8") == "DO_NOT_DELETE_OTHER_BAK"

        # Existing runtime with corrupt binary (Exec format error / OSError) MUST still repair from valid offline archive!
        corrupt_exe_off = tmp_path / "corrupt_exe_fix_off"
        corrupt_exe_off.mkdir()
        shutil.copy2(fake_ok_arc, corrupt_exe_off / fake_ok_arc.name)
        fix_rt = tmp_path / "corrupt_exe_rt"
        (fix_rt / "bin").mkdir(parents=True)
        (fix_rt / "bin" / "python3").write_bytes(b"\x7fBADEXEC_CORRUPT_HEADER")
        (fix_rt / "bin" / "python3").chmod(0o755)
        env_fix = dict(env_h, HOME=str(wrong_home), YEAREND_FORCE_BUNDLED="1", YEAREND_RUNTIME_HOME=str(fix_rt), YEAREND_OFFLINE_RUNTIME_DIR=str(corrupt_exe_off))
        r_fix = subprocess.run(
            ["bash", str(clean_skills / "wanglaosi-yearend-organizer" / "scripts" / "run_py.sh"), "--check-env"],
            capture_output=True, text=True, env=env_fix,
        )
        assert r_fix.returncode == 0, f"Repair over corrupt-binary runtime failed: {r_fix.stderr}"
        assert json.loads(r_fix.stdout)["ok"] is True

        # Regular-file target RUNTIME_HOME MUST fail cleanly AND leave zero `.rt_new_*` directories behind!
        file_rt_parent = tmp_path / "file_rt_par"
        file_rt_parent.mkdir()
        file_rt = file_rt_parent / "runtime"
        file_rt.write_text("NOT_A_DIRECTORY", encoding="utf-8")
        env_file_rt = dict(env_h, HOME=str(wrong_home), YEAREND_FORCE_BUNDLED="1", YEAREND_RUNTIME_HOME=str(file_rt), YEAREND_OFFLINE_RUNTIME_DIR=str(corrupt_exe_off))
        r_file_rt = subprocess.run(
            ["bash", str(clean_skills / "wanglaosi-yearend-organizer" / "scripts" / "run_py.sh"), "--check-env"],
            capture_output=True, text=True, env=env_file_rt,
        )
        assert r_file_rt.returncode != 0 and file_rt.is_file() and file_rt.read_text(encoding="utf-8") == "NOT_A_DIRECTORY"
        assert not list(file_rt_parent.glob(".rt_new_*")), "Regular-file failure must not leak .rt_new_* staging dir"

        # KeyboardInterrupt / SIGINT during post-swap verification MUST still trigger rollback!
        sigint_par = tmp_path / "sigint_rt_par"
        sigint_par.mkdir()
        sigint_rt = sigint_par / "runtime"
        sigint_rt.mkdir()
        (sigint_rt / "sentinel_sigint.txt").write_text("SURVIVE_SIGINT", encoding="utf-8")
        sigint_off = sigint_par / "offline"
        sigint_off.mkdir()
        sigint_tree = tmp_path / "sigint_tree" / "py312" / "bin"
        sigint_tree.mkdir(parents=True)
        sig_py = sigint_tree / "python3"
        sig_py.write_text(
            "#!/usr/bin/env bash\n"
            "if [ \"${1:-}\" = \"-B\" ] && [ \"${2:-}\" = \"-c\" ] && [[ \"$0\" == *\"/runtime/\"* ]]; then\n"
            "  kill -INT \"$PPID\" 2>/dev/null || true\n"
            "  exit 1\n"
            "fi\n"
            f"exec {shlex.quote(sys.executable)} \"$@\"\n",
            encoding="utf-8",
        )
        sig_py.chmod(0o755)
        with tarfile.open(sigint_off / f"cpython-3.12-{plat_flag}.tar.gz", "w:gz") as tf:
            tf.add(sigint_tree.parent, arcname="py312")
        r_sig = subprocess.run(
            ["bash", str(clean_skills / "wanglaosi-yearend-organizer" / "scripts" / "run_py.sh"), "--check-env"],
            capture_output=True, text=True,
            env=dict(env_h, HOME=str(wrong_home), YEAREND_FORCE_BUNDLED="1", YEAREND_RUNTIME_HOME=str(sigint_rt), YEAREND_OFFLINE_RUNTIME_DIR=str(sigint_off)),
        )
        assert r_sig.returncode != 0 and (sigint_rt / "sentinel_sigint.txt").read_text(encoding="utf-8") == "SURVIVE_SIGINT"

        # Target-bound kernel-flock self-healing & strict lossless hex .target_home requirement:
        # 1) Legacy dir `.rt_install.lock` MUST NOT disrupt `.rt_install.flock`; unmarked `.rt_bak_*` MUST NOT heal!
        # 2) Runtime B sharing same parent AND trailing-space / `\r`-suffixed backups MUST NOT be stolen!
        heal_parent = tmp_path / "heal_rt_parent"
        heal_rt_a = heal_parent / "rt-112602934832516"
        heal_rt_b = heal_parent / "rt-260648124882207"
        heal_bak_space = heal_parent / ".rt_bak_000space"
        (heal_bak_space / "bin").mkdir(parents=True)
        (heal_bak_space / ".target_home").write_text(os.fsencode(f"{heal_rt_a} ").hex(), encoding="ascii")
        shutil.copy2(sys.executable, heal_bak_space / "bin" / "python3")
        (heal_bak_space / "bin" / "python3").chmod(0o755)
        heal_bak_cr = heal_parent / ".rt_bak_000cr"
        (heal_bak_cr / "bin").mkdir(parents=True)
        (heal_bak_cr / ".target_home").write_text(os.fsencode(f"{heal_rt_a}\r").hex(), encoding="ascii")
        shutil.copy2(sys.executable, heal_bak_cr / "bin" / "python3")
        (heal_bak_cr / "bin" / "python3").chmod(0o755)
        heal_bak_unmarked = heal_parent / ".rt_bak_000"
        (heal_bak_unmarked / "bin").mkdir(parents=True)
        shutil.copy2(sys.executable, heal_bak_unmarked / "bin" / "python3")
        (heal_bak_unmarked / "bin" / "python3").chmod(0o755)
        heal_bak_a = heal_parent / ".rt_bak_999"
        (heal_bak_a / "bin").mkdir(parents=True)
        (heal_bak_a / ".target_home").write_text(os.fsencode(str(heal_rt_a)).hex(), encoding="ascii")
        shutil.copy2(sys.executable, heal_bak_a / "bin" / "python3")
        (heal_bak_a / "bin" / "python3").chmod(0o755)
        (heal_parent / ".rt_install.lock").mkdir()  # legacy stale lock dir

        env_heal_b = dict(env_h, HOME=str(wrong_home), YEAREND_FORCE_BUNDLED="1", YEAREND_RUNTIME_HOME=str(heal_rt_b))
        r_heal_b = subprocess.run(
            ["bash", str(clean_skills / "wanglaosi-yearend-organizer" / "scripts" / "run_py.sh"), "--check-env"],
            capture_output=True, text=True, env=env_heal_b,
        )
        assert r_heal_b.returncode != 0 and not heal_rt_b.exists() and heal_bak_a.is_dir() and heal_bak_unmarked.is_dir()

        env_heal_a = dict(env_h, HOME=str(wrong_home), YEAREND_FORCE_BUNDLED="1", YEAREND_RUNTIME_HOME=str(heal_rt_a))
        r_heal = subprocess.run(
            ["bash", str(clean_skills / "wanglaosi-yearend-organizer" / "scripts" / "run_py.sh"), "--check-env"],
            capture_output=True, text=True, env=env_heal_a,
        )
        assert r_heal.returncode == 0, f"Failed kernel-flock self-healing: {r_heal.stderr}"
        assert heal_rt_a.is_dir() and not heal_bak_a.exists() and not (heal_rt_a / ".target_home").exists()
        assert heal_bak_unmarked.is_dir(), "Unmarked backup MUST NOT be healed"
        assert heal_bak_space.is_dir(), "Trailing-space runtime backup MUST NOT be stolen"
        assert heal_bak_cr.is_dir(), "Trailing-CR runtime backup MUST NOT be stolen"

        # SIGKILL `.rt_unverified` recovery (broken unverified RUNTIME_HOME replaced cleanly by valid .rt_bak_* even without offline archive)
        # AND symlink `.rt_bak_symlink -> external_dir` MUST NEVER be healed or have `.target_home` removed!
        unv_parent = tmp_path / "unv_rt_parent"
        unv_rt = unv_parent / "runtime"
        unv_rt.mkdir(parents=True)
        (unv_rt / ".rt_unverified").write_text(os.fsencode(str(unv_rt)).hex(), encoding="ascii")
        unv_ext = tmp_path / "ext_bak_target"
        (unv_ext / "bin").mkdir(parents=True)
        (unv_ext / ".target_home").write_text(os.fsencode(str(unv_rt)).hex(), encoding="ascii")
        shutil.copy2(sys.executable, unv_ext / "bin" / "python3")
        (unv_ext / "bin" / "python3").chmod(0o755)
        (unv_parent / ".rt_bak_000_symlink").symlink_to(unv_ext)
        unv_real_bak = unv_parent / ".rt_bak_999_real"
        (unv_real_bak / "bin").mkdir(parents=True)
        (unv_real_bak / ".target_home").write_text(os.fsencode(str(unv_rt)).hex(), encoding="ascii")
        (unv_real_bak / ".rt_prev_target_home").write_text("RESTORED_PRIOR_TARGET_HOME", encoding="ascii")
        shutil.copy2(sys.executable, unv_real_bak / "bin" / "python3")
        (unv_real_bak / "bin" / "python3").chmod(0o755)
        (unv_real_bak / "recovered_marker.txt").write_text("VERIFIED_OLD_BAK", encoding="utf-8")

        r_unv = subprocess.run(
            ["bash", str(clean_skills / "wanglaosi-yearend-organizer" / "scripts" / "run_py.sh"), "--check-env"],
            capture_output=True, text=True,
            env=dict(env_h, HOME=str(wrong_home), YEAREND_FORCE_BUNDLED="1", YEAREND_RUNTIME_HOME=str(unv_rt)),
        )
        assert r_unv.returncode == 0, f"Unverified SIGKILL recovery failed: {r_unv.stderr}"
        assert (unv_rt / "recovered_marker.txt").read_text(encoding="utf-8") == "VERIFIED_OLD_BAK"
        assert not (unv_rt / ".rt_unverified").exists() and not (unv_rt / ".rt_prev_target_home").exists()
        assert (unv_rt / ".target_home").read_text(encoding="ascii") == "RESTORED_PRIOR_TARGET_HOME"
        assert (unv_ext / ".target_home").is_file(), "Symlinked backup external target MUST remain completely untouched"

        # Foreign `.rt_unverified` MUST NOT trigger destructive deletion of RUNTIME_HOME!
        fgn_uv_par = tmp_path / "fgn_uv_par"
        fgn_uv_rt = fgn_uv_par / "runtime"
        fgn_uv_rt.mkdir(parents=True)
        (fgn_uv_rt / "sentinel_foreign.txt").write_text("KEEP_FOREIGN_UNVERIFIED", encoding="utf-8")
        (fgn_uv_rt / ".rt_unverified").write_text(os.fsencode("/other/foreign/runtime").hex(), encoding="ascii")
        r_fuv = subprocess.run(
            ["bash", str(clean_skills / "wanglaosi-yearend-organizer" / "scripts" / "run_py.sh"), "--check-env"],
            capture_output=True, text=True,
            env=dict(env_h, HOME=str(wrong_home), YEAREND_FORCE_BUNDLED="1", YEAREND_RUNTIME_HOME=str(fgn_uv_rt), YEAREND_OFFLINE_RUNTIME_DIR=str(ro_fail_off)),
        )
        assert r_fuv.returncode != 0
        assert (fgn_uv_rt / "sentinel_foreign.txt").read_text(encoding="utf-8") == "KEEP_FOREIGN_UNVERIFIED"

        # Symlinked `.target_home` inside existing RUNTIME_HOME MUST be refused WITHOUT truncating external file!
        sym_mk_par = tmp_path / "sym_mk_par"
        sym_mk_rt = sym_mk_par / "runtime"
        sym_mk_rt.mkdir(parents=True)
        sym_ext_file = tmp_path / "external_secret.txt"
        sym_ext_file.write_text("DONT_TRUNCATE_SECRET", encoding="utf-8")
        (sym_mk_rt / ".target_home").symlink_to(sym_ext_file)
        sym_ok_off = sym_mk_par / "offline"
        sym_ok_off.mkdir()
        shutil.copy2(fake_ok_arc, sym_ok_off / fake_ok_arc.name)
        r_symmk = subprocess.run(
            ["bash", str(clean_skills / "wanglaosi-yearend-organizer" / "scripts" / "run_py.sh"), "--check-env"],
            capture_output=True, text=True,
            env=dict(env_h, HOME=str(wrong_home), YEAREND_FORCE_BUNDLED="1", YEAREND_RUNTIME_HOME=str(sym_mk_rt), YEAREND_OFFLINE_RUNTIME_DIR=str(sym_ok_off)),
        )
        assert r_symmk.returncode != 0
        assert sym_ext_file.read_text(encoding="utf-8") == "DONT_TRUNCATE_SECRET"

        # Healthy cached runtime with a FOREIGN `.rt_unverified` MUST still be reused cleanly!
        # Prior regular `.target_home` content inside RUNTIME_HOME MUST be preserved across failed post-swap rollback!
        fgn_cache_rt = tmp_path / "fgn_cache_par" / "runtime"
        (fgn_cache_rt / "bin").mkdir(parents=True)
        shutil.copy2(sys.executable, fgn_cache_rt / "bin" / "python3")
        (fgn_cache_rt / "bin" / "python3").chmod(0o755)
        (fgn_cache_rt / ".rt_unverified").write_text(os.fsencode("/completely/unrelated/path").hex(), encoding="ascii")
        r_fc = subprocess.run(
            ["bash", str(clean_skills / "wanglaosi-yearend-organizer" / "scripts" / "run_py.sh"), "--check-env"],
            capture_output=True, text=True,
            env=dict(env_h, HOME=str(wrong_home), YEAREND_FORCE_BUNDLED="1", YEAREND_RUNTIME_HOME=str(fgn_cache_rt)),
        )
        assert r_fc.returncode == 0 and json.loads(r_fc.stdout)["source"] == "bundled_cached"

        prev_mk_par = tmp_path / "prev_mk_par"
        prev_mk_rt = prev_mk_par / "runtime"
        prev_mk_rt.mkdir(parents=True)
        (prev_mk_rt / ".target_home").write_text("KEEP_OLD_REGULAR_MARKER", encoding="ascii")
        r_pmk = subprocess.run(
            ["bash", str(clean_skills / "wanglaosi-yearend-organizer" / "scripts" / "run_py.sh"), "--check-env"],
            capture_output=True, text=True,
            env=dict(env_h, HOME=str(wrong_home), YEAREND_FORCE_BUNDLED="1", YEAREND_RUNTIME_HOME=str(prev_mk_rt), YEAREND_OFFLINE_RUNTIME_DIR=str(ro_fail_off)),
        )
        assert r_pmk.returncode != 0
        assert (prev_mk_rt / ".target_home").read_text(encoding="ascii") == "KEEP_OLD_REGULAR_MARKER"

        # Repeated-char `od -v` parity AND relative SKILL_DIR/../../runtime spelling MUST STILL catch `.rt_unverified`!
        rep_rt = tmp_path / ("a" * 40) / "runtime"
        (rep_rt / "bin").mkdir(parents=True)
        shutil.copy2(sys.executable, rep_rt / "bin" / "python3")
        (rep_rt / "bin" / "python3").chmod(0o755)
        (rep_rt / ".rt_unverified").write_text(os.fsencode(str(rep_rt.resolve())).hex(), encoding="ascii")
        r_rep = subprocess.run(
            ["bash", str(clean_skills / "wanglaosi-yearend-organizer" / "scripts" / "run_py.sh"), "--check-env"],
            capture_output=True, text=True,
            env=dict(env_h, HOME=str(wrong_home), YEAREND_FORCE_BUNDLED="1", YEAREND_RUNTIME_HOME=str(rep_rt)),
        )
        assert r_rep.returncode != 0, "od -v repeated-char path must still detect own .rt_unverified"

        rel_b = tmp_path / "rel_unv_bundle"
        rel_sk_sc = rel_b / "skills" / "wanglaosi-yearend-ppt" / "scripts"
        rel_sk_sc.mkdir(parents=True)
        shutil.copy2(clean_skills / "wanglaosi-yearend-ppt" / "scripts" / "run_py.sh", rel_sk_sc / "run_py.sh")
        (rel_sk_sc / "run_py.sh").chmod(0o755)
        rel_rt = rel_b / "runtime"
        (rel_rt / "bin").mkdir(parents=True)
        shutil.copy2(sys.executable, rel_rt / "bin" / "python3")
        (rel_rt / "bin" / "python3").chmod(0o755)
        (rel_rt / ".rt_unverified").write_text(os.fsencode(str(rel_rt.resolve())).hex(), encoding="ascii")
        r_rel = subprocess.run(
            ["bash", str(rel_sk_sc / "run_py.sh"), "--check-env"],
            capture_output=True, text=True,
            env=dict(env_h, HOME=str(wrong_home), YEAREND_FORCE_BUNDLED="1", YEAREND_RUNTIME_HOME=str(rel_b / "other_rt")),
        )
        assert r_rel.returncode != 0, "Relative SKILL_DIR/../../runtime path must not bypass own .rt_unverified"

        # Real 2-process concurrent offline swap under kernel flock (neither corrupts nor races!)
        conc_par = tmp_path / "conc_rt_par"
        conc_off = conc_par / "offline"
        conc_off.mkdir(parents=True)
        shutil.copy2(fake_ok_arc, conc_off / fake_ok_arc.name)
        env_conc = dict(env_h, HOME=str(wrong_home), YEAREND_FORCE_BUNDLED="1", YEAREND_RUNTIME_HOME=str(conc_par / "runtime"), YEAREND_OFFLINE_RUNTIME_DIR=str(conc_off))
        p1 = subprocess.Popen(["bash", str(clean_skills / "wanglaosi-yearend-organizer" / "scripts" / "run_py.sh"), "--check-env"], stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, env=env_conc)
        p2 = subprocess.Popen(["bash", str(clean_skills / "wanglaosi-yearend-organizer" / "scripts" / "run_py.sh"), "--check-env"], stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, env=env_conc)
        o1, e1 = p1.communicate(timeout=30)
        o2, e2 = p2.communicate(timeout=30)
        assert p1.returncode == 0 and p2.returncode == 0, f"Concurrent install failed: {(p1.returncode, e1, p2.returncode, e2)}"
        assert json.loads(o1)["ok"] is True and json.loads(o2)["ok"] is True

        # Fault-injected install.sh copy+rollback failure MUST preserve last backup in .yearend_inst_bak_*!
        rb_fail_skills = tmp_path / "rb_fail_skills"
        subprocess.run(["bash", str(bundle_dir / "install.sh"), "--target", str(rb_fail_skills)], check=True, capture_output=True, env=env_h)
        (rb_fail_skills / "wanglaosi-yearend-master" / "precious_marker.txt").write_text("DONT_DELETE_LAST_BACKUP", encoding="utf-8")
        fake_inst_bin = tmp_path / "fake_inst_bin"
        fake_inst_bin.mkdir()
        # Fail cp when copying organizer (2nd skill) AND fail mv restore of master back to target!
        cp_w = fake_inst_bin / "cp"
        cp_w.write_text("#!/usr/bin/env bash\nif [[ \"$*\" == *\"wanglaosi-yearend-organizer\"* ]] && [[ \"$*\" == *\"${TARGET_FAIL_TAG:-rb_fail_skills}\"* ]]; then exit 1; fi\nexec /bin/cp \"$@\"\n", encoding="utf-8")
        mv_w = fake_inst_bin / "mv"
        mv_w.write_text("#!/usr/bin/env bash\nif [[ \"$1\" == *\".yearend_inst_bak_\"* ]]; then exit 1; fi\nexec /bin/mv \"$@\"\n", encoding="utf-8")
        os.chmod(cp_w, 0o755)
        os.chmod(mv_w, 0o755)
        env_rbf = dict(env_h, PATH=f"{fake_inst_bin}:{env_h.get('PATH', '')}")
        r_rbf = subprocess.run(
            ["bash", str(bundle_dir / "install.sh"), "--target", str(rb_fail_skills)],
            capture_output=True, text=True, env=env_rbf,
        )
        assert r_rbf.returncode != 0
        assert "原备份已保留于" in r_rbf.stderr
        kept_baks = list(rb_fail_skills.glob(".yearend_inst_bak_*"))
        assert kept_baks and (kept_baks[0] / "wanglaosi-yearend-master" / "precious_marker.txt").read_text(encoding="utf-8") == "DONT_DELETE_LAST_BACKUP"

    print("  PASS: All Part H packaging, zero-guess installer, sidebar ZIP, and runtime safety tests passed.")


def part_i_editorial_word_and_random_themes() -> None:
    print("[Part I] Running editorial Word v3.1 layout, random 3-theme selection, conservation, citation isolation, and PDF reuse tests...")
    import unittest.mock as _mock
    import xml.etree.ElementTree as ET

    sys.path.insert(0, str(WRITER_DIR / "scripts"))
    sys.path.insert(0, str(PPT_DIR / "scripts"))
    import export_formats as ef  # noqa: E402
    import word_editorial as we  # noqa: E402
    import writer_guard as wg_mod  # noqa: E402
    import ppt_builder as pb_mod  # noqa: E402
    import ppt_guard as pg_mod  # noqa: E402

    # 1. Deterministic mock on secrets.choice hits all 3 flagship Word & 3 flagship PPT themes on "auto"/omitted,
    #    and explicit theme triggers 0 random calls; classic PPT themes remain supported.
    assert ef.DOCX_FLAGSHIP_THEMES == ("swiss_monograph", "consulting_flagship", "oriental_editorial")
    assert pb_mod.FLAGSHIP_THEMES == ("dashi_research_light", "dashi_atlas_dark", "dashi_cobalt_magazine")
    for idx_t, exp_w in enumerate(ef.DOCX_FLAGSHIP_THEMES):
        with _mock.patch.object(ef.secrets, "choice", side_effect=lambda seq, i=idx_t: seq[i]) as m_wc:
            assert ef.pick_random_docx_theme() == exp_w
            assert m_wc.call_count == 1
    for idx_t, exp_p in enumerate(pb_mod.FLAGSHIP_THEMES):
        with _mock.patch.object(pb_mod.secrets, "choice", side_effect=lambda seq, i=idx_t: seq[i]) as m_pc:
            assert pb_mod.pick_random_flagship_theme() == exp_p
            assert m_pc.call_count == 1
    for classic in ("workplace_clean", "gov_formal", "executive_dark"):
        px_cls = pb_mod.build_pptx_bytes({
            "theme": classic,
            "meta": {"title": f"Classic {classic}", "doc_kind": "final"},
            "slides": [{"layout": "cover", "title": f"Classic {classic}", "citations": ["F-001"]}],
        })
        pb_mod.verify_ooxml_package(px_cls)

    # 2. Markdown content conservation, inline citation stripping, Fact Traceability appendix,
    #    sandwiched ### table, code/bracket/link protection, malformed :::kpi, 16-col wide table, 0-citation draft.
    short_md = (
        "## 核心成果 [F-001]\n\n"
        "团队完成统一架构重构，响应耗时下降35% [F-001, F-002]。\n\n"
        "- 无序列表首项保留验证 [F-001]\n"
        "1. 有序列表首项保留验证 [F-002]\n\n"
        "> 重要引用结论文本保持完整 [F-001]\n"
    )
    for thm in ef.DOCX_FLAGSHIP_THEMES:
        dx_short = ef.render_docx_bytes(short_md, title="2026精简稿", theme=thm)
        ht_short = ef.render_html_bytes(short_md, title="2026精简稿", theme=thm).decode("utf-8")
        tx_short = ef.render_txt_bytes(short_md).decode("utf-8")
        with zipfile.ZipFile(io.BytesIO(dx_short), "r") as zf:
            assert zf.testzip() is None
            root_el = ET.fromstring(zf.read("word/document.xml"))
            w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
            full_doc_txt = "".join(t.text or "" for t in root_el.iter(f"{w_ns}t"))
        assert "王老思" not in full_doc_txt and "王老思" not in ht_short and "王老思" not in tx_short
        assert "EXECUTIVE SUMMARY" not in full_doc_txt or thm == "consulting_flagship"
        assert "核心成果" in full_doc_txt
        assert "团队完成统一架构重构" in full_doc_txt
        assert "无序列表首项保留验证" in full_doc_txt
        assert "有序列表首项保留验证" in full_doc_txt
        assert "重要引用结论文本保持完整" in full_doc_txt
        assert "事实依据索引" in full_doc_txt and "[F-001]" in full_doc_txt and "[F-002]" in full_doc_txt
        assert "响应耗时下降35%" in ht_short and "FACT TRACEABILITY" in ht_short
        assert "无序列表首项保留验证" in tx_short and "事实依据索引" in tx_short
        # Strip appendix cleanly to prove main reading flow has zero inline [F-001]/[F-002]
        assert "[F-001]" not in tx_short.split("事实依据索引", 1)[0]
        assert "[F-001]" not in full_doc_txt.split("事实依据索引", 1)[0]

    # Complex edge-case document: sandwiched ### tables, indented/fenced code, multi-backtick code,
    # nested-bracket links, escaped brackets, version headings 2.0/2.1, colliding section titles A/A（2）/A,
    # KPI escaped pipes + bare integer KPIs (no digit splitting) + unclosed :::kpi + U+FFFF char sanitization
    edge_md = (
        "# 年度研发复盘\n\n"
        ":::kpi\n"
        "12 | 交付项目\n"
        "18 | 采用率 | 一期 \\| 二期说明 [F-002]\n"
        ":::\n\n"
        "### 前置说明小节\n"
        "说明文本包含普通方括号 [注意]、转义括号 \\[示例\\]、多反引号代码 `` a **b** `[F-999]` ``、"
        "嵌套括号链接 [参考 [标签] [F-666]](https://example.com) 与合法引用 [F-001]。\n\n"
        "### 数据表小节\n"
        "| 维度 | 本期 | 同比 |\n"
        "| --- | --- | --- |\n"
        "| 吞吐量 | 1200/s [F-002] | +20% |\n\n"
        "### 后置收尾小节\n"
        "    ----\n"
        "    - [F-333]\n"
        "    # 缩进代码块里的 [F-555] 不应被抽走\n"
        "    x = \"[F-444]\"\n\n"
        "```python\n"
        "# 围栏代码块里的 [F-888] 不应被抽走\n"
        "    ```\n"
        "x = '[F-777]'\n"
        "y = '[F-222]'\n"
        "```\n\n"
        "## 版本节点小节\n\n"
        "### 2.0 发布\n"
        "完成 2.0 正式上线 [F-003]。\n\n"
        "### 2.1 修复\n"
        "完成 2.1 兼容性修复 [F-004]。\n\n"
        "## A\n第一段 [F-010]。\n\n"
        "## A（2）\n第二段 [F-011]。\n\n"
        "## A\n第三段 [F-012]。\n\n"
        "非法XML字符清理验证\uffff结束。\n\n"
        ":::kpi\n"
        "120% | 未闭合KPI块降级测试\n"
    )
    dx_edge = ef.render_docx_bytes(edge_md, title="边界测试", theme="consulting_flagship")
    tx_edge = ef.render_txt_bytes(edge_md).decode("utf-8")
    ht_edge = ef.render_html_bytes(edge_md, title="边界测试", theme="consulting_flagship").decode("utf-8")
    with zipfile.ZipFile(io.BytesIO(dx_edge), "r") as zf:
        root_e = ET.fromstring(zf.read("word/document.xml"))
        w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        edge_txt = "".join(t.text or "" for t in root_e.iter(f"{w_ns}t"))
        # Verify strict ECMA-376 OOXML child element order across all parts of all 3 flagship themes!
        tblpr_order = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook"]
        ppr_order = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "spacing", "ind", "jc", "outlineLvl", "rPr"]
        tcpr_order = ["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign"]
        rpr_order = ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "color", "spacing", "w", "kern", "position", "sz", "szCs", "shd", "lang"]
        bdr_order = ["top", "left", "bottom", "right", "insideH", "insideV", "between", "bar"]
        def _assert_ooxml_order(el: ET.Element, order_tbl: List[str], tag_label: str) -> None:
            ranks = [order_tbl.index(c.tag[len(w_ns):]) for c in el if c.tag.startswith(w_ns) and c.tag[len(w_ns):] in order_tbl]
            assert ranks == sorted(ranks), f"Out-of-order {tag_label}: {[c.tag[len(w_ns):] for c in el]}"
        for part_n in ("word/document.xml", "word/header1.xml", "word/footer1.xml"):
            pr_root = ET.fromstring(zf.read(part_n))
            for container, otbl, lbl in (
                (f"{w_ns}tblPr", tblpr_order, "tblPr"),
                (f"{w_ns}pPr", ppr_order, "pPr"),
                (f"{w_ns}tcPr", tcpr_order, "tcPr"),
                (f"{w_ns}rPr", rpr_order, "rPr"),
                (f"{w_ns}tblBorders", bdr_order, "tblBorders"),
                (f"{w_ns}tcBorders", bdr_order, "tcBorders"),
                (f"{w_ns}pBdr", bdr_order, "pBdr"),
            ):
                for nd in pr_root.iter(container):
                    _assert_ooxml_order(nd, otbl, f"{part_n}:{lbl}")
    # Also assert schema ordering (tblPr + borders) on swiss_monograph & oriental_editorial
    for thm_ord in ("swiss_monograph", "oriental_editorial"):
        dx_o = ef.render_docx_bytes(edge_md, title="顺序验证", theme=thm_ord)
        with zipfile.ZipFile(io.BytesIO(dx_o), "r") as zfo:
            for part_n in ("word/document.xml", "word/header1.xml", "word/footer1.xml"):
                pr_root = ET.fromstring(zfo.read(part_n))
                for container, otbl, lbl in (
                    (f"{w_ns}tblPr", tblpr_order, "tblPr"),
                    (f"{w_ns}tblBorders", bdr_order, "tblBorders"),
                    (f"{w_ns}tcBorders", bdr_order, "tcBorders"),
                    (f"{w_ns}pBdr", bdr_order, "pBdr"),
                ):
                    for nd in pr_root.iter(container):
                        _assert_ooxml_order(nd, otbl, f"{thm_ord}:{part_n}:{lbl}")
                # Also verify 2.0 version heading is NEVER mangled across any of the 3 themes!
                p_txt_o = "".join(t.text or "" for t in pr_root.iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t"))
                if part_n == "word/document.xml":
                    assert "2.0 发布" in p_txt_o and "2.1 修复" in p_txt_o

    assert "前置说明小节" in edge_txt and "数据表小节" in edge_txt and "后置收尾小节" in edge_txt
    assert edge_txt.index("前置说明小节") < edge_txt.index("数据表小节") < edge_txt.index("1200/s") < edge_txt.index("后置收尾小节")
    assert "[注意]" in edge_txt and "[F-999]" in edge_txt and "[F-888]" in edge_txt and "[F-777]" in edge_txt
    assert "[F-666]" in edge_txt and "[F-555]" in edge_txt and "[F-444]" in edge_txt and "[F-333]" in edge_txt and "[F-222]" in edge_txt and "----" in edge_txt
    assert "a **b** `[F-999]`" in tx_edge and "a **b**" in edge_txt and "<code>a **b** `[F-999]`</code>" in ht_edge
    assert "一期 | 二期说明" in edge_txt and "一期 | 二期说明" in ht_edge and "一期 | 二期说明" in tx_edge
    assert "2.0 发布" in edge_txt and "2.1 修复" in edge_txt
    assert "非法XML字符清理验证结束" in edge_txt and "\uffff" not in edge_txt
    # Unified appendix heading across Word, HTML, and TXT + non-colliding A / A（2） / A rows!
    assert "事实依据索引 · FACT TRACEABILITY" in edge_txt
    assert "事实依据索引 · FACT TRACEABILITY" in ht_edge
    assert "事实依据索引 · FACT TRACEABILITY" in tx_edge
    app_txt = edge_txt.split("事实依据索引 · FACT TRACEABILITY", 1)[1]
    for lit_code in ("[F-999]", "[F-888]", "[F-777]", "[F-666]", "[F-555]", "[F-444]", "[F-333]", "[F-222]"):
        assert lit_code not in app_txt
        assert lit_code not in tx_edge.split("事实依据索引 · FACT TRACEABILITY", 1)[1]
    assert "A：[F-010]" in app_txt and "A（2）：[F-011]" in app_txt and "A：[F-012]" in app_txt
    # Bare KPI number "12" must NOT split into separate "1" and " 2" runs
    assert we._split_num_unit("12") == ("12", "") and we._split_num_unit("2026") == ("2026", "") and we._split_num_unit("99.95%") == ("99.95", " %")
    # Unescaped extra '|' in :::kpi degrades gracefully preserving every word
    bad_pipe_md = "# KPI多竖线降级\n\n:::kpi\n18 | 采用率 | 一期 | 二期说明 [F-099]\n:::\n"
    bad_pipe_txt = ef.render_txt_bytes(bad_pipe_md).decode("utf-8")
    assert "一期 | 二期说明" in bad_pipe_txt and "[F-099]" in bad_pipe_txt.split("事实依据索引", 1)[1]
    assert "参考 [标签]" in edge_txt and "https://example.com" in ht_edge
    assert "未闭合KPI块降级测试" in edge_txt and ":::kpi" in edge_txt

    # 16-column wide table: zero negative widths anywhere, positive gridCol widths, all 16 headers/cells preserved
    cols_16 = [f"H{i:02d}" for i in range(1, 17)]
    row_16 = [f"VAL_{i:02d}" for i in range(1, 17)]
    wide_md = "# 宽表测试\n\n| " + " | ".join(cols_16) + " |\n| " + " | ".join(["---"] * 16) + " |\n| " + " | ".join(row_16) + " |\n"
    dx_wide = ef.render_docx_bytes(wide_md, title="16列宽表", theme="oriental_editorial")
    with zipfile.ZipFile(io.BytesIO(dx_wide), "r") as zf:
        root_w = ET.fromstring(zf.read("word/document.xml"))
        w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        wide_txt = "".join(t.text or "" for t in root_w.iter(f"{w_ns}t"))
        for el in root_w.iter():
            for tag_name in ("gridCol", "tcW"):
                if el.tag == f"{w_ns}{tag_name}":
                    w_val = el.get(f"{w_ns}w")
                    if w_val is not None:
                        assert int(w_val) > 0, f"Non-positive {tag_name} width: {w_val}"
        # Also verify positive tblGrid on standard 4-col table sums to CONTENT_W_DXA (9266)
    std_md = "# 标准表\n\n| A | B | C | D |\n| --- | --- | --- | --- |\n| 1 | 2 | 3 | 4 |\n"
    dx_std = ef.render_docx_bytes(std_md, title="4列表", theme="swiss_monograph")
    with zipfile.ZipFile(io.BytesIO(dx_std), "r") as zf:
        root_s = ET.fromstring(zf.read("word/document.xml"))
        w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        last_tbl = list(root_s.iter(f"{w_ns}tbl"))[-1]
        grid_ws = [int(gc.get(f"{w_ns}w")) for gc in last_tbl.findall(f"./{w_ns}tblGrid/{w_ns}gridCol")]
        assert len(grid_ws) == 4 and all(w > 0 for w in grid_ws) and sum(grid_ws) == we.CONTENT_W_DXA
    for h_c, v_c in zip(cols_16, row_16):
        assert h_c in wide_txt and v_c in wide_txt
    assert "事实依据索引" not in wide_txt  # zero citations -> no empty appendix

    # Zero-citation manuscript across all formats
    no_cite_md = "# 纯摘要稿\n\n一段没有引用编号的文字。\n"
    assert "事实依据索引" not in ef.render_txt_bytes(no_cite_md).decode("utf-8")
    assert "FACT TRACEABILITY" not in ef.render_html_bytes(no_cite_md).decode("utf-8")

    # 3. E2E writer_guard & ppt_guard: auto random, 0 random on explicit/template, conflicts, drift, backfill, reuse, PDF reuse
    with tempfile.TemporaryDirectory(prefix="wl_part_i_") as tmp:
        tmp_path = Path(tmp)
        src = tmp_path / "src"
        org_ws = tmp_path / "org_ws"
        src.mkdir()
        (src / "01_周报.md").write_text("# 个人周报\n- 本人推进服务稳定性专项，接口成功率提升至99.95%。\n", encoding="utf-8")
        run_py(FACT_SCRIPT, ["init", "--output", str(org_ws), "--role", "研发工程师", "--period", "2026", "--sources", str(src)])
        run_py(SCAN_SCRIPT, ["scan", "--sources", str(src), "--output", str(org_ws)])
        mf = json.loads((org_ws / ".cache" / "manifest.json").read_text(encoding="utf-8"))
        f0 = mf["files"][0]
        run_py(FACT_SCRIPT, ["upsert", "--output", str(org_ws), "--stdin"], stdin_text=json.dumps({
            "topic": "系统稳定性", "subject": "本人", "fact_type": "personal_action", "status": "completed", "period": "2026-Q3",
            "claim": "本人推进服务稳定性专项并把接口成功率提升至99.95%", "metric_detail": None,
            "sources": [{"source_type": "document", "file": f0["path"], "loc": "L2", "quote": "推进服务稳定性专项", "content_hash": f0["sha256"]}],
            "verify_state": "confirmed",
        }, ensure_ascii=False))
        publish_via_review(org_ws)

        def _inproc_main(mod: object, argv: List[str], stdin_text: Optional[str] = None) -> Dict[str, object]:
            import contextlib as _ctx
            out_buf = io.StringIO()
            old_argv = sys.argv
            sys.argv = [getattr(mod, "__file__", "script.py"), *argv]
            try:
                cm_in = _mock.patch("sys.stdin", io.StringIO(stdin_text)) if stdin_text is not None else _ctx.nullcontext()
                with cm_in, _ctx.redirect_stdout(out_buf):
                    rc = mod.main()  # type: ignore[attr-defined]
            finally:
                sys.argv = old_argv
            assert rc == 0, f"In-proc command failed ({rc}): {argv}\n{out_buf.getvalue()}"
            return json.loads(out_buf.getvalue())

        # 3a. Auto prepares hit each of the 3 Word themes + omitted docx_theme binds consistently across prepare-audit/deliver + reused:true
        wr_auto = tmp_path / "wr_auto"
        prep_auto = json.loads(run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(org_ws), "--output", str(wr_auto)]).stdout)
        assert prep_auto["docx_theme_requested"] == "auto"
        assert prep_auto["docx_theme_resolved"] in ef.DOCX_FLAGSHIP_THEMES
        assert prep_auto["docx_render_version"] == ef.DOCX_RENDER_VERSION

        # Verify explicit prepare-workspace theme and --docx-template NEVER trigger pick_random_docx_theme (0 calls in-proc)
        wr_exp = tmp_path / "wr_exp"
        with _mock.patch.object(wg_mod.exporter, "pick_random_docx_theme", side_effect=AssertionError("MUST_NOT_PICK_RANDOM")):
            prep_exp = _inproc_main(wg_mod, ["prepare-workspace", "--fact-store", str(org_ws), "--output", str(wr_exp), "--docx-theme", "oriental_editorial"])
            assert prep_exp["docx_theme_resolved"] == "oriental_editorial"
            tpl_docx = tmp_path / "tpl.docx"
            make_docx(tpl_docx, ["模板标题", "模板正文"])
            wr_tpl = tmp_path / "wr_tpl"
            prep_tpl = _inproc_main(wg_mod, ["prepare-workspace", "--fact-store", str(org_ws), "--output", str(wr_tpl), "--docx-template", str(tpl_docx)])
            assert prep_tpl["docx_theme_resolved"] is None

        # Invalid/null docx_theme rejected cleanly
        r_inv_w = run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(org_ws), "--output", str(tmp_path / "wr_bad1"), "--docx-theme", "nope"], expect_ok=False)
        assert "INVALID_DOCX_THEME" in r_inv_w.stderr

        # Audit/deliver contract checks on wr_exp (bound to oriental_editorial)
        od_e = json.loads(run_py(WRITER_SCRIPT, ["record-outline", "--output", str(wr_exp), "--stdin"], stdin_text="# 提纲\n- [F-001]\n").stdout)["outline_digest"]
        run_py(WRITER_SCRIPT, ["record-critic", "--output", str(wr_exp), "--stdin"], stdin_text=json.dumps({
            "outline_digest": od_e, "mode": "subagent", "blocking_count": 0, "revision_applied": False, "issues": [],
        }))
        body_i = "# 2026 汇报\n\n- 本人推进服务稳定性专项并把接口成功率提升至99.95% [F-001]。\n"
        chk_i = "- 已核对 [F-001]\n"
        hoff_i = "# PPT 摘要\n- 接口成功率 99.95% [F-001]\n"
        # Conflicting payload docx_theme rejected
        r_cfl_w = run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_exp), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od_e, "docx_theme": "swiss_monograph",
            "body_markdown": body_i, "checklist_markdown": chk_i, "ppt_handoff_markdown": hoff_i,
        }, ensure_ascii=False))
        assert "CONFLICTING_DOCX_THEME" in r_cfl_w.stderr
        # Null docx_theme rejected
        r_null_w = run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_exp), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od_e, "docx_theme": None,
            "body_markdown": body_i, "checklist_markdown": chk_i, "ppt_handoff_markdown": hoff_i,
        }, ensure_ascii=False))
        assert "INVALID_DOCX_THEME" in r_null_w.stderr

        # Explicit payload theme on auto workspace in prepare-audit, followed by omitted docx_theme in deliver
        od_a = json.loads(run_py(WRITER_SCRIPT, ["record-outline", "--output", str(wr_auto), "--stdin"], stdin_text="# 提纲\n- [F-001]\n").stdout)["outline_digest"]
        run_py(WRITER_SCRIPT, ["record-critic", "--output", str(wr_auto), "--stdin"], stdin_text=json.dumps({
            "outline_digest": od_a, "mode": "subagent", "blocking_count": 0, "revision_applied": False, "issues": [],
        }))
        aud_a = json.loads(run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_auto), "--stdin"], stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od_a, "docx_theme": "consulting_flagship",
            "body_markdown": body_i, "checklist_markdown": chk_i, "ppt_handoff_markdown": hoff_i,
        }, ensure_ascii=False)).stdout)
        assert aud_a["docx_theme_resolved"] == "consulting_flagship"
        # Mismatched theme in deliver triggers BUNDLE_DRIFTED
        r_drift = run_py(WRITER_SCRIPT, ["deliver", "--output", str(wr_auto), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od_a, "bundle_digest": aud_a["bundle_digest"],
            "docx_theme": "swiss_monograph", "export_formats": ["docx"],
            "body_markdown": body_i, "checklist_markdown": chk_i, "ppt_handoff_markdown": hoff_i,
        }, ensure_ascii=False))
        assert "BUNDLE_DRIFTED" in r_drift.stderr
        # Omitted docx_theme in deliver resolves cleanly to audit-bound consulting_flagship, AND raw .md preserves [F-001]
        deliv_a1 = json.loads(run_py(WRITER_SCRIPT, ["deliver", "--output", str(wr_auto), "--stdin"], stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od_a, "bundle_digest": aud_a["bundle_digest"],
            "export_formats": ["txt", "docx", "html"],
            "body_markdown": body_i, "checklist_markdown": chk_i, "ppt_handoff_markdown": hoff_i,
        }, ensure_ascii=False)).stdout)
        assert deliv_a1["docx_theme_resolved"] == "consulting_flagship" and deliv_a1["reused"] is False
        assert "[F-001]" in Path(deliv_a1["files"]["年终总结_终稿.md"]).read_text(encoding="utf-8")
        # Idempotent deliver with different export_formats order reuses release cleanly!
        deliv_a2 = json.loads(run_py(WRITER_SCRIPT, ["deliver", "--output", str(wr_auto), "--stdin"], stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od_a, "bundle_digest": aud_a["bundle_digest"],
            "export_formats": ["html", "docx", "txt"],
            "body_markdown": body_i, "checklist_markdown": chk_i, "ppt_handoff_markdown": hoff_i,
        }, ensure_ascii=False)).stdout)
        assert deliv_a2["reused"] is True and deliv_a2["release_id"] == deliv_a1["release_id"]

        # Genuine legacy state backfill check (pre-v3 writer_state.json missing docx_theme_requested/resolved/render_version)
        wr_leg = tmp_path / "wr_legacy"
        run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(org_ws), "--output", str(wr_leg)])
        od_l = json.loads(run_py(WRITER_SCRIPT, ["record-outline", "--output", str(wr_leg), "--stdin"], stdin_text="# 提纲\n- [F-001]\n").stdout)["outline_digest"]
        run_py(WRITER_SCRIPT, ["record-critic", "--output", str(wr_leg), "--stdin"], stdin_text=json.dumps({
            "outline_digest": od_l, "mode": "subagent", "blocking_count": 0, "revision_applied": False, "issues": [],
        }))
        st_leg_p = wr_leg / ".cache" / "writer_state.json"
        st_leg_d = json.loads(st_leg_p.read_text(encoding="utf-8"))
        for k_rm in ("docx_theme_requested", "docx_theme_resolved", "docx_render_version"):
            st_leg_d.pop(k_rm, None)
        wg_mod._safe_write_writer_cache(wr_leg, wg_mod.WRITER_STATE_REL, json.dumps(st_leg_d, ensure_ascii=False, indent=2), kind="writer_state")
        aud_l = json.loads(run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_leg), "--stdin"], stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od_l,
            "body_markdown": body_i, "checklist_markdown": chk_i, "ppt_handoff_markdown": hoff_i,
        }, ensure_ascii=False)).stdout)
        assert aud_l["docx_theme_resolved"] in ef.DOCX_FLAGSHIP_THEMES
        st_leg_after = json.loads(st_leg_p.read_text(encoding="utf-8"))
        assert st_leg_after["docx_theme_requested"] == "auto" and st_leg_after["docx_theme_resolved"] == aud_l["docx_theme_resolved"]
        assert st_leg_after["docx_render_version"] == ef.DOCX_RENDER_VERSION

        # Snapshot override attempt against explicit wr_exp MUST reject CONFLICTING_DOCX_THEME
        aud_e_ok = json.loads(run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_exp), "--stdin"], stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od_e,
            "body_markdown": body_i, "checklist_markdown": chk_i, "ppt_handoff_markdown": hoff_i,
        }, ensure_ascii=False)).stdout)
        snap_p = wr_exp / ".cache" / "writer_audit_snapshot.json"
        snap_cfl = json.loads(snap_p.read_text(encoding="utf-8"))
        snap_cfl["docx_theme_resolved"] = "consulting_flagship"
        wg_mod._safe_write_writer_cache(wr_exp, wg_mod.WRITER_AUDIT_REL, json.dumps(snap_cfl, ensure_ascii=False, indent=2), kind="writer_audit")
        r_snap_cfl = run_py(WRITER_SCRIPT, ["deliver", "--output", str(wr_exp), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od_e, "bundle_digest": aud_e_ok["bundle_digest"],
            "export_formats": ["docx"],
            "body_markdown": body_i, "checklist_markdown": chk_i, "ppt_handoff_markdown": hoff_i,
        }, ensure_ascii=False))
        assert "CONFLICTING_DOCX_THEME" in r_snap_cfl.stderr

        # Verify prose-only citation audit in prepare-audit ignores literals inside code blocks / multi-backtick code
        r_code_only = run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_exp), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od_e,
            "body_markdown": "# 总结\n\n```\n[F-001]\n```\n",
            "checklist_markdown": chk_i, "ppt_handoff_markdown": hoff_i,
        }, ensure_ascii=False))
        assert "ZERO_CITATIONS_IN_BODY" in r_code_only.stderr
        aud_code_ok = json.loads(run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_exp), "--stdin"], stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od_e,
            "body_markdown": "# 总结\n\n```python\n    ```\n[F-999]\n```\n\n推进服务稳定性专项 ``[F-999]`` 达标 [F-001]。\n",
            "checklist_markdown": chk_i, "ppt_handoff_markdown": hoff_i,
        }, ensure_ascii=False)).stdout)
        assert "docx_theme_resolved" in aud_code_ok

        # Template DOCX multi-run formatting, <w:br/>/<w:tab/> boundary, default-namespace XML & Chapter-2 heading attribution check
        import docx_template_engine as dte_mod  # noqa: E402
        mr_docx = tmp_path / "multi_run.docx"
        make_docx_custom(
            mr_docx,
            (
                '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>一、第一章</w:t></w:r></w:p>'
                '<w:p>'
                '<w:r><w:t xml:space="preserve">The </w:t></w:r>'
                '<w:r><w:rPr><w:b/></w:rPr><w:t>annual</w:t></w:r>'
                '<w:r><w:t xml:space="preserve"> report [F-001].</w:t></w:r>'
                '</w:p>'
                '<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>二、第二章 [F-013]</w:t></w:r></w:p>'
                '<w:p><w:r><w:t>成效 [F-</w:t></w:r><w:r><w:t>002] 达标</w:t></w:r></w:p>'
                '<w:p><w:r><w:t>[F-</w:t><w:br/><w:t>014]</w:t></w:r><w:r><w:t>[F-</w:t><w:tab/><w:t>015]</w:t></w:r></w:p>'
            ),
        )
        mr_migrated = dte_mod.migrate_docx_citations_to_traceability_appendix(mr_docx.read_bytes())
        with zipfile.ZipFile(io.BytesIO(mr_migrated), "r") as zfm:
            mr_root = ET.fromstring(zfm.read("word/document.xml"))
            w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
            mr_ps = list(mr_root.iter(f"{w_ns}p"))
            # Verify paragraph 2 preserves spaces & bold "annual" in its own <w:r>
            p2_runs = [(any(c.tag == f"{w_ns}rPr" and c.find(f"{w_ns}b") is not None for c in r), "".join(t.text or "" for t in r.iter(f"{w_ns}t"))) for r in mr_ps[1].findall(f"{w_ns}r")]
            assert p2_runs == [(False, "The "), (True, "annual"), (False, " report.")], f"Unexpected multi-run split: {p2_runs}"
            # Verify split-run paragraph 4 becomes "成效 达标" and <w:br/>/<w:tab/> split stays intact in paragraph 5
            p4_txt = "".join(t.text or "" for t in mr_ps[3].iter(f"{w_ns}t"))
            assert p4_txt == "成效 达标", f"Unexpected split-run text: {p4_txt!r}"
            p5_txt = "".join(t.text or "" for t in mr_ps[4].iter(f"{w_ns}t"))
            assert p5_txt == "[F-014][F-015]", f"Unexpected br/tab boundary merge: {p5_txt!r}"
            # Verify Heading 2 citation [F-013] went into Chapter 2, NOT Chapter 1
            mr_full_txt = "\n".join("".join(t.text or "" for t in p.iter(f"{w_ns}t")) for p in mr_ps)
            mr_app = mr_full_txt.split("事实依据索引 · FACT TRACEABILITY", 1)[1]
            assert "一、第一章：[F-001]" in mr_app
            assert "二、第二章：[F-013] · [F-002]" in mr_app
            assert "F-014" not in mr_app and "F-015" not in mr_app

        # Default-namespace WordprocessingML template (no xmlns:w) clones & migrates cleanly without unbound prefix
        defns_src = io.BytesIO()
        with zipfile.ZipFile(mr_docx, "r") as zin, zipfile.ZipFile(defns_src, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "word/document.xml":
                    zout.writestr(item, '<document xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><body><p><r><t>成效 [F-001]。</t></r></p></body></document>'.encode("utf-8"))
                else:
                    zout.writestr(item, zin.read(item.filename))
        defns_cloned, _ = dte_mod.apply_docx_plan_raw(defns_src.getvalue(), tmp_path / "defns.docx", {"edits": []})
        defns_migrated = dte_mod.migrate_docx_citations_to_traceability_appendix(defns_cloned)
        with zipfile.ZipFile(io.BytesIO(defns_migrated), "r") as zfd:
            droot = ET.fromstring(zfd.read("word/document.xml"))
            dtxt = "".join(t.text or "" for t in droot.iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t"))
            assert "成效。" in dtxt and "事实依据索引 · FACT TRACEABILITY" in dtxt and "[F-001]" in dtxt.split("事实依据索引 · FACT TRACEABILITY", 1)[1]

        # Restore wr_exp audit cleanly, then run state-backfill & legacy audit snapshot BUNDLE_AUDIT_STALE checks
        aud_e = aud_e_ok
        st_p = wr_exp / ".cache" / "writer_state.json"
        st_data = json.loads(st_p.read_text(encoding="utf-8"))
        st_data.pop("docx_theme_resolved", None)
        st_data.pop("docx_render_version", None)
        wg_mod._safe_write_writer_cache(wr_exp, wg_mod.WRITER_STATE_REL, json.dumps(st_data, ensure_ascii=False, indent=2), kind="writer_state")
        aud_e = json.loads(run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_exp), "--stdin"], stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od_e,
            "body_markdown": body_i, "checklist_markdown": chk_i, "ppt_handoff_markdown": hoff_i,
        }, ensure_ascii=False)).stdout)
        assert aud_e["docx_theme_resolved"] == "oriental_editorial"
        assert json.loads(st_p.read_text(encoding="utf-8"))["docx_theme_resolved"] == "oriental_editorial"
        # Repeat prepare-workspace on the same wr_auto workspace MUST reuse bound auto theme (0 new random rolls)
        with _mock.patch.object(wg_mod.exporter, "pick_random_docx_theme", side_effect=AssertionError("MUST_NOT_RE_ROLL_WORD")):
            prep_auto_repeat = _inproc_main(wg_mod, ["prepare-workspace", "--fact-store", str(org_ws), "--output", str(wr_auto)])
        assert prep_auto_repeat["docx_theme_resolved"] == prep_auto["docx_theme_resolved"]

        # Legacy audit snapshot docx_render_version -> deliver rejects BUNDLE_AUDIT_STALE
        snap_p = wr_exp / ".cache" / "writer_audit_snapshot.json"
        snap_d = json.loads(snap_p.read_text(encoding="utf-8"))
        snap_d["docx_render_version"] = "legacy_v0"
        wg_mod._safe_write_writer_cache(wr_exp, wg_mod.WRITER_AUDIT_REL, json.dumps(snap_d, ensure_ascii=False, indent=2), kind="writer_audit")
        r_stale = run_py(WRITER_SCRIPT, ["deliver", "--output", str(wr_exp), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od_e, "bundle_digest": aud_e["bundle_digest"],
            "export_formats": ["docx"],
            "body_markdown": body_i, "checklist_markdown": chk_i, "ppt_handoff_markdown": hoff_i,
        }, ensure_ascii=False))
        assert "BUNDLE_AUDIT_STALE" in r_stale.stderr

        # Tampered/unmanaged writer_audit_snapshot.json MUST be rejected by deliver (OVERWRITE_FORBIDDEN)
        snap_tamper = json.loads(snap_p.read_text(encoding="utf-8"))
        snap_tamper["docx_render_version"] = ef.DOCX_RENDER_VERSION
        snap_p.write_text(json.dumps(snap_tamper, ensure_ascii=False, indent=2), encoding="utf-8")
        r_tamper = run_py(WRITER_SCRIPT, ["deliver", "--output", str(wr_exp), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od_e, "bundle_digest": aud_e["bundle_digest"],
            "export_formats": ["docx"],
            "body_markdown": body_i, "checklist_markdown": chk_i, "ppt_handoff_markdown": hoff_i,
        }, ensure_ascii=False))
        assert "OVERWRITE_FORBIDDEN" in r_tamper.stderr

        # Template DOCX E2E mode: template with [F-<w:br/>099], [F-<w:tab/>098], link-code `]` [示例 `]` [F-997]](https://example.org),
        # and deleted footer table row [F-998] + fillable [F-001] slot MUST pass audit/deliver,
        # keep link/br/tab intact in body, skip deleted footer row, and put ONLY [F-001] into Fact Traceability!
        tpl_cite_docx = tmp_path / "tpl_cite.docx"
        make_docx_custom(
            tpl_cite_docx,
            (
                '<w:p><w:r><w:t>[F-</w:t><w:br/><w:t>099]</w:t></w:r><w:r><w:t>[F-</w:t><w:tab/><w:t>098]</w:t></w:r></w:p>'
                '<w:p><w:r><w:t>[示例 `]` [F-997]](https://example.org)</w:t></w:r></w:p>'
                '<w:p><w:r><w:t>【待补：核心工作完成情况】</w:t></w:r></w:p>'
            ),
        )
        # Inject footer with a deleted table row containing [F-998] into tpl_cite_docx
        with zipfile.ZipFile(tpl_cite_docx, "a", zipfile.ZIP_DEFLATED) as zfa:
            zfa.writestr(
                "word/footer1.xml",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>'
                '<w:tr><w:trPr><w:del w:id="1" w:author="Reviewer"/></w:trPr>'
                '<w:tc><w:p><w:r><w:t>删除记录 [F-998]</w:t></w:r></w:p></w:tc></w:tr>'
                '</w:tbl><w:p/></w:ftr>',
            )
        tpl_cite_sha = hashlib.sha256(tpl_cite_docx.read_bytes()).hexdigest()
        wr_tpl_cite = tmp_path / "wr_tpl_cite"
        prep_tc = json.loads(run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(org_ws), "--docx-template", str(tpl_cite_docx), "--output", str(wr_tpl_cite)]).stdout)
        insp_tc = json.loads(Path(prep_tc["docx_template"]["inspect_path"]).read_text(encoding="utf-8"))
        slot_id_tc = next(s["slot_id"] for s in insp_tc["slots"] if "核心工作完成情况" in json.dumps(s, ensure_ascii=False))
        od_tc = json.loads(run_py(WRITER_SCRIPT, ["record-outline", "--output", str(wr_tpl_cite), "--stdin"], stdin_text="# 提纲\n- [F-001]\n").stdout)["outline_digest"]
        run_py(WRITER_SCRIPT, ["record-critic", "--output", str(wr_tpl_cite), "--stdin"], stdin_text=json.dumps({
            "outline_digest": od_tc, "mode": "subagent", "blocking_count": 0, "revision_applied": False, "issues": [],
        }))
        tc_plan = {"expected_template_sha256": tpl_cite_sha, "edits": [{"slot_id": slot_id_tc, "value": "推进接口稳定性专项达到99.95% [F-001]。"}]}
        aud_tc = json.loads(run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_tpl_cite), "--stdin"], stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od_tc, "docx_template_plan": tc_plan,
            "body_markdown": body_i, "checklist_markdown": chk_i, "ppt_handoff_markdown": hoff_i,
        }, ensure_ascii=False)).stdout)
        deliv_tc = json.loads(run_py(WRITER_SCRIPT, ["deliver", "--output", str(wr_tpl_cite), "--stdin"], stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od_tc, "bundle_digest": aud_tc["bundle_digest"], "docx_template_plan": tc_plan,
            "body_markdown": body_i, "checklist_markdown": chk_i, "ppt_handoff_markdown": hoff_i,
        }, ensure_ascii=False)).stdout)
        with zipfile.ZipFile(deliv_tc["files"]["年终总结_终稿.docx"], "r") as zft:
            tc_doc_txt = "".join(t.text or "" for t in ET.fromstring(zft.read("word/document.xml")).iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t"))
            tc_ftr_txt = zft.read("word/footer1.xml").decode("utf-8")
        assert "事实依据索引 · FACT TRACEABILITY" in tc_doc_txt
        tc_main, tc_app = tc_doc_txt.split("事实依据索引 · FACT TRACEABILITY", 1)
        assert "[F-099][F-098]" in tc_main and "[示例 `]` [F-997]](https://example.org)" in tc_main and "[F-001]" not in tc_main
        assert "[F-001]" in tc_app and "F-099" not in tc_app and "F-098" not in tc_app and "F-997" not in tc_app and "F-998" not in tc_app
        assert "删除记录 [F-998]" in tc_ftr_txt
        assert hashlib.sha256(tpl_cite_docx.read_bytes()).hexdigest() == tpl_cite_sha

        # 3b. PDF reuse mock test via writer_guard._cmd_deliver (verifies pdf_source_html_sha256 skips re-render)
        wr_pdf = tmp_path / "wr_pdf"
        run_py(WRITER_SCRIPT, ["prepare-workspace", "--fact-store", str(org_ws), "--output", str(wr_pdf), "--docx-theme", "swiss_monograph"])
        od_p = json.loads(run_py(WRITER_SCRIPT, ["record-outline", "--output", str(wr_pdf), "--stdin"], stdin_text="# 提纲\n- [F-001]\n").stdout)["outline_digest"]
        run_py(WRITER_SCRIPT, ["record-critic", "--output", str(wr_pdf), "--stdin"], stdin_text=json.dumps({
            "outline_digest": od_p, "mode": "subagent", "blocking_count": 0, "revision_applied": False, "issues": [],
        }))
        aud_p = json.loads(run_py(WRITER_SCRIPT, ["prepare-audit", "--output", str(wr_pdf), "--stdin"], stdin_text=json.dumps({
            "doc_kind": "final", "outline_digest": od_p,
            "body_markdown": body_i, "checklist_markdown": chk_i, "ppt_handoff_markdown": hoff_i,
        }, ensure_ascii=False)).stdout)
        pdf_calls = []
        import uuid as _uuid_mod
        def _fake_pdf(*args, **kwargs):
            pdf_calls.append(kwargs.get("html_bytes", b""))
            return b"%PDF-1.4\n" + _uuid_mod.uuid4().hex.encode("ascii") + b"\n%%EOF\n"
        with _mock.patch.object(wg_mod.exporter, "render_pdf_bytes", side_effect=_fake_pdf):
            p_in = json.dumps({
                "doc_kind": "final", "outline_digest": od_p, "bundle_digest": aud_p["bundle_digest"],
                "export_formats": ["pdf"],
                "body_markdown": body_i, "checklist_markdown": chk_i, "ppt_handoff_markdown": hoff_i,
            }, ensure_ascii=False)
            out1 = _inproc_main(wg_mod, ["deliver", "--output", str(wr_pdf), "--stdin"], stdin_text=p_in)
            assert out1["reused"] is False and len(pdf_calls) == 1
            out2 = _inproc_main(wg_mod, ["deliver", "--output", str(wr_pdf), "--stdin"], stdin_text=p_in)
            assert out2["reused"] is True and len(pdf_calls) == 1
            assert Path(out2["files"]["年终总结_终稿.pdf"]).read_bytes() == Path(out1["files"]["年终总结_终稿.pdf"]).read_bytes()

        # 3c. PPT random 3-theme binding, conflict, invalid/null, omitted deck.theme propagation, 0 random calls on explicit
        ppt_auto = tmp_path / "ppt_auto"
        p_prep = json.loads(run_py(PPT_GUARD_SCRIPT, ["prepare-workspace", "--writer-dir", str(wr_auto), "--output", str(ppt_auto)]).stdout)
        assert p_prep["theme_requested"] == "auto" and p_prep["theme_resolved"] in pb_mod.FLAGSHIP_THEMES
        r_inv_p = run_py(PPT_GUARD_SCRIPT, ["prepare-workspace", "--writer-dir", str(wr_auto), "--output", str(tmp_path / "ppt_bad"), "--theme", "bad_thm"], expect_ok=False)
        assert "INVALID_PPT_THEME" in r_inv_p.stderr
        r_null_p = run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_auto), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "theme": None, "meta": {"title": "Null Theme", "doc_kind": "final"},
            "slides": [{"layout": "cover", "title": "封面", "citations": ["F-001"]}],
        }, ensure_ascii=False))
        assert "INVALID_PPT_THEME" in r_null_p.stderr
        p_built = json.loads(run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_auto), "--stdin"], stdin_text=json.dumps({
            "meta": {"title": "Auto PPT", "doc_kind": "final"},
            "slides": [{"layout": "cover", "title": "年度汇报 [F-001]", "citations": ["F-001"]}],
        }, ensure_ascii=False)).stdout)
        assert p_built["theme"] == p_prep["theme_resolved"]
        assert json.loads((Path(p_built["files"]["年终述职汇报.pptx"]).parent / "deck.json").read_text(encoding="utf-8"))["theme"] == p_prep["theme_resolved"]
        assert p_prep["theme_resolved"] in Path(p_built["files"]["述职演示_演讲者预览.html"]).read_text(encoding="utf-8")

        # Equivalent PPT auto inputs ("theme": "auto" as first key vs omitted theme) MUST reuse the exact release (reused=True)!
        p_built_eq = json.loads(run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_auto), "--stdin"], stdin_text=json.dumps({
            "theme": "auto",
            "meta": {"title": "Auto PPT", "doc_kind": "final"},
            "slides": [{"layout": "cover", "title": "年度汇报 [F-001]", "citations": ["F-001"]}],
        }, ensure_ascii=False)).stdout)
        assert p_built_eq["reused"] is True and p_built_eq["release_id"] == p_built["release_id"]

        # Repeat prepare-workspace on the same ppt_auto MUST reuse bound auto theme (0 new random rolls)
        with _mock.patch.object(pg_mod.builder, "pick_random_flagship_theme", side_effect=AssertionError("MUST_NOT_RE_ROLL_PPT")):
            p_prep_rep = _inproc_main(pg_mod, ["prepare-workspace", "--writer-dir", str(wr_auto), "--output", str(ppt_auto)])
        assert p_prep_rep["theme_resolved"] == p_prep["theme_resolved"]

        # Legacy PPT state (missing theme_requested) backfills once under lock & persists resolved flagship theme
        ppt_leg = tmp_path / "ppt_legacy"
        run_py(PPT_GUARD_SCRIPT, ["prepare-workspace", "--writer-dir", str(wr_auto), "--output", str(ppt_leg)])
        pst_p = ppt_leg / ".cache" / "ppt_state.json"
        pst_data = json.loads(pst_p.read_text(encoding="utf-8"))
        pst_data.pop("theme_requested", None)
        pst_data.pop("theme_resolved", None)
        reg_leg = pg_mod.wg.load_managed_registry(ppt_leg)
        pg_mod.wg.write_managed_file(ppt_leg, pg_mod.PPT_STATE_REL, json.dumps(pst_data, ensure_ascii=False, indent=2), kind="ppt_state", reg=reg_leg, allow_existing_managed=True)
        leg_built = json.loads(run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_leg), "--stdin"], stdin_text=json.dumps({
            "meta": {"title": "Legacy PPT", "doc_kind": "final"},
            "slides": [{"layout": "cover", "title": "Legacy [F-001]", "citations": ["F-001"]}],
        }, ensure_ascii=False)).stdout)
        assert leg_built["theme"] in pb_mod.FLAGSHIP_THEMES
        pst_after = json.loads(pst_p.read_text(encoding="utf-8"))
        assert pst_after["theme_requested"] == "auto" and pst_after["theme_resolved"] == leg_built["theme"]

        ppt_exp = tmp_path / "ppt_exp"
        with _mock.patch.object(pg_mod.builder, "pick_random_flagship_theme", side_effect=AssertionError("MUST_NOT_PICK_RANDOM_PPT")):
            p_exp_prep = _inproc_main(pg_mod, ["prepare-workspace", "--writer-dir", str(wr_auto), "--output", str(ppt_exp), "--theme", "dashi_cobalt_magazine"])
        assert p_exp_prep["theme_resolved"] == "dashi_cobalt_magazine"
        r_cfl_p = run_py(PPT_GUARD_SCRIPT, ["build-and-deliver", "--output", str(ppt_exp), "--stdin"], expect_ok=False, stdin_text=json.dumps({
            "theme": "dashi_atlas_dark", "meta": {"title": "Conflict", "doc_kind": "final"},
            "slides": [{"layout": "cover", "title": "冲突", "citations": ["F-001"]}],
        }, ensure_ascii=False))
        assert "CONFLICTING_PPT_THEME" in r_cfl_p.stderr

    print("  PASS: All Part I editorial Word v3.1, random 3-theme, conservation, citation isolation, and PDF reuse tests passed.")


def main() -> int:
    part_a_skill_specs()
    part_b_contract_and_security()
    part_c_redline_and_thresholds()
    part_d_safety_isolation_and_compliance()
    part_e_v2_capabilities_and_ppt()
    part_f_template_engines()
    part_g_auto_material_roles_and_stage_timeline()
    part_h_packaging_and_universal_installer()
    part_i_editorial_word_and_random_themes()
    print("\nALL DETERMINISTIC VALIDATION CHECKS PASSED.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
