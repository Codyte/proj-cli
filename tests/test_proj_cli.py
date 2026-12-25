"""Unit tests for proj-cli (offline, synthetic TemporaryDirectory fixtures only)."""

from __future__ import annotations

import io
import json
import os
import shutil
import sys
import tempfile
import threading
import unittest
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from contextlib import redirect_stdout
from pathlib import Path
from typing import Dict, List
from unittest.mock import patch
from xml.sax.saxutils import escape

import pymupdf

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))

from proj_cli.area import trace_area  # noqa: E402
from proj_cli.bom import _extract_lc_codes_from_xlsx, audit_bom, classify_material_family, parse_memorial  # noqa: E402
from proj_cli.cli import main as cli_main  # noqa: E402
from proj_cli.db import connect_db, index_project  # noqa: E402
from proj_cli.extractors import extract_pdf  # noqa: E402
from proj_cli.paths import long_path, parse_doc_metadata, strip_long_path  # noqa: E402
from proj_cli.profiles import (  # noqa: E402
    classify_doc_role,
    decode_tag_meaning,
    detect_profile,
    extract_doc_title,
    load_profile,
    normalize_tag_key,
)
from proj_cli.quantities import (  # noqa: E402
    aggregate_quantities,
    extract_lc_quantities_from_xlsx,
    extract_quant_xlsx_quantities,
    extract_typical_quantities_from_annots,
)
from proj_cli.report import _match_code_strict, build_report_model, generate_report  # noqa: E402
from proj_cli.server import create_report_server, is_path_allowed, resolve_report_target  # noqa: E402


def _col_name(idx: int) -> str:
    name = ""
    n = idx + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        name = chr(65 + rem) + name
    return name


def _make_xlsx(path: Path, sheets: Dict[str, List[List[str]]]) -> None:
    """Create a minimal valid .xlsx zip archive using inline strings."""
    path.parent.mkdir(parents=True, exist_ok=True)
    sheet_names = list(sheets.keys())

    content_types_overrides = "".join(
        f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        for i in range(1, len(sheet_names) + 1)
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        f"{content_types_overrides}"
        "</Types>"
    )

    root_rels = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/>'
        "</Relationships>"
    )

    wb_sheets = "".join(
        f'<sheet name="{escape(name)}" sheetId="{i}" r:id="rId{i}"/>'
        for i, name in enumerate(sheet_names, start=1)
    )
    workbook = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f"<sheets>{wb_sheets}</sheets>"
        "</workbook>"
    )

    wb_rels_items = "".join(
        f'<Relationship Id="rId{i}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        f'Target="worksheets/sheet{i}.xml"/>'
        for i in range(1, len(sheet_names) + 1)
    )
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f"{wb_rels_items}"
        "</Relationships>"
    )

    with zipfile.ZipFile(long_path(path), "w", compression=zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types)
        z.writestr("_rels/.rels", root_rels)
        z.writestr("xl/workbook.xml", workbook)
        z.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        for i, sname in enumerate(sheet_names, start=1):
            rows_xml = []
            for rnum, row in enumerate(sheets[sname], start=1):
                cells_xml = []
                for cidx, val in enumerate(row):
                    if val == "":
                        continue
                    cref = f"{_col_name(cidx)}{rnum}"
                    cells_xml.append(
                        f'<c r="{cref}" t="inlineStr"><is><t>{escape(val)}</t></is></c>'
                    )
                rows_xml.append(f'<row r="{rnum}">{"".join(cells_xml)}</row>')
            ws_xml = (
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                f'<sheetData>{"".join(rows_xml)}</sheetData>'
                "</worksheet>"
            )
            z.writestr(f"xl/worksheets/sheet{i}.xml", ws_xml)


def _make_pdf(path: Path, pages: List[str], annots_page1: List[str] | None = None) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    doc = pymupdf.open()
    try:
        for i, text in enumerate(pages):
            page = doc.new_page(width=600, height=400)
            page.insert_text((40, 60), text, fontsize=11)
            if i == 0 and annots_page1:
                for j, atxt in enumerate(annots_page1):
                    rect = pymupdf.Rect(40, 120 + j * 30, 260, 140 + j * 30)
                    page.add_freetext_annot(rect, atxt)
        doc.save(long_path(path))
    finally:
        doc.close()


def _run_cli(argv: List[str]) -> tuple[int, Dict]:
    buf = io.StringIO()
    with redirect_stdout(buf):
        rc = cli_main(argv)
    return rc, json.loads(buf.getvalue().strip())


class TestPaths(unittest.TestCase):
    def test_parse_doc_metadata_revisions_and_old(self) -> None:
        m_a = parse_doc_metadata(r"01 - Docs\EMISSAO-A\&PR-J-ZC 8003_Rev.0.pdf")
        m_b = parse_doc_metadata(r"01 - Docs\EMISSAO-B\Recebidos_OneDrive\&PR-J-ZC 8003_Rev.1.pdf")
        m_old = parse_doc_metadata(r"01 - Docs\_old\&PR-J-ZC 8003_Rev.2.pdf")

        self.assertEqual(m_a["doc_code"], "&PR-J-ZC 8003")
        self.assertEqual(m_a["emissao"], "EMISSAO-A")
        self.assertEqual(m_a["emissao_rank"], 10)
        self.assertEqual(m_a["rev_num"], 0.0)
        self.assertEqual(m_a["is_old"], 0)

        self.assertEqual(m_b["emissao"], "EMISSAO-B")
        self.assertEqual(m_b["emissao_rank"], 20)
        self.assertEqual(m_b["rev_num"], 1.0)
        self.assertEqual(m_b["source_rank"], 3)
        self.assertGreater(m_b["emissao_rank"], m_a["emissao_rank"])

        self.assertEqual(m_old["rev_num"], 2.0)
        self.assertEqual(m_old["is_old"], 1)

    def test_long_path_and_strip_roundtrip(self) -> None:
        raw = os.path.abspath("sample_dir/sub_file.pdf")
        lp = long_path(raw)
        if os.name == "nt":
            self.assertTrue(lp.startswith("\\\\?\\"))
        self.assertEqual(strip_long_path(lp), raw)
        self.assertEqual(strip_long_path("\\\\?\\UNC\\server\\share\\file.pdf"), "\\\\server\\share\\file.pdf")


class TestBomAndDittoScopeFiltering(unittest.TestCase):
    def test_ditto_scope_and_boilerplate_filtering(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            memorial = root / "&PR-E-LB 9002_Rev.0.xlsx"
            _make_xlsx(
                memorial,
                {
                    "CAPA": [["Memorial Cover"]],
                    "Lista": [
                        ["ITEM", "AGRUPAMENTO", "CÓD. ENG.", "DESCRIÇÃO"],
                        ["1", "Instrumentação", "CBL-001", "Cabo instrumentacao 1 par 1.5mm2"],
                        ["2", "Elétrica", "CBL-002", "Cabo potencia 3x4mm2"],
                    ],
                },
            )

            lc = root / "INSTRUMENTACAO" / "&PR-J-LC 8001_Rev.0.xlsx"
            _make_xlsx(
                lc,
                {
                    "Cabos": [
                        ["TAG", "COD. ENG."],
                        ["PIT-101", "CBL-001"],
                        ["PIT-102", '"'],
                        ["PIT-103", "”"],
                        ["FIT-201", "CBL-999"],
                        ["FIT-202", '""'],
                        ["SKID-01", "BY SKID SUPPLIER"],
                        ["SKID-02", '"'],
                        ["CON-01", "Site Contractor"],
                        ["PNL-01", "BY PANEL SUPPLIER"],
                        ["INS-01", "INSTRUMENT SUPPLIER"],
                        ["VEN-01", "BY VENDOR"],
                        ["CLI-01", "Client"],
                        ["LND-01", "OWNER"],
                        ["OWN-01", "BY CLIENT"],
                        ["B-01", "IFC"],
                        ["B-02", "IFQ"],
                        ["B-03", "ISSUE"],
                        ["B-04", "GRAND TOTAL"],
                        ["B-05", "TOTAL"],
                        ["B-06", "SUBTOTAL"],
                        ["B-07", "-"],
                        ["B-08", "---"],
                        ["B-09", "N/A"],
                        ["B-10", "NA"],
                        ["B-11", "TBD"],
                        ["B-12", "REV"],
                        ["B-13", "SHEET"],
                    ]
                },
            )

            counts, samples, scope_labels = _extract_lc_codes_from_xlsx(str(lc))
            self.assertEqual(counts, {"CBL-001": 3, "CBL-999": 2})
            self.assertEqual(samples["CBL-001"], ["PIT-101", "PIT-102", "PIT-103"])
            self.assertEqual(
                scope_labels,
                {
                    "BY SKID SUPPLIER": 2,
                    "SITE CONTRACTOR": 1,
                    "BY PANEL SUPPLIER": 1,
                    "INSTRUMENT SUPPLIER": 1,
                    "BY VENDOR": 1,
                    "CLIENT": 1,
                    "OWNER": 1,
                    "BY CLIENT": 1,
                },
            )

            # End-to-end: bom parse, index_project, bom audit (API + CLI)
            parsed = parse_memorial(str(memorial))
            self.assertEqual(parsed["totalItems"], 2)
            self.assertEqual(parsed["uniqueCodes"], 2)

            db_path = root / ".proj-index.sqlite"
            index_project(str(root), str(db_path), workers=1)

            conn = connect_db(str(db_path))
            try:
                audit = audit_bom(conn, str(memorial))
            finally:
                conn.close()

            self.assertEqual(audit["summary"]["lcCodesMatchedInMemorial"], 1)
            self.assertEqual(audit["summary"]["lcCodesMissingFromMemorial"], 1)
            self.assertEqual(audit["matchedInLCs"][0]["codigo"], "CBL-001")
            self.assertEqual(audit["matchedInLCs"][0]["occurrences"], 3)
            self.assertEqual(audit["missingFromMemorial"][0]["codigo"], "CBL-999")
            self.assertEqual(audit["missingFromMemorial"][0]["occurrences"], 2)
            self.assertEqual(audit["scopeLabels"]["BY SKID SUPPLIER"], 2)
            self.assertEqual(audit["scopeLabels"]["OWNER"], 1)

            rc_bp, out_bp = _run_cli(["bom", "parse", str(memorial), "--filter", "CBL-002"])
            self.assertEqual(rc_bp, 0)
            self.assertEqual(out_bp["data"]["filteredCount"], 1)

            rc_ba, out_ba = _run_cli(["bom", "audit", str(memorial), "--dir", str(root)])
            self.assertEqual(rc_ba, 0)
            self.assertIn("scopeLabels", out_ba["data"])
            self.assertEqual(out_ba["data"]["summary"]["lcCodesMissingFromMemorial"], 1)


class TestIndexSearchTagAndArea(unittest.TestCase):
    def test_index_dedup_latest_search_tag_and_area(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)

            # Revision A (older) and _old (highest rev number, but ignored as obsolete)
            zc_a = root / "EMISSAO-A" / "&PR-J-ZC 8003_Rev.0.pdf"
            _make_pdf(zc_a, ["Old layout PIT-101"])

            zc_old = root / "_old" / "&PR-J-ZC 8003_Rev.9.pdf"
            _make_pdf(zc_old, ["Obsolete layout PIT-101"])

            # Latest revision B (with SHX-like annotation + missing doc ref &PR-J-LB 8001 + existing &PR-J-LC 8001)
            zc_b = root / "EMISSAO-B" / "Recebidos_OneDrive" / "&PR-J-ZC 8003_Rev.1.pdf"
            _make_pdf(
                zc_b,
                ["Area 8003 Layout See &PR-J-LC 8001 and &PR-J-LB 8001"],
                annots_page1=["PIT-101", "CSUV101A", "JB-101"],
            )

            # Exact byte-for-byte duplicate mirror of zc_b under a different path (tests sha256 dedup)
            zc_dup = root / "Mirror" / "&PR-J-ZC 8003_Rev.1.pdf"
            zc_dup.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(zc_b, zc_dup)

            # Cable list LC 8001 referencing PIT-101 and CSUV101A
            lc_8001 = root / "EMISSAO-B" / "&PR-J-LC 8001_Rev.0.xlsx"
            _make_xlsx(
                lc_8001,
                {
                    "Lista": [
                        ["TAG", "CABO", "COD. ENG."],
                        ["PIT-101", "CSUV101A", "CBL-001"],
                        ["JB-101", "MCSP8003A", "CBL-002"],
                    ]
                },
            )

            db_path = root / ".proj-index.sqlite"
            stats = index_project(str(root), str(db_path), workers=1)

            # 5 files total, 4 unique hashes (zc_b == zc_dup)
            self.assertEqual(stats["totalFiles"], 5)
            self.assertEqual(stats["uniqueHashes"], 4)
            # Only 2 latest files: zc_b (Recebidos_OneDrive beats Mirror) and lc_8001
            self.assertEqual(stats["latestFiles"], 2)

            # Verify search finds latest and respects --all-revs
            rc_s1, out_s1 = _run_cli(["search", "Obsolete layout", "--dir", str(root)])
            self.assertEqual(rc_s1, 0)
            self.assertEqual(out_s1["data"]["shown"], 0)

            rc_s2, out_s2 = _run_cli(["search", "Obsolete layout", "--dir", str(root), "--all-revs"])
            self.assertEqual(rc_s2, 0)
            self.assertEqual(out_s2["data"]["shown"], 1)

            # Verify tag cross-doc trace for PIT-101
            rc_t, out_t = _run_cli(["tag", "PIT-101", "--dir", str(root)])
            self.assertEqual(rc_t, 0)
            self.assertEqual(out_t["data"]["filesMatched"], 2)

            # Verify trace_area API + missing doc_ref detection
            conn = connect_db(str(db_path))
            try:
                res = trace_area(conn, "8003")
                fallback = trace_area(conn, "PIT-101")
            finally:
                conn.close()

            self.assertEqual(res["matchedBy"], "path_or_doc_code")
            self.assertEqual(res["summary"]["matchedFilesCount"], 1)
            self.assertEqual(res["matchedFiles"][0]["doc_code"], "&PR-J-ZC 8003")

            tags_by_name = {t["tag"]: t for t in res["tags"]}
            self.assertIn("PIT-101", tags_by_name)
            self.assertIn("CSUV101A", tags_by_name)
            self.assertIn("JB-101", tags_by_name)
            self.assertEqual(tags_by_name["PIT-101"]["otherDocCount"], 1)
            self.assertEqual(tags_by_name["PIT-101"]["otherDocs"][0]["doc_code"], "&PR-J-LC 8001")

            self.assertIn("&PR-J-LB 8001", res["missingDocRefs"])
            refs_by_code = {d["docRef"]: d for d in res["docRefs"]}
            self.assertTrue(refs_by_code["&PR-J-LC 8001"]["present"])
            self.assertEqual(len(refs_by_code["&PR-J-LC 8001"]["latestFiles"]), 1)
            self.assertFalse(refs_by_code["&PR-J-LB 8001"]["present"])
            self.assertEqual(refs_by_code["&PR-J-LB 8001"]["latestFiles"], [])

            # Fallback entity match when target doesn't match path/doc_code
            self.assertEqual(fallback["matchedBy"], "entity")
            self.assertEqual(fallback["summary"]["matchedFilesCount"], 2)

            # Verify CLI `proj area`
            rc_a, out_a = _run_cli(["area", "8003", "--dir", str(root), "--latest", "--limit", "50"])
            self.assertEqual(rc_a, 0)
            self.assertEqual(out_a["verb"], "area")
            self.assertIn("&PR-J-LB 8001", out_a["data"]["missingDocRefs"])


class TestProfilesAndReport(unittest.TestCase):
    def test_classify_doc_role_and_detect_profile(self) -> None:
        iec = load_profile("iec-61355")
        isa = load_profile("isa-5.1")
        generic = load_profile("generic")

        self.assertEqual(classify_doc_role("01/&PR-E-LB 9002_Rev.0.xlsm", "&PR-E-LB 9002", ".xlsm", iec), "catalog")
        self.assertEqual(classify_doc_role("02/Lista de Materiais.xlsx", None, ".xlsx", generic), "catalog")
        self.assertEqual(classify_doc_role("02/&PR-J-LC 8001.xlsx", "&PR-J-LC 8001", ".xlsx", iec), "cable_list")
        self.assertEqual(classify_doc_role("02/Planta_Baixa_Area1.pdf", None, ".pdf", generic), "layout")
        self.assertEqual(classify_doc_role("02/&PR-J-ZC 8003.pdf", "&PR-J-ZC 8003", ".pdf", iec), "layout")
        self.assertEqual(classify_doc_role("02/&PR-J-ZH 8005.pdf", "&PR-J-ZH 8005", ".pdf", iec), "typical")
        self.assertEqual(classify_doc_role("02/&PR-P-FP 1001_PID.pdf", "&PR-P-FP 1001", ".pdf", iec), "pid")
        self.assertEqual(classify_doc_role("05/Folha de Dados PT.pdf", None, ".pdf", generic), "datasheet")
        self.assertEqual(classify_doc_role("03/Cotacao_SOV_Rev0.xlsx", None, ".xlsx", generic), "quotation")
        self.assertEqual(classify_doc_role("02/&PR-E-SD 7001 Memorial Descritivo.pdf", "&PR-E-SD 7001", ".pdf", iec), "spec")
        self.assertEqual(classify_doc_role("01/ISA-5.1_IO_LIST.xlsx", None, ".xlsx", isa), "catalog")
        self.assertEqual(classify_doc_role("02/LOOP-TYP-01.pdf", None, ".pdf", isa), "typical")
        self.assertEqual(classify_doc_role("03/DS-PIT-101.pdf", None, ".pdf", isa), "datasheet")
        # Portuguese "bomba" (pump) must NOT match \bbom\b catalog keyword
        self.assertEqual(classify_doc_role("05/Manual_Bomba_Centrifuga.pdf", None, ".pdf", generic), "datasheet")
        self.assertEqual(classify_doc_role("06/Foto_Campo_01.pdf", None, ".pdf", generic), "other")

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            db_path = root / "test.sqlite"
            conn = connect_db(str(db_path))
            try:
                self.assertEqual(detect_profile(conn), "generic")
                for i in range(3):
                    conn.execute(
                        "INSERT INTO files(rel_path, ext, size, mtime, sha256, doc_code) VALUES (?,?,?,?,?,?)",
                        (f"f{i}.pdf", ".pdf", 10, 1.0, f"sha{i}", f"&PR-J-ZC 800{i}"),
                    )
                conn.commit()
                self.assertEqual(detect_profile(conn), "iec-61355")

                # Custom JSON profile loading
                prof_file = root / "custom_profile.json"
                prof_file.write_text(
                    json.dumps({"name": "custom-plant", "roleKeywords": {"pid": ["fluxo_custom"]}}),
                    encoding="utf-8",
                )
                custom = load_profile(str(prof_file), conn)
                self.assertEqual(custom["name"], "custom-plant")
                self.assertEqual(classify_doc_role("drawings/fluxo_custom_01.pdf", None, ".pdf", custom), "pid")
            finally:
                conn.close()

    def test_build_model_and_generate_all_formats(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            # 1. Memorial (catalog)
            mem = root / "01 - Docs" / "&PR-E-LB 9002_Rev.0.xlsx"
            _make_xlsx(
                mem,
                {
                    "Lista": [
                        ["ITEM", "AGRUPAMENTO", "CÓD. ENG.", "DESCRIÇÃO"],
                        ["1", "Instrumentação", "CBL-001", "Cabo 1 par 1.5mm2"],
                        ["2", "Instrumentação", "CBL-001", "Duplicado proposital"],
                        ["3", "Instrumentação", "CBL-UNUSED", "Cabo reserva nao usado"],
                    ]
                },
            )
            # 2. Cable list (LC)
            lc = root / "02 - Inst" / "&PR-J-LC 8001_Rev.0.xlsx"
            _make_xlsx(
                lc,
                {
                    "Cabos": [
                        ["TAG", "COD. ENG."],
                        ["PIT-101", "CBL-001"],
                        ["PIT-102", '"'],
                        ["FIT-201", "CBL-MISSING"],
                        ["SKID-01", "BY SKID SUPPLIER"],
                    ]
                },
            )
            # 3. Layout (ZC) citing existing &PR-J-LC 8001, missing &PR-J-ZK 8009, and orphan tag TIT-999
            zc = root / "02 - Inst" / "&PR-J-ZC 8003_Rev.0.pdf"
            _make_pdf(zc, ["Planta Inst See &PR-J-LC 8001 and &PR-J-ZK 8009 PIT-101 TIT-999"])
            # 4. Typical (ZH) linking PIT-101
            zh = root / "02 - Inst" / "&PR-J-ZH 8005_Rev.0.pdf"
            _make_pdf(zh, ["Tipico montagem PIT-101"])

            db_path = root / ".proj-index.sqlite"
            index_project(str(root), str(db_path), workers=1)

            conn = connect_db(str(db_path))
            try:
                model = build_report_model(conn, profile_name="auto", scope="02 - Inst")
                self.assertEqual(model["meta"]["profileUsed"], "iec-61355")
                self.assertEqual(model["catalogAudit"]["summary"]["lcCodesMatchedInMemorial"], 1)
                self.assertEqual(model["catalogAudit"]["summary"]["lcCodesMissingFromMemorial"], 1)
                self.assertEqual(model["inventory"]["missingDocRefs"][0]["docRef"], "&PR-J-ZK 8009")

                trace_by_tag = {t["tag"]: t for t in model["traceMatrix"]}
                self.assertEqual(trace_by_tag["PIT-101"]["status"], "OK")
                self.assertEqual(trace_by_tag["TIT-999"]["status"], "LAYOUT_ONLY")

                severities = [f["severity"] for f in model["findings"]]
                self.assertIn("CRITICAL", severities)
                self.assertIn("HIGH", severities)
                self.assertIn("MEDIUM", severities)
                self.assertIn("INFO", severities)

                out_dir = root / "out_reports"
                res = generate_report(conn, str(out_dir), formats=("md", "csv", "html", "json"), scope="02 - Inst")
                self.assertEqual(len(res["writtenFiles"]), 8)
            finally:
                conn.close()

            # Verify all 8 files exist & contain expected content
            expected_files = [
                "report_model.json",
                "report.md",
                "trace_matrix.csv",
                "bom_audit.csv",
                "findings.csv",
                "bom_full_validation.csv",
                "bom_quantified.csv",
                "report.html",
            ]
            for fn in expected_files:
                fp = out_dir / fn
                self.assertTrue(fp.is_file(), f"Missing generated file: {fn}")

            # Verify UTF-8 BOM on CSVs for Excel PT-BR compatibility
            for csv_name in (
                "trace_matrix.csv",
                "bom_audit.csv",
                "findings.csv",
                "bom_full_validation.csv",
                "bom_quantified.csv",
            ):
                raw_bytes = (out_dir / csv_name).read_bytes()
                self.assertTrue(raw_bytes.startswith(b"\xef\xbb\xbf"), f"{csv_name} missing UTF-8 BOM")

            md_text = (out_dir / "report.md").read_text(encoding="utf-8")
            self.assertIn("CBL-MISSING", md_text)
            self.assertIn("&PR-J-ZK 8009", md_text)
            self.assertIn("BY SKID SUPPLIER", md_text)

            html_text = (out_dir / "report.html").read_text(encoding="utf-8")
            self.assertIn('id="report-data"', html_text)
            self.assertIn("CBL-MISSING", html_text)
            self.assertNotIn("https://", html_text)

            # Verify CLI `proj report <dir>` with default out-dir
            rc_rep, out_rep = _run_cli(["report", str(root), "--scope", "02 - Inst"])
            self.assertEqual(rc_rep, 0)
            self.assertEqual(out_rep["verb"], "report")
            self.assertEqual(out_rep["data"]["profileUsed"], "iec-61355")
            self.assertTrue((root / ".proj-reports" / "02_-_Inst" / "report.html").is_file())

    def test_tag_normalization_isa_decode_doc_title_and_with_crops(self) -> None:
        self.assertEqual(normalize_tag_key("ES-101"), "ES101")
        self.assertEqual(normalize_tag_key(" es_101 "), "ES101")
        self.assertEqual(decode_tag_meaning("FIT-101"), "Transmissor Indicador de Vazão")
        self.assertEqual(decode_tag_meaning("PIT-202"), "Transmissor de Pressão")
        self.assertEqual(decode_tag_meaning("ES-101"), "Eletrocentro / Subestação / Trafo")
        self.assertEqual(decode_tag_meaning("XV-301"), "Válvula")
        self.assertEqual(decode_tag_meaning("UNKNOWN99"), "Instrumento / Equipamento")

        self.assertEqual(
            extract_doc_title(
                r"02\&PR-J-ZC 8005_Rev.0 - PLANTA INSTRUMENTAÇÃO AREA 200.pdf",
                "&PR-J-ZC 8005",
            ),
            "PLANTA INSTRUMENTAÇÃO AREA 200",
        )

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            # Older copy has descriptive title; latest copy omits it -> docTitleMap must preserve it
            zc_old = root / "_old" / "&PR-J-ZC 8005_Rev.0 - PLANTA INSTRUMENTAÇÃO AREA 200.pdf"
            _make_pdf(zc_old, ["Old rev"])

            zc_latest = root / "EMISSAO-B" / "&PR-J-ZC 8005_Rev.1.pdf"
            _make_pdf(zc_latest, ["Area 8005"], annots_page1=["ES-101", "FIT-501"])

            lc = root / "EMISSAO-B" / "&PR-J-LC 8005_Rev.0.xlsx"
            _make_xlsx(lc, {"Cabos": [["TAG", "COD. ENG."], ["ES101", "CBL-001"]]})

            db_path = root / ".proj-index.sqlite"
            index_project(str(root), str(db_path), workers=1)

            out_dir = root / "rep_crops"
            conn = connect_db(str(db_path))
            try:
                res = generate_report(conn, str(out_dir), formats=("json", "html"), with_crops=True, max_crops=10)
            finally:
                conn.close()

            self.assertGreaterEqual(res["cropsGenerated"], 2)
            model = json.loads((out_dir / "report_model.json").read_text(encoding="utf-8"))
            self.assertEqual(model["areasSummary"][0]["doc_title"], "PLANTA INSTRUMENTAÇÃO AREA 200")

            trace_by_tag = {t["tag"]: t for t in model["traceMatrix"]}
            self.assertIn("ES-101", trace_by_tag)
            self.assertNotIn("ES101", trace_by_tag)
            es = trace_by_tag["ES-101"]
            self.assertEqual(es["aliases"], ["ES-101", "ES101"])
            self.assertEqual(es["status"], "OK")
            self.assertEqual(es["meaning"], "Eletrocentro / Subestação / Trafo")
            self.assertTrue(any(ev.get("cropRelPath") for ev in es["evidences"]))
            self.assertTrue(any(ev.get("fileUri", "").startswith("file:///") for ev in es["evidences"]))

            for ev in es["evidences"]:
                if ev.get("cropRelPath"):
                    self.assertTrue((out_dir / ev["cropRelPath"]).is_file())

            html_text = (out_dir / "report.html").read_text(encoding="utf-8")
            self.assertIn("treeContainer", html_text)
            self.assertIn("lightbox", html_text)
            self.assertIn("rightPane", html_text)
            self.assertNotIn("https://", html_text)

    def test_anti_double_counting_and_full_bom_validation(self) -> None:
        self.assertEqual(classify_material_family("Condulete tipo LL 3/4"), "Conduletes")
        self.assertEqual(classify_material_family("Prensa-cabo M20 Ex-e"), "Caixas e Prensa-cabos")
        self.assertEqual(classify_material_family("Eletroduto aco galvanizado 1 pol"), "Eletrodutos")
        self.assertEqual(classify_material_family("Cabo de instrumentacao 1 par"), "Cabos e Condutores")
        self.assertEqual(classify_material_family("Suporte tipo U para perfilado"), "Suportes e Abraçadeiras")

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)

            # 1. Memorial with used-in-scope, used-in-other-scope, and truly unused items
            mem = root / "01 - Docs" / "&PR-E-LB 9002_Rev.0.xlsx"
            _make_xlsx(
                mem,
                {
                    "Lista": [
                        ["ITEM", "AGRUPAMENTO", "CÓD. ENG.", "DESCRIÇÃO"],
                        ["1", "Instrumentação", "CBL-001", "Cabo instrumentacao 1P 1.5mm2"],
                        ["2", "Instrumentação", "COND-002", "Condulete tipo C 3/4"],
                        ["3", "Elétrica", "ELT-003", "Eletroduto aco carbono 2 pol"],
                        ["4", "Instrumentação", "SUP-999", "Suporte especial inox"],
                    ]
                },
            )

            # 2. LC workbook with BOTH LC_Planilhada (consolidated) and SK-1601 (detail)
            # Must extract ONLY from LC_Planilhada so CBL-001 counts as 1, not 2!
            lc = root / "02 - Inst" / "&PR-J-LC 8001_Rev.0.xlsx"
            _make_xlsx(
                lc,
                {
                    "LC_Planilhada": [
                        ["TAG", "COD. ENG."],
                        ["PIT-101", "CBL-001"],
                        ["PIT-102", "CBL-MISS"],
                    ],
                    "SK-1601": [
                        ["TAG", "COD. ENG."],
                        ["PIT-101", "CBL-001"],
                        ["PIT-102", "CBL-MISS"],
                    ],
                },
            )
            counts, _, _ = _extract_lc_codes_from_xlsx(str(lc))
            self.assertEqual(counts, {"CBL-001": 1, "CBL-MISS": 1})

            # 3. Two layouts in scope (causing overlapLayouts for PIT-101) + Eletrica doc mentioning ELT-003
            zc_a = root / "02 - Inst" / "&PR-J-ZC 8003_Rev.0.pdf"
            _make_pdf(zc_a, ["Planta 8003 PIT-101 COND-002"])
            zc_b = root / "02 - Inst" / "&PR-J-ZC 8005_Rev.0.pdf"
            _make_pdf(zc_b, ["Planta 8005 PIT-101"])
            elec = root / "03 - Eletrica" / "&PR-E-ZA 6001_Rev.0.pdf"
            _make_pdf(elec, ["Planta Eletrica ELT-003"])

            db_path = root / ".proj-index.sqlite"
            index_project(str(root), str(db_path), workers=1)

            conn = connect_db(str(db_path))
            try:
                # Simulate a .dwg index entry for the SAME doc_code &PR-J-ZC 8003 with same chunks/entities
                pdf_row = conn.execute("SELECT sha256 FROM files WHERE doc_code='&PR-J-ZC 8003'").fetchone()
                dwg_sha = "dwg_fake_sha_8003"
                conn.execute(
                    "INSERT INTO files(rel_path, ext, size, mtime, sha256, doc_code, rev, rev_num, is_old, is_latest, status) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                    (r"02 - Inst\&PR-J-ZC 8003_Rev.0.dwg", ".dwg", 100, 1.0, dwg_sha, "&PR-J-ZC 8003", "0", 0.0, 0, 1, "ok"),
                )
                conn.execute(
                    "INSERT INTO chunks(sha256, kind, location, text) VALUES (?,?,?,?)",
                    (dwg_sha, "dwg_text", "Model", "Planta 8003 PIT-101 COND-002"),
                )
                conn.execute(
                    "INSERT INTO entities(sha256, kind, value, location) VALUES (?,?,?,?)",
                    (dwg_sha, "inst_tag", "PIT-101", "Model"),
                )
                conn.commit()

                model = build_report_model(conn, profile_name="iec-61355", scope="02 - Inst")
                cat_by_code = {c["codigo"]: c for c in model["catalogAudit"]["catalogItems"]}
                # COND-002 appears in .pdf + .dwg of &PR-J-ZC 8003 -> must count as 1 unique doc!
                self.assertEqual(cat_by_code["COND-002"]["status"], "USED_IN_SCOPE")
                self.assertEqual(cat_by_code["COND-002"]["scopeDocCount"], 1)
                self.assertEqual(cat_by_code["ELT-003"]["status"], "USED_OTHER_SCOPE")
                self.assertEqual(cat_by_code["ELT-003"]["otherDocCount"], 1)
                self.assertEqual(cat_by_code["SUP-999"]["status"], "UNUSED")

                trace_by_tag = {t["tag"]: t for t in model["traceMatrix"]}
                pit = trace_by_tag["PIT-101"]
                # PIT-101 is in ZC 8003 (.pdf + .dwg = 1 doc), ZC 8005 (1 doc), LC 8001 (1 doc) -> 3 unique docs!
                self.assertEqual(pit["docCount"], 3)
                self.assertEqual(pit["overlapLayouts"], ["&PR-J-ZC 8003", "&PR-J-ZC 8005"])

                out_dir = root / "full_rep"
                generate_report(conn, str(out_dir), formats=("csv", "html", "json"), scope="02 - Inst")
            finally:
                conn.close()

            full_csv = (out_dir / "bom_full_validation.csv").read_text(encoding="utf-8-sig")
            self.assertIn("MISSING_FROM_MEMORIAL", full_csv)
            self.assertIn("CBL-MISS", full_csv)
            self.assertIn("USED_IN_SCOPE", full_csv)
            self.assertIn("USED_OTHER_SCOPE", full_csv)
            self.assertIn("UNUSED", full_csv)
            self.assertIn("SUP-999", full_csv)

            html_text = (out_dir / "report.html").read_text(encoding="utf-8")
            self.assertIn("Exportar Validação (Excel)", html_text)
            self.assertIn("localStorage", html_text)
            self.assertIn("Sobreposição:", html_text)
            self.assertIn("Sem ocorrência no Projeto", html_text)

    def test_quantities_lc_multicable_dedup_and_rotated_zh_typical(self) -> None:
        # 1. Rotated 90° typical PDF annotations (exact &PR-J-ZH 9006 layout)
        def _box(x: float, y: float) -> str:
            return f"{x-5:.1f},{y-5:.1f},{x+5:.1f},{y+5:.1f}"

        zh_annots = [
            # Headers along x ≈ 296
            {"bbox": _box(296, 74), "text": "ITEM"},
            {"bbox": _box(296, 118), "text": "DIMENSÃO"},
            {"bbox": _box(296, 267), "text": "DESCRIÇÃO"},
            {"bbox": _box(296, 413), "text": "CODIGO SAP"},
            {"bbox": _box(296, 497), "text": "CODIGO"},
            {"bbox": _box(296, 548), "text": "QTD. TOTAL"},
            # Row 1 along x ≈ 315 (+ duplicate SHX annot near same coords)
            {"bbox": _box(315, 74), "text": "1"},
            {"bbox": _box(315, 267), "text": "Uniao reta macho 1/2 NPT"},
            {"bbox": _box(315, 413), "text": "10004567"},
            {"bbox": _box(315, 497), "text": "EFRM1"},
            {"bbox": _box(315, 548), "text": "25 Pçs"},
            {"bbox": _box(316, 498), "text": "EFRM1"},
            {"bbox": _box(316, 549), "text": "25 Pçs"},
            # Row 2 along x ≈ 333
            {"bbox": _box(333, 74), "text": "2"},
            {"bbox": _box(333, 267), "text": "Tubo inox 1/2 OD"},
            {"bbox": _box(333, 413), "text": "10009999"},
            {"bbox": _box(333, 497), "text": "T2"},
            {"bbox": _box(333, 548), "text": "10,5 m"},
        ]
        zh_entries = extract_typical_quantities_from_annots(
            zh_annots,
            page=2,
            page_title="TÍPICOS PARA TRANSMISSORES",
            doc_code="&PR-J-ZH 9006",
            rel_path=r"02 - Inst\&PR-J-ZH 9006_Rev.2.pdf",
        )
        self.assertEqual(len(zh_entries), 2)
        by_zh = {e["codigo"]: e for e in zh_entries}
        self.assertEqual(by_zh["EFRM1"]["qty"], 25.0)
        self.assertEqual(by_zh["EFRM1"]["unit"], "Pçs")
        self.assertIn("SAP 10004567", by_zh["EFRM1"]["detail"])
        self.assertEqual(by_zh["T2"]["qty"], 10.5)
        self.assertEqual(by_zh["T2"]["unit"], "m")

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            mem = root / "01 - Docs" / "&PR-E-LB 9002_Rev.0.xlsx"
            _make_xlsx(
                mem,
                {
                    "Lista": [
                        ["ITEM", "AGRUPAMENTO", "CÓD. ENG.", "DESCRIÇÃO"],
                        ["1", "Instrumentação", "CBL-1P", "Cabo 1 par blindado 1.5mm2"],
                        ["2", "Instrumentação", "MC-8P", "Multicabo 8 pares blindado 1.5mm2"],
                        ["3", "Instrumentação", "EFRM1", "Uniao reta macho 1/2 NPT inox"],
                    ]
                },
            )

            # LC with consolidated LC_Planilhada + detail sheet; repeated TAG_MULTI must count ONCE!
            lc = root / "02 - Inst" / "&PR-J-LC 8001_Rev.0.xlsx"
            _make_xlsx(
                lc,
                {
                    "LC_Planilhada": [
                        ["TAG", "TAG_CABO", "COD. ENG", "COMP", "BOBINA_CABO", "FORM.", "TAG_MULTI", "COD.ENG_MULTI", "COMP_MULTI", "BOBINA_MULTI", "FORM_MULTI"],
                        ["PIT-101", "C-101", "CBL-1P", "45,5", "SITE CONSTRUCTOR", "1x2x1.5", "MCBP-01", "MC-8P", "120", "CLIENT", "8x2x1.5"],
                        ["PIT-102", "C-102", '"', "30", "SITE CONSTRUCTOR", "1x2x1.5", "MCBP-01", '"', "120", "CLIENT", "8x2x1.5"],
                        ["PIT-103", "C-103", "CBL-NEW", "15", "BY SKID SUPPLIER", "1x2x1.5", "MCBP-01", "MC-8P", "120", "CLIENT", "8x2x1.5"],
                        # Duplicate TAG_CABO C-101 must also be ignored
                        ["PIT-101B", "C-101", "CBL-1P", "45,5", "SITE CONSTRUCTOR", "1x2x1.5", "-", "-", "-", "-", "-"],
                    ],
                    "SK-1601": [
                        ["TAG", "TAG_CABO", "COD. ENG", "COMP", "BOBINA_CABO"],
                        ["PIT-101", "C-101", "CBL-1P", "45,5", "SITE CONSTRUCTOR"],
                    ],
                },
            )

            lc_q = extract_lc_quantities_from_xlsx(str(lc), doc_code="&PR-J-LC 8001", rel_path=r"02 - Inst\&PR-J-LC 8001_Rev.0.xlsx")
            lc_by_code = {e["codigo"]: e for e in lc_q}
            self.assertEqual(lc_by_code["CBL-1P"]["qty"], 75.5)  # 45.5 + 30 (dup C-101 ignored, SK-1601 ignored)
            self.assertEqual(lc_by_code["MC-8P"]["qty"], 120.0)  # 120 summed ONCE for 3 rows of MCBP-01!
            self.assertEqual(lc_by_code["CBL-NEW"]["qty"], 15.0)
            self.assertEqual(lc_by_code["CBL-NEW"]["scope"], "BY SKID SUPPLIER")

            # Add rotated ZH typical PDF into SQLite chunks and run full report generation
            zh_pdf = root / "02 - Inst" / "&PR-J-ZH 9006_Rev.2.pdf"
            _make_pdf(zh_pdf, ["Capa", "TÍPICOS PARA TRANSMISSORES"])

            db_path = root / ".proj-index.sqlite"
            index_project(str(root), str(db_path), workers=1)

            conn = connect_db(str(db_path))
            try:
                zh_sha = conn.execute("SELECT sha256 FROM files WHERE doc_code='&PR-J-ZH 9006'").fetchone()["sha256"]
                for an in zh_annots:
                    conn.execute(
                        "INSERT INTO chunks(sha256, kind, location, page, bbox, text) VALUES (?,?,?,?,?,?)",
                        (zh_sha, "pdf_annot", "p.2:annot", 2, an["bbox"], an["text"]),
                    )
                conn.commit()

                model = build_report_model(conn, profile_name="iec-61355", scope="02 - Inst")
                q_by_code = {r["codigo"]: r for r in model["quantifiedBom"]}
                self.assertEqual(q_by_code["CBL-1P"]["totalQty"], 75.5)
                self.assertEqual(q_by_code["CBL-1P"]["unit"], "m")
                self.assertEqual(q_by_code["CBL-1P"]["status"], "QUANTIFICADO")
                self.assertEqual(q_by_code["MC-8P"]["totalQty"], 120.0)
                self.assertEqual(q_by_code["EFRM1"]["totalQty"], 25.0)
                self.assertEqual(q_by_code["EFRM1"]["unit"], "Pçs")
                self.assertEqual(q_by_code["CBL-NEW"]["status"], "QUANTIFICADO_SEM_MEMORIAL")
                self.assertEqual(q_by_code["T2"]["status"], "QUANTIFICADO_SEM_MEMORIAL")

                out_dir = root / "q_rep"
                generate_report(conn, str(out_dir), formats=("csv", "html", "json"), scope="02 - Inst")
            finally:
                conn.close()

            q_csv = (out_dir / "bom_quantified.csv").read_text(encoding="utf-8-sig")
            self.assertIn("ITEM,AGRUPAMENTO,COD_ENG,DESCRICAO,QTD_TOTAL,UNIDADE", q_csv)
            self.assertIn("MC-8P", q_csv)
            self.assertIn("120.0", q_csv)
            self.assertIn("EFRM1", q_csv)
            self.assertIn("QUANTIFICADO_SEM_MEMORIAL", q_csv)

            html_text = (out_dir / "report.html").read_text(encoding="utf-8")
            self.assertIn("Lista de Materiais (Catálogo + Quantidades)", html_text)
            self.assertIn("Exportar Lista Quantificada (Excel)", html_text)
            self.assertIn("bomCatalogView", html_text)

    def test_source_c_quant_xlsx_bom_crops_and_sortable_resizable_html(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)

            # 1. Memorial
            mem = root / "01 - Docs" / "&PR-E-LB 9002_Rev.0.xlsx"
            _make_xlsx(
                mem,
                {
                    "Lista": [
                        ["ITEM", "AGRUPAMENTO", "CÓD. ENG.", "DESCRIÇÃO"],
                        ["1", "Elétrica", "L1-3T", "Leito para cabos pesado 300mm"],
                        ["2", "Instrumentação", "EL6", "Condulete tipo EL 1 pol"],
                    ]
                },
            )

            # 2. Source C: Leitos & Eletrocalhas workbook with area sheets 611, 612 + TOTAL summary sheet
            # TOTAL must be skipped! L1-3T sums across 611 + 612; blank-ITEM rows get synthesized codes.
            tray_xlsx = root / "02 - Inst" / "208 - LEITOS_E_ELETROCALHAS_Rev.0.xlsx"
            _make_xlsx(
                tray_xlsx,
                {
                    "611": [
                        ["ITEM", "DESCRIÇÃO", "Largura", "Altura", "QTD", "UND", "FORNECEDOR"],
                        ["L1-3T", "Leito para cabos pesado", "300", "100", "18", "br", "SITE CONSTRUCTOR"],
                        ["", "Eletrocalha Lisa", "200", "100", "24", "br", "SITE CONSTRUCTOR"],
                        ["", "Parafuso Lentilha", "", "", "100", "un", "SITE CONSTRUCTOR"],
                    ],
                    "612": [
                        ["ITEM", "DESCRIÇÃO", "Largura", "Altura", "QTD", "UND", "FORNECEDOR"],
                        ["L1-3T", "Leito para cabos pesado", "300", "100", "12", "br", "SITE CONSTRUCTOR"],
                        ["1", "Eletrocalha Lisa", "200", "100", "6", "br", "SITE CONSTRUCTOR"],
                    ],
                    "TOTAL": [
                        ["ITEM", "DESCRIÇÃO", "Largura", "Altura", "QTD", "UND", "FORNECEDOR"],
                        ["L1-3T", "Leito para cabos pesado", "300", "100", "30", "br", "SITE CONSTRUCTOR"],
                        ["", "Eletrocalha Lisa", "200", "100", "30", "br", "SITE CONSTRUCTOR"],
                    ],
                },
            )
            q_entries = extract_quant_xlsx_quantities(
                str(tray_xlsx),
                rel_path=r"02 - Inst\208 - LEITOS_E_ELETROCALHAS_Rev.0.xlsx",
            )
            self.assertEqual(sum(e["qty"] for e in q_entries if e["codigo"] == "L1-3T"), 30.0)
            synth_codes = {e["codigo"] for e in q_entries}
            self.assertIn("ELETROCALHA-LISA-200X100", synth_codes)
            self.assertIn("PARAFUSO-LENTILHA", synth_codes)
            self.assertEqual(sum(e["qty"] for e in q_entries if e["codigo"] == "ELETROCALHA-LISA-200X100"), 30.0)
            self.assertTrue(all("TOTAL" not in e["location"] for e in q_entries))

            # 3. Typical PDF with SHX annot for EL6 and rotated table for DR2 -> must produce BOM item crops!
            zh_pdf = root / "02 - Inst" / "&PR-J-ZH 9006_Rev.2.pdf"
            _make_pdf(
                zh_pdf,
                ["Capa", "TÍPICOS PARA TRANSMISSORES"],
                annots_page1=["EL6"],
            )

            db_path = root / ".proj-index.sqlite"
            index_project(str(root), str(db_path), workers=1)

            conn = connect_db(str(db_path))
            try:
                zh_sha = conn.execute("SELECT sha256 FROM files WHERE doc_code='&PR-J-ZH 9006'").fetchone()["sha256"]
                # Add rotated table annotations on page 1 (or page 2) for DR2
                def _box(x: float, y: float) -> str:
                    return f"{x-5:.1f},{y-5:.1f},{x+5:.1f},{y+5:.1f}"

                for txt, bx in [
                    ("CODIGO", _box(296, 200)),
                    ("QTD. TOTAL", _box(296, 260)),
                    ("DR2", _box(315, 200)),
                    ("12 Pçs", _box(315, 260)),
                ]:
                    conn.execute(
                        "INSERT INTO chunks(sha256, kind, location, page, bbox, text) VALUES (?,?,?,?,?,?)",
                        (zh_sha, "pdf_annot", "p.2:annot", 2, bx, txt),
                    )
                conn.commit()

                out_dir = root / "full_rep_crops"
                res = generate_report(
                    conn,
                    str(out_dir),
                    formats=("json", "html", "csv"),
                    profile_name="iec-61355",
                    scope="02 - Inst",
                    with_crops=True,
                    max_crops=20,
                )
            finally:
                conn.close()

            self.assertGreaterEqual(res["cropsGenerated"], 1)
            model = json.loads((out_dir / "report_model.json").read_text(encoding="utf-8"))
            q_by_code = {r["codigo"]: r for r in model["quantifiedBom"]}
            self.assertEqual(q_by_code["L1-3T"]["totalQty"], 30.0)
            self.assertEqual(q_by_code["ELETROCALHA-LISA-200X100"]["totalQty"], 30.0)
            self.assertEqual(q_by_code["DR2"]["totalQty"], 12.0)
            # Verify BOM items received visual crops
            self.assertTrue(len(q_by_code["DR2"]["crops"]) >= 1)
            self.assertTrue((out_dir / q_by_code["DR2"]["crops"][0]["cropRelPath"]).is_file())
            self.assertTrue(len(q_by_code["EL6"]["crops"]) >= 1)
            self.assertTrue((out_dir / q_by_code["EL6"]["crops"][0]["cropRelPath"]).is_file())

            html_text = (out_dir / "report.html").read_text(encoding="utf-8")
            self.assertIn("col-resizer", html_text)
            self.assertIn("data-sort-key", html_text)
            self.assertIn("data-sub-sort", html_text)
            self.assertIn("Evidências Visuais do Projeto", html_text)
            self.assertIn("bomSplitter", html_text)
            self.assertIn("expSplitLeft", html_text)
            self.assertIn("expSplitRight", html_text)
            self.assertIn("data-open-path", html_text)

    def test_strict_bom_crop_matching_and_server_open_security(self) -> None:
        # 1. Strict token-boundary matching rules
        self.assertEqual(_match_code_strict("CS", "CS"), 0)
        self.assertEqual(_match_code_strict("CS", "2X CS 100"), 1)
        self.assertIsNone(_match_code_strict("CS", "CS150B"))
        self.assertIsNone(_match_code_strict("CS", "CS300B"))
        self.assertIsNone(_match_code_strict("CS", "CS-CR800-1"))
        self.assertIsNone(_match_code_strict("CE", "ELETROCENTRO"))
        self.assertIsNone(_match_code_strict("CE", "CEPR10"))
        self.assertIsNone(_match_code_strict("T2", "PT2"))
        self.assertIsNone(_match_code_strict("T2", "T200"))

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            proj_dir = root / "project"
            proj_dir.mkdir()
            outside_file = root / "secret_outside.txt"
            outside_file.write_text("do not open", encoding="utf-8")

            mem = proj_dir / "01 - Docs" / "&PR-E-LB 9002_Rev.0.xlsx"
            _make_xlsx(
                mem,
                {
                    "Lista": [
                        ["ITEM", "AGRUPAMENTO", "CÓD. ENG.", "DESCRIÇÃO"],
                        ["1", "Instrumentação", "CS", "Condulete CS 3/4"],
                        ["2", "Instrumentação", "CE", "Cabo especial CE"],
                        ["3", "Instrumentação", "DR2", "Dreno DR2 inox"],
                    ]
                },
            )
            pdf = proj_dir / "02 - Inst" / "&PR-J-ZH 9006_Rev.0.pdf"
            _make_pdf(
                pdf,
                ["Capa"],
                annots_page1=["CS150B", "ELETROCENTRO", "CEPR10", "CS-CR800-1", "DR2"],
            )

            db_path = proj_dir / ".proj-index.sqlite"
            index_project(str(proj_dir), str(db_path), workers=1)

            rep_dir = proj_dir / ".proj-reports" / "inst"
            crops_dir = rep_dir / "crops"
            crops_dir.mkdir(parents=True)
            stale_png = crops_dir / "999_STALE_p1.png"
            stale_png.write_bytes(b"stale")

            conn = connect_db(str(db_path))
            try:
                generate_report(
                    conn,
                    str(rep_dir),
                    formats=("json", "html"),
                    profile_name="iec-61355",
                    scope="02 - Inst",
                    with_crops=True,
                    max_crops=20,
                )
            finally:
                conn.close()

            # Stale crop must be cleaned, DR2 gets crop, CS and CE get ZERO false-positive crops
            self.assertFalse(stale_png.exists())
            model = json.loads((rep_dir / "report_model.json").read_text(encoding="utf-8"))
            q_by_code = {r["codigo"]: r for r in model["quantifiedBom"]}
            self.assertEqual(len(q_by_code["CS"]["crops"]), 0)
            self.assertEqual(len(q_by_code["CE"]["crops"]), 0)
            self.assertEqual(len(q_by_code["DR2"]["crops"]), 1)

            # 2. Server boundary check + HTTP GET & POST /api/open
            self.assertTrue(is_path_allowed(str(mem), [str(rep_dir), str(proj_dir)]))
            self.assertFalse(is_path_allowed(str(outside_file), [str(rep_dir), str(proj_dir)]))

            srv = create_report_server(str(rep_dir), "report.html", str(proj_dir), port=0)
            port = srv.server_address[1]
            t = threading.Thread(target=srv.serve_forever, daemon=True)
            t.start()
            try:
                with urllib.request.urlopen(f"http://127.0.0.1:{port}/report.html") as resp:
                    self.assertEqual(resp.status, 200)
                    body = resp.read().decode("utf-8")
                    self.assertIn("bomSplitter", body)

                # Allowed path inside projectDir -> 200
                with patch("proj_cli.server.open_native_file") as mock_open:
                    req = urllib.request.Request(
                        f"http://127.0.0.1:{port}/api/open",
                        data=json.dumps({"path": str(mem)}).encode("utf-8"),
                        headers={"Content-Type": "application/json"},
                        method="POST",
                    )
                    with urllib.request.urlopen(req) as resp:
                        self.assertEqual(resp.status, 200)
                        res_json = json.loads(resp.read().decode("utf-8"))
                        self.assertTrue(res_json["ok"])
                        mock_open.assert_called_once()

                # Outside path -> 403 Forbidden
                req_bad = urllib.request.Request(
                    f"http://127.0.0.1:{port}/api/open",
                    data=json.dumps({"path": str(outside_file)}).encode("utf-8"),
                    headers={"Content-Type": "application/json"},
                    method="POST",
                )
                with self.assertRaises(urllib.error.HTTPError) as ctx:
                    urllib.request.urlopen(req_bad)
                self.assertEqual(ctx.exception.code, 403)
            finally:
                srv.shutdown()
                srv.server_close()
                t.join(timeout=2)

    def test_rotated_pdf_crop_contrast_red_box_and_project_file_route(self) -> None:
        """Rotated PDF crops map via rotation_matrix, boost faint CAD gray, draw red box, and serve inline."""
        import re
        import subprocess

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            proj_dir = root / "project"
            outside_file = root / "secret.pdf"
            outside_file.write_bytes(b"%PDF-1.4\nsecret")

            # Build rotated (270 deg) PDF with faint gray CAD strokes + annotation for ET-8305
            pdf_rel = "02 - Inst/&PR-J-ZA 9240.001_Rev.0.pdf"
            pdf_path = proj_dir / pdf_rel
            pdf_path.parent.mkdir(parents=True, exist_ok=True)
            doc = pymupdf.open()
            page = doc.new_page(width=1684, height=2384)
            page.set_rotation(270)
            # Draw faint CAD XREF light gray patch (RGB 240, 240, 240) at rotated coordinates
            rot_target = pymupdf.Rect(538.0, 1256.0, 580.0, 1278.0)
            faint = 240.0 / 255.0
            page.draw_rect(
                pymupdf.Rect(520.0, 1240.0, 600.0, 1295.0),
                color=(faint, faint, faint),
                fill=(faint, faint, faint),
            )
            page.add_freetext_annot(rot_target, "(ET-8305)", fontsize=10)
            doc.save(str(pdf_path))
            doc.close()

            db_path = proj_dir / ".proj-index.sqlite"
            index_project(str(proj_dir), str(db_path), workers=1)

            rep_dir = proj_dir / ".proj-reports" / "rot_test"
            conn = connect_db(str(db_path))
            try:
                generate_report(
                    conn,
                    str(rep_dir),
                    formats=("json", "html"),
                    profile_name="iec-61355",
                    scope="02 - Inst",
                    with_crops=True,
                    max_crops=10,
                )
            finally:
                conn.close()

            model = json.loads((rep_dir / "report_model.json").read_text(encoding="utf-8"))
            et_row = next((r for r in model["traceMatrix"] if r["tag"] == "ET-8305"), None)
            self.assertIsNotNone(et_row)
            crop_ev = next((e for e in et_row["evidences"] if e.get("cropRelPath")), None)
            self.assertIsNotNone(crop_ev)
            crop_png = rep_dir / crop_ev["cropRelPath"]
            self.assertTrue(crop_png.is_file())

            # Inspect rendered PNG pixels: must contain red highlight box + contrast-boosted gray
            pix = pymupdf.Pixmap(str(crop_png))
            samples = pix.samples
            n = pix.n
            red_hits = 0
            boosted_gray_hits = 0
            for i in range(0, len(samples), n):
                r, g, b = samples[i], samples[i + 1], samples[i + 2]
                if r > 200 and g < 80 and b < 80:
                    red_hits += 1
                elif r == g == b and 90 <= r <= 185:
                    boosted_gray_hits += 1
            self.assertGreater(red_hits, 200, "Expected 3px red highlight box around target bbox")
            self.assertGreater(boosted_gray_hits, 200, "Expected contrast-boosted faint CAD gray strokes")

            # Verify report.html markers & JS syntax via node --check
            html_text = (rep_dir / "report.html").read_text(encoding="utf-8")
            for needle in ("lbPdfLink", "/project-file/", "Abrir PDF", "normSearch", 'normalize("NFD")', "normCompact", "matchesQuery"):
                self.assertIn(needle, html_text)
            scripts = re.findall(r"<script>(.*?)</script>", html_text, flags=re.S)
            self.assertEqual(len(scripts), 1)
            if shutil.which("node"):
                js_tmp = rep_dir / "_check_script.js"
                js_tmp.write_text(scripts[0], encoding="utf-8")
                res = subprocess.run(["node", "--check", str(js_tmp)], capture_output=True, text=True)
                self.assertEqual(res.returncode, 0, msg=res.stderr)

            # Verify HTTP server GET /project-file/<rel_path> inline PDF & traversal rejection
            srv = create_report_server(str(rep_dir), "report.html", str(proj_dir), port=0)
            port = srv.server_address[1]
            t = threading.Thread(target=srv.serve_forever, daemon=True)
            t.start()
            try:
                encoded_rel = urllib.parse.quote(pdf_rel, safe="/")
                with urllib.request.urlopen(f"http://127.0.0.1:{port}/project-file/{encoded_rel}") as resp:
                    self.assertEqual(resp.status, 200)
                    self.assertEqual(resp.headers.get("Content-Type"), "application/pdf")
                    self.assertIn("inline", resp.headers.get("Content-Disposition", ""))
                    pdf_bytes = resp.read()
                    self.assertTrue(pdf_bytes.startswith(b"%PDF-"))

                with self.assertRaises(urllib.error.HTTPError) as ctx:
                    urllib.request.urlopen(f"http://127.0.0.1:{port}/project-file/%2e%2e/secret.pdf")
                self.assertEqual(ctx.exception.code, 403)
            finally:
                srv.shutdown()
                srv.server_close()
                t.join(timeout=2)

    def test_portable_relocatable_report_html_and_server_relpath(self) -> None:
        """report.html strips author absolute paths; server resolves projectRelPrefix and relPath."""
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            proj_dir = root / "portable_proj"
            outside = root / "outside.xlsx"
            outside.write_bytes(b"secret")

            mem_rel = "01 - Docs/&PR-E-LB 9002.xlsx"
            mem = proj_dir / mem_rel
            _make_xlsx(
                mem,
                {
                    "Catalog": [
                        ["ITEM", "AGRUPAMENTO", "COD_ENG", "DISCIPLINA", "DESCRICAO"],
                        ["1", "A", "DR2", "INST", "UNIAO MACHO FEMEA"],
                    ]
                },
            )
            pdf_rel = "02 - Inst/&PR-J-ZH 9006_Rev.0.pdf"
            _make_pdf(proj_dir / pdf_rel, ["Capa"], annots_page1=["DR2"])

            db_path = proj_dir / ".proj-index.sqlite"
            index_project(str(proj_dir), str(db_path), workers=1)

            rep_dir = proj_dir / ".proj-reports" / "out"
            conn = connect_db(str(db_path))
            try:
                generate_report(
                    conn,
                    str(rep_dir),
                    formats=("json", "html"),
                    profile_name="iec-61355",
                    scope=None,
                    with_crops=True,
                    max_crops=10,
                )
            finally:
                conn.close()

            model_json_path = rep_dir / "report_model.json"
            model = json.loads(model_json_path.read_text(encoding="utf-8"))
            self.assertEqual(model["meta"]["projectRelPrefix"], "../..")
            self.assertEqual(model["meta"]["memorialRelPath"], mem_rel)

            # report.html must NOT leak host's absolute projectDir (raw, JSON-escaped, or URI)
            html_text = (rep_dir / "report.html").read_text(encoding="utf-8")
            self.assertNotIn(str(proj_dir), html_text)
            self.assertNotIn(str(proj_dir).replace("\\", "\\\\"), html_text)
            self.assertNotIn(proj_dir.as_uri(), html_text)
            self.assertIn('"projectRelPrefix": "../.."', html_text)
            self.assertIn("getEffectiveRelPrefix", html_text)
            self.assertIn("u.hostname", html_text)

            # Simulate moving the folder to another PC where old meta.projectDir no longer exists
            model["meta"]["projectDir"] = r"Z:\NonExistentAuthorMachine\OldPath\portable_proj"
            model_json_path.write_text(json.dumps(model, ensure_ascii=False), encoding="utf-8")

            r_dir, entry, resolved_proj = resolve_report_target(str(rep_dir / "report.html"))
            self.assertEqual(entry, "report.html")
            self.assertEqual(os.path.normcase(resolved_proj or ""), os.path.normcase(str(proj_dir)))

            # POST /api/open with relPath works and blocks '..' traversal with 403
            srv = create_report_server(r_dir, entry, resolved_proj, port=0)
            port = srv.server_address[1]
            t = threading.Thread(target=srv.serve_forever, daemon=True)
            t.start()
            try:
                with patch("proj_cli.server.open_native_file") as mock_open:
                    req = urllib.request.Request(
                        f"http://127.0.0.1:{port}/api/open",
                        data=json.dumps({"relPath": mem_rel}).encode("utf-8"),
                        headers={"Content-Type": "application/json"},
                        method="POST",
                    )
                    with urllib.request.urlopen(req) as resp:
                        self.assertEqual(resp.status, 200)
                        res_json = json.loads(resp.read().decode("utf-8"))
                        self.assertTrue(res_json["ok"])
                        mock_open.assert_called_once()

                req_bad = urllib.request.Request(
                    f"http://127.0.0.1:{port}/api/open",
                    data=json.dumps({"relPath": "../outside.xlsx"}).encode("utf-8"),
                    headers={"Content-Type": "application/json"},
                    method="POST",
                )
                with self.assertRaises(urllib.error.HTTPError) as ctx:
                    urllib.request.urlopen(req_bad)
                self.assertEqual(ctx.exception.code, 403)
            finally:
                srv.shutdown()
                srv.server_close()
                t.join(timeout=2)

    def test_extract_pdf_merges_touching_shx_duplicate_annots(self) -> None:
        """Touching AutoCAD SHX main+icon annots merge into 1 unioned bbox; distant ones stay separate."""
        with tempfile.TemporaryDirectory() as tmp:
            pdf_path = Path(tmp) / "shx_pair.pdf"
            doc = pymupdf.open()
            page = doc.new_page(width=1200, height=800)
            # Touching pair for EL-8305 (main box + trailing 6x9 icon box)
            page.add_freetext_annot(pymupdf.Rect(404.0, 575.0, 457.0, 590.0), "EL-8305")
            page.add_freetext_annot(pymupdf.Rect(456.0, 578.0, 462.0, 587.0), "EL-8305")
            # Distant second occurrence of EL-8305 on the same page
            page.add_freetext_annot(pymupdf.Rect(900.0, 575.0, 960.0, 590.0), "EL-8305")
            doc.save(str(pdf_path))
            doc.close()

            res = extract_pdf(str(pdf_path))
            annots = [c for c in res["chunks"] if c["kind"] == "pdf_annot" and c["text"] == "EL-8305"]
            self.assertEqual(len(annots), 2)
            bboxes = sorted(c["bbox"] for c in annots)
            self.assertEqual(bboxes, ["404.0,575.0,462.0,590.0", "900.0,575.0,960.0,590.0"])

    def test_full_page_sheet_viewer_pulse_and_inmemory_pdf_highlight(self) -> None:
        """_render_evidence_crops emits crops/pages/*.png + normBbox; server highlights PDF in-memory."""
        import hashlib

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            proj_dir = root / "hl_proj"
            pdf_rel = "02 - Inst/&PR-J-ZA 9240.001_Rev.0.pdf"
            pdf_path = proj_dir / pdf_rel
            pdf_path.parent.mkdir(parents=True, exist_ok=True)
            doc = pymupdf.open()
            page = doc.new_page(width=1684, height=2384)
            page.set_rotation(270)
            page.add_freetext_annot(pymupdf.Rect(538.0, 1256.0, 580.0, 1278.0), "(ET-8305)", fontsize=10)
            doc.save(str(pdf_path))
            doc.close()

            orig_sha = hashlib.sha256(pdf_path.read_bytes()).hexdigest()
            orig_bytes = pdf_path.read_bytes()

            db_path = proj_dir / ".proj-index.sqlite"
            index_project(str(proj_dir), str(db_path), workers=1)

            rep_dir = proj_dir / ".proj-reports" / "hl_out"
            conn = connect_db(str(db_path))
            try:
                generate_report(
                    conn,
                    str(rep_dir),
                    formats=("json", "html"),
                    profile_name="iec-61355",
                    scope="02 - Inst",
                    with_crops=True,
                    max_crops=10,
                )
            finally:
                conn.close()

            model = json.loads((rep_dir / "report_model.json").read_text(encoding="utf-8"))
            et_row = next(r for r in model["traceMatrix"] if r["tag"] == "ET-8305")
            ev = next(e for e in et_row["evidences"] if e.get("cropRelPath"))
            self.assertTrue(ev.get("pageRelPath", "").startswith("crops/pages/"))
            self.assertTrue((rep_dir / ev["pageRelPath"]).is_file())
            nb = ev.get("normBbox")
            self.assertIsInstance(nb, list)
            self.assertEqual(len(nb), 4)
            self.assertTrue(all(0.0 <= v <= 1.0 for v in nb))
            self.assertLess(nb[0], nb[2])
            self.assertLess(nb[1], nb[3])
            self.assertTrue(ev.get("bbox"))

            html_text = (rep_dir / "report.html").read_text(encoding="utf-8")
            for needle in ("lbPulseBox", "lbModeSheet", "lbPulseRing", "Na folha", "highlight_page", 'data-mode="plan2d"', "plan2dView", "p2dHotspots", "p2dViewport", "p2dTreeContainer", "p2dTreeSearch", "planSplitLeft", "planSplitRight"):
                self.assertIn(needle, html_text)
            # Verify interactivePages + clickable TAG hotspots on areasSummary
            ip_areas = [a for a in model["areasSummary"] if a.get("interactivePages")]
            self.assertGreaterEqual(len(ip_areas), 1)
            first_pg = ip_areas[0]["interactivePages"][0]
            self.assertTrue(first_pg["pageRelPath"].startswith("crops/pages/"))
            self.assertGreaterEqual(len(first_pg["hotspots"]), 1)
            hs = first_pg["hotspots"][0]
            self.assertEqual(hs["tag"], "ET-8305")
            self.assertTrue(all(0.0 <= v <= 1.0 for v in hs["normBbox"]))

            # Verify dynamic in-memory PDF highlight in server.py without touching disk file
            srv = create_report_server(str(rep_dir), "report.html", str(proj_dir), port=0)
            port = srv.server_address[1]
            t = threading.Thread(target=srv.serve_forever, daemon=True)
            t.start()
            try:
                enc_rel = urllib.parse.quote(pdf_rel, safe="/")
                enc_bbox = urllib.parse.quote(ev["bbox"], safe="")
                url = f"http://127.0.0.1:{port}/project-file/{enc_rel}?highlight_page=1&bbox={enc_bbox}"
                with urllib.request.urlopen(url) as resp:
                    self.assertEqual(resp.status, 200)
                    self.assertEqual(resp.headers.get("Content-Type"), "application/pdf")
                    self.assertIn("inline", resp.headers.get("Content-Disposition", ""))
                    hl_bytes = resp.read()
                self.assertTrue(hl_bytes.startswith(b"%PDF-"))
                self.assertNotEqual(hl_bytes, orig_bytes)
                # Verify highlighted PDF is valid and disk PDF was never modified
                hl_doc = pymupdf.open(stream=hl_bytes, filetype="pdf")
                self.assertEqual(len(hl_doc), 1)
                hl_doc.close()
                self.assertEqual(hashlib.sha256(pdf_path.read_bytes()).hexdigest(), orig_sha)
            finally:
                srv.shutdown()
                srv.server_close()
                t.join(timeout=2)

    def test_styled_xlsx_export_ooxml_validity(self) -> None:
        """buildStyledXlsx in report.html produces a valid OOXML .xlsx with table, autofilter, and styles."""
        import re
        import subprocess
        import xml.etree.ElementTree as ET

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            proj_dir = root / "xlsx_exp_proj"
            _make_pdf(proj_dir / "02 - Inst" / "&PR-J-ZH 9006_Rev.0.pdf", ["Capa"], annots_page1=["DR2"])
            db_path = proj_dir / ".proj-index.sqlite"
            index_project(str(proj_dir), str(db_path), workers=1)
            rep_dir = proj_dir / ".proj-reports" / "out"
            conn = connect_db(str(db_path))
            try:
                generate_report(conn, str(rep_dir), formats=("html",), profile_name="iec-61355", scope="ALL")
            finally:
                conn.close()

            html_text = (rep_dir / "report.html").read_text(encoding="utf-8")
            self.assertIn("Exportar Validação (Excel)", html_text)
            self.assertIn("Exportar Lista Quantificada (Excel)", html_text)
            self.assertIn("function buildStyledXlsx", html_text)
            for g_needle in ('data-mode="graph"', "graphView", "graphCanvas", "buildDocGraph", "buildEgoGraph", "area:grp:", "miss:grp:", "other:grp:", "getQuantArea"):
                self.assertIn(g_needle, html_text)

            if not shutil.which("node"):
                return

            # Extract pure-JS XLSX builder block from report.html and execute it in Node
            m = re.search(
                r"(const _XLSX_CRC_TABLE = .*?function buildStyledXlsx\(sheetName, columns, rows\) \{.*?return _xlsxBuildZip\(entries\);\n\})",
                html_text,
                flags=re.S,
            )
            self.assertIsNotNone(m, "Could not locate buildStyledXlsx in report.html")
            out_xlsx = rep_dir / "test_export.xlsx"
            runner = rep_dir / "_run_xlsx.mjs"
            runner.write_text(
                m.group(1)
                + "\nimport fs from 'fs';\n"
                + "const cols = [\n"
                + "  { name: 'ITEM', width: 8, kind: 'int' },\n"
                + "  { name: 'COD_ENG', width: 18, kind: 'code' },\n"
                + "  { name: 'DESCRICAO', width: 50, kind: 'wrap' },\n"
                + "  { name: 'QTD_TOTAL', width: 14, kind: 'dec' },\n"
                + "  { name: 'STATUS', width: 24, kind: 'status' },\n"
                + "];\n"
                + "const rows = [\n"
                + "  [1, 'DR2', 'UNIÃO MACHO & FÊMEA <1/2\">', 25.5, 'QUANTIFICADO'],\n"
                + "  [2, 'T2', 'CAIXA DE PASSAGEM', 10, 'QUANTIFICADO_SEM_MEMORIAL'],\n"
                + "];\n"
                + "const blob = buildStyledXlsx('Lista_Quantificada', cols, rows);\n"
                + "const ab = await blob.arrayBuffer();\n"
                + f"fs.writeFileSync({json.dumps(str(out_xlsx))}, Buffer.from(ab));\n",
                encoding="utf-8",
            )
            res = subprocess.run(["node", str(runner)], capture_output=True, text=True)
            self.assertEqual(res.returncode, 0, msg=res.stderr)
            self.assertTrue(out_xlsx.is_file())

            with zipfile.ZipFile(out_xlsx, "r") as zf:
                self.assertIsNone(zf.testzip())
                names = set(zf.namelist())
                for req in (
                    "[Content_Types].xml",
                    "_rels/.rels",
                    "xl/workbook.xml",
                    "xl/_rels/workbook.xml.rels",
                    "xl/styles.xml",
                    "xl/worksheets/sheet1.xml",
                    "xl/worksheets/_rels/sheet1.xml.rels",
                    "xl/tables/table1.xml",
                ):
                    self.assertIn(req, names)
                    # Parse every XML member to guarantee well-formed XML
                    ET.fromstring(zf.read(req))

                sheet_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
                table_xml = zf.read("xl/tables/table1.xml").decode("utf-8")
                self.assertIn('state="frozen"', sheet_xml)
                self.assertIn('t="n" s="6"><v>25.5</v>', sheet_xml)
                self.assertIn('t="n" s="5"><v>1</v>', sheet_xml)
                self.assertIn("<autoFilter ref=\"A1:E3\"/>", table_xml)
                self.assertIn("TableStyleMedium2", table_xml)

    def test_cable_tag_hotspots_on_2d_plan(self) -> None:
        """Cable List TAG_CABO / CIRC. matched on layout PDF produces cableTraces + CABLE hotspot on 2D plan."""
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            proj_dir = root / "cable_plan_proj"
            lc_path = proj_dir / "04. ELETRICA" / "&PR-E-LC 7053_Rev.0.xlsx"
            _make_xlsx(
                lc_path,
                {
                    "UP-3": [
                        ["CIRC.", "ISOLAMENTO", "ORIGEM", "FUNÇÃO", "COD. ENGENHARIA"],
                        ["UP3-25", "EPR/PVC", "PNL UP-3", "BLOC AREA RECEPTACLES", "CMEPR34"],
                        ["CCP1LO-10 CCP2LO-8", "EPR/PVC", "PNL CCP-1", "LIGHTING", "CMEPR24"],
                        ["PET3", "EPR/PVC", "PNL PET", "POWER", "CMEPR36"],
                    ]
                },
            )
            pdf_path = proj_dir / "04. ELETRICA" / "&PR-E-ZC 7008_Rev.0.pdf"
            _make_pdf(pdf_path, ["Planta Eletrica"], annots_page1=["UP3-25", "CCP2LO-8", "PET-3"])

            db_path = proj_dir / ".proj-index.sqlite"
            index_project(str(proj_dir), str(db_path), workers=1)

            rep_dir = proj_dir / ".proj-reports" / "out"
            conn = connect_db(str(db_path))
            try:
                generate_report(
                    conn,
                    str(rep_dir),
                    formats=("json", "html"),
                    profile_name="iec-61355",
                    scope=None,
                    with_crops=True,
                    max_crops=10,
                )
            finally:
                conn.close()

            model = json.loads((rep_dir / "report_model.json").read_text(encoding="utf-8"))
            ct_by_tag = {c["tag"]: c for c in model.get("cableTraces", [])}
            self.assertIn("UP3-25", ct_by_tag)
            self.assertIn("CCP2LO-8", ct_by_tag)
            self.assertIn("PET3", ct_by_tag)
            self.assertIn("CMEPR34", ct_by_tag["UP3-25"]["cableCodes"])
            self.assertGreaterEqual(len(ct_by_tag["UP3-25"]["evidences"]), 1)
            self.assertGreaterEqual(len(ct_by_tag["PET3"]["evidences"]), 1)

            area = next(a for a in model["areasSummary"] if a["doc_code"] == "&PR-E-ZC 7008")
            spots = area["interactivePages"][0]["hotspots"]
            up_spot = next((s for s in spots if s["tag"] == "UP3-25"), None)
            self.assertIsNotNone(up_spot)
            self.assertEqual(up_spot["kind"], "cable")
            self.assertEqual(up_spot["status"], "CABLE")

            html_text = (rep_dir / "report.html").read_text(encoding="utf-8")
            for needle in ("cableTraces", "spot-CABLE", "p2dShowCables", "spot-SECTION", "spot-ORPHAN_CABLE", "p2dShowSections"):
                self.assertIn(needle, html_text)

    def test_section_cut_hyperlinks_and_orphan_cable_hotspots(self) -> None:
        """Section callout 'E' on p.1 links to '%%UCORTE E-E' on p.2; orphan 'CCP1-P1-PE' becomes ORPHAN_CABLE."""
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            proj_dir = root / "sec_orphan_proj"
            pdf_path = proj_dir / "04. ELETRICA" / "&PR-E-ZC 7001_Rev.0.pdf"
            pdf_path.parent.mkdir(parents=True, exist_ok=True)
            doc = pymupdf.open()
            p1 = doc.new_page(width=1200, height=800)
            p1.add_freetext_annot(pymupdf.Rect(100, 100, 130, 125), "E")
            p1.add_freetext_annot(pymupdf.Rect(200, 200, 310, 220), "CCP1-P1-PE")
            p2 = doc.new_page(width=1200, height=800)
            p2.add_freetext_annot(pymupdf.Rect(300, 300, 440, 325), "%%UCORTE E-E")
            doc.save(str(pdf_path))
            doc.close()

            db_path = proj_dir / ".proj-index.sqlite"
            index_project(str(proj_dir), str(db_path), workers=1)
            rep_dir = proj_dir / ".proj-reports" / "out"
            conn = connect_db(str(db_path))
            try:
                generate_report(
                    conn,
                    str(rep_dir),
                    formats=("json", "html"),
                    profile_name="iec-61355",
                    scope=None,
                    with_crops=True,
                    max_crops=10,
                )
            finally:
                conn.close()

            model = json.loads((rep_dir / "report_model.json").read_text(encoding="utf-8"))
            area = next(a for a in model["areasSummary"] if a["doc_code"] == "&PR-E-ZC 7001")
            pg_map = {p["page"]: p["hotspots"] for p in area["interactivePages"]}
            self.assertIn(1, pg_map)
            self.assertIn(2, pg_map)

            sec_p1 = next((h for h in pg_map[1] if h.get("kind") == "section" and h["tag"] == "CORTE E-E"), None)
            self.assertIsNotNone(sec_p1)
            self.assertEqual(sec_p1["targetPage"], 2)

            sec_p2 = next((h for h in pg_map[2] if h.get("kind") == "section" and h["tag"] == "CORTE E-E"), None)
            self.assertIsNotNone(sec_p2)
            self.assertEqual(sec_p2["targetPage"], 1)

            orp_p1 = next((h for h in pg_map[1] if h.get("kind") == "orphan_cable" and h["tag"] == "CCP1-P1-PE"), None)
            self.assertIsNotNone(orp_p1)
            self.assertEqual(orp_p1["status"], "ORPHAN_CABLE")

    def test_ld_1302_doc_titles_and_inst_cables_on_2d_plan(self) -> None:
        """_old LD 1302 populates doc_title on areas & missing refs; CFO/MCS inst cables link as CABLE, CFO-P2-A2 as ORPHAN_CABLE."""
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            proj_dir = root / "ld_inst_proj"
            # Put LD 1302 inside _old so is_old=1 is tested explicitly
            _make_xlsx(
                proj_dir / "_old" / "Listas_Obsoletos" / "&PR-A-LD 1302 (PT)_2.0.xlsx",
                {
                    "LD": [
                        ["DOC", "DESCRICAO", "STATUS"],
                        ["&PR-J-ZC 8001 (PT)", "AREA 510 - ELETROCENTRO INSTRUMENTACAO", "IFC"],
                        ["&PR-(510)-L-ZL 1001 (PT)", "AREA 510 - ISOMETRICOS DE TUBULACAO", "IFC"],
                    ]
                },
            )
            # Instrumentation LC with NETWORK and MCC-JB tabs
            _make_xlsx(
                proj_dir / "05. INSTRUMENTACAO" / "&PR-J-LC 8003_Rev.0.xlsx",
                {
                    "NETWORK": [
                        ["FROM", "TO", "CABLE"],
                        ["RM-2600", "ES-101", "CFO-RM2600-ES101"],
                    ],
                    "MCC-JB": [
                        ["FROM", "TO", "CABLE"],
                        ["LO", "PJ-03", "MCS(16P)-LO-PJ-03"],
                    ],
                },
            )
            pdf_path = proj_dir / "05. INSTRUMENTACAO" / "&PR-J-ZC 8001_Rev.0.pdf"
            _make_pdf(
                pdf_path,
                ["Ref &PR-L-ZL 1001"],
                annots_page1=["CFO-RM2600-ES101", "MCS(16P)-LO-PJ-03", "CFO-P2-A2"],
            )

            db_path = proj_dir / ".proj-index.sqlite"
            index_project(str(proj_dir), str(db_path), workers=1)
            rep_dir = proj_dir / ".proj-reports" / "out"
            conn = connect_db(str(db_path))
            try:
                generate_report(
                    conn,
                    str(rep_dir),
                    formats=("json", "html"),
                    profile_name="iec-61355",
                    scope=None,
                    with_crops=True,
                    max_crops=10,
                )
            finally:
                conn.close()

            model = json.loads((rep_dir / "report_model.json").read_text(encoding="utf-8"))
            area = next(a for a in model["areasSummary"] if a["doc_code"] == "&PR-J-ZC 8001")
            self.assertEqual(area["doc_title"], "AREA 510 - ELETROCENTRO INSTRUMENTACAO")

            miss = next(r for r in model["inventory"]["missingDocRefs"] if r["docRef"] == "&PR-L-ZL 1001")
            self.assertEqual(miss["doc_title"], "AREA 510 - ISOMETRICOS DE TUBULACAO")

            spots = {h["tag"]: h for h in area["interactivePages"][0]["hotspots"]}
            self.assertIn("CFO-RM2600-ES101", spots)
            self.assertEqual(spots["CFO-RM2600-ES101"]["kind"], "cable")
            self.assertIn("MCS(16P)-LO-PJ-03", spots)
            self.assertEqual(spots["MCS(16P)-LO-PJ-03"]["kind"], "cable")
            self.assertIn("CFO-P2-A2", spots)
            self.assertEqual(spots["CFO-P2-A2"]["kind"], "orphan_cable")

    def test_zero_annot_latest_pdf_inherits_prior_rev_and_same_page_section(self) -> None:
        """0-annot Rev 2.0 inherits SHX hotspots from Rev 1.0; same-page section callout links on p.1."""
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            proj_dir = root / "fallback_sec_proj"
            # Cable List for UP3-25
            _make_xlsx(
                proj_dir / "05. INSTRUMENTACAO" / "&PR-J-LC 8003_Rev.0.xlsx",
                {"UP": [["CIRC.", "COD. ENG"], ["UP3-25", "CMEPR34"]]},
            )
            # Rev 1.0 (EMISSAO-A) WITH SHX annots: inst_tag, cable, and same-page section cut
            p_old = proj_dir / "05. INSTRUMENTACAO" / "EMISSAO-A" / "&PR-J-ZC 8003 (PT)_1.0.pdf"
            p_old.parent.mkdir(parents=True, exist_ok=True)
            doc1 = pymupdf.open()
            pg1 = doc1.new_page(width=1200, height=800)
            pg1.add_freetext_annot(pymupdf.Rect(100, 100, 180, 120), "PT-8305")
            pg1.add_freetext_annot(pymupdf.Rect(200, 100, 280, 120), "UP3-25")
            pg1.add_freetext_annot(pymupdf.Rect(100, 200, 130, 225), "B")
            pg1.add_freetext_annot(pymupdf.Rect(800, 600, 960, 625), "%%UCORTE B-B")
            doc1.save(str(p_old))
            doc1.close()

            # Rev 2.0 (EMISSAO-B, latest) plotted with PDFSHX=0 -> ZERO annots!
            p_new = proj_dir / "05. INSTRUMENTACAO" / "EMISSAO-B" / "&PR-J-ZC 8003 (PT)_2.0.pdf"
            p_new.parent.mkdir(parents=True, exist_ok=True)
            doc2 = pymupdf.open()
            doc2.new_page(width=1200, height=800)
            doc2.save(str(p_new))
            doc2.close()

            db_path = proj_dir / ".proj-index.sqlite"
            index_project(str(proj_dir), str(db_path), workers=1)
            rep_dir = proj_dir / ".proj-reports" / "out"
            conn = connect_db(str(db_path))
            try:
                generate_report(
                    conn,
                    str(rep_dir),
                    formats=("json", "html"),
                    profile_name="iec-61355",
                    scope=None,
                    with_crops=True,
                    max_crops=10,
                )
            finally:
                conn.close()

            model = json.loads((rep_dir / "report_model.json").read_text(encoding="utf-8"))
            area = next(a for a in model["areasSummary"] if a["doc_code"] == "&PR-J-ZC 8003")
            self.assertIn("EMISSAO-B", area["rel_path"])
            self.assertEqual(area.get("annotFallbackRev"), "1.0")

            spots = area["interactivePages"][0]["hotspots"]
            tags = {h["tag"]: h for h in spots}
            self.assertIn("PT-8305", tags)
            self.assertIn("UP3-25", tags)
            self.assertEqual(tags["UP3-25"]["kind"], "cable")
            sec_spots = [h for h in spots if h.get("kind") == "section" and h["tag"] == "CORTE B-B"]
            self.assertGreaterEqual(len(sec_spots), 1)
            self.assertEqual(sec_spots[0]["targetPage"], 1)

    def test_zero_annot_pdf_enriched_from_same_rev_dwg_shx_plot(self) -> None:
        """0-annot Rev 2.0 PDF with same-rev .dwg sibling gets exact Rev 2.0 SHX coords instead of stale Rev 1.0."""
        from unittest.mock import patch
        from proj_cli.dwg_provider import _iso_paper_for_pdf_rect

        self.assertEqual(_iso_paper_for_pdf_rect(2384.0, 1684.0), ("ISO full bleed A1 (841.00 x 594.00 MM)", "L"))
        self.assertEqual(_iso_paper_for_pdf_rect(595.0, 842.0), ("ISO full bleed A4 (297.00 x 210.00 MM)", "P"))

        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            proj_dir = root / "dwg_shx_proj"
            proj_dir.mkdir(parents=True, exist_ok=True)

            # Rev 1.0 (EMISSAO-A) with OLD y=100..120
            p_old = proj_dir / "05. INSTRUMENTACAO" / "EMISSAO-A" / "&PR-J-ZC 8006 (PT)_1.0.pdf"
            p_old.parent.mkdir(parents=True, exist_ok=True)
            d1 = pymupdf.open()
            pg1 = d1.new_page(width=1200, height=800)
            pg1.add_freetext_annot(pymupdf.Rect(100, 100, 180, 120), "PT-8305")
            d1.save(str(p_old))
            d1.close()

            # Rev 2.0 (EMISSAO-B) plotted with PDFSHX=0 (0 annots) + same-rev .dwg sibling
            p_new = proj_dir / "05. INSTRUMENTACAO" / "EMISSAO-B" / "&PR-J-ZC 8006 (PT)_2.0.pdf"
            p_new.parent.mkdir(parents=True, exist_ok=True)
            d2 = pymupdf.open()
            d2.new_page(width=1200, height=800)
            d2.save(str(p_new))
            d2.close()
            p_dwg = p_new.with_suffix(".dwg")
            p_dwg.write_bytes(b"AC1032_DUMMY_DWG_REV2")

            # Synthetic SHX-plotted PDF representing Rev 2.0 DWG output (shifted y=320..340 inside rev cloud + new tag)
            plotted_pdf = root / "plotted_r2.pdf"
            dp = pymupdf.open()
            pgp = dp.new_page(width=1200, height=800)
            pgp.add_freetext_annot(pymupdf.Rect(100, 320, 180, 340), "PT-8305")
            pgp.add_freetext_annot(pymupdf.Rect(220, 400, 320, 420), "AE-0830")
            dp.save(str(plotted_pdf))
            dp.close()

            db_path = proj_dir / ".proj-index.sqlite"
            with patch("proj_cli.db.plot_dwg_shx_pdf", return_value=(str(plotted_pdf), "")) as mock_plot:
                stats = index_project(str(proj_dir), str(db_path), workers=1)
                self.assertEqual(mock_plot.call_count, 1)
                self.assertEqual(stats["shxEnrichedFromDwg"], 1)

            rep_dir = proj_dir / ".proj-reports" / "out"
            conn = connect_db(str(db_path))
            try:
                frow = conn.execute(
                    "SELECT annots FROM files WHERE is_latest = 1 AND ext = '.pdf' AND doc_code = '&PR-J-ZC 8006'"
                ).fetchone()
                self.assertEqual(frow["annots"], 2)
                generate_report(
                    conn,
                    str(rep_dir),
                    formats=("json", "html"),
                    profile_name="iec-61355",
                    scope=None,
                    with_crops=True,
                    max_crops=10,
                )
            finally:
                conn.close()

            model = json.loads((rep_dir / "report_model.json").read_text(encoding="utf-8"))
            area = next(a for a in model["areasSummary"] if a["doc_code"] == "&PR-J-ZC 8006")
            self.assertIsNone(area.get("annotFallbackRev"))
            spots = {h["tag"]: h for h in area["interactivePages"][0]["hotspots"]}
            self.assertIn("PT-8305", spots)
            self.assertIn("AE-0830", spots)
            # Must use Rev 2.0 shifted y=320/800=0.40, NOT stale Rev 1.0 y=100/800=0.125
            self.assertGreater(spots["PT-8305"]["normBbox"][1], 0.35)

    def test_ctt_cp_cr_cables_pnl_tags_and_prose_filter_on_2d_plan(self) -> None:
        """CTT/CP/CR/CBP cables + PNL-* panel tags are boxed; long prose descriptions are excluded."""
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            proj_dir = root / "coverage_proj"
            proj_dir.mkdir(parents=True, exist_ok=True)

            p_pdf = proj_dir / "05. INSTRUMENTACAO" / "&PR-J-ZC 8004 (PT)_2.0.pdf"
            p_pdf.parent.mkdir(parents=True, exist_ok=True)
            doc = pymupdf.open()
            pg = doc.new_page(width=1200, height=800)
            # Cables that previously had no box
            pg.add_freetext_annot(pymupdf.Rect(100, 100, 200, 120), "CTT-TE3616-1")
            pg.add_freetext_annot(pymupdf.Rect(100, 130, 180, 150), "CTT-TE65")
            pg.add_freetext_annot(pymupdf.Rect(100, 160, 200, 180), "CP-XSHH3801")
            pg.add_freetext_annot(pymupdf.Rect(100, 190, 190, 210), "CR-FV1-P1")
            pg.add_freetext_annot(pymupdf.Rect(100, 220, 190, 240), "CBP-TE1610")
            # Panel tags that previously missed inst_tag regex
            pg.add_freetext_annot(pymupdf.Rect(300, 100, 400, 120), "PNL-RM1601A")
            pg.add_freetext_annot(pymupdf.Rect(300, 130, 400, 150), "PNL-RM1601B")
            # Long prose descriptions that MUST NOT produce full-sentence tag boxes
            pg.add_freetext_annot(pymupdf.Rect(500, 100, 820, 120), "PAINEL DE SELAGEM DA BOMBA PUMP-101A")
            pg.add_freetext_annot(pymupdf.Rect(500, 130, 800, 150), "BOTOEIRA DE ABERTURA DA XV-201")
            doc.save(str(p_pdf))
            doc.close()

            db_path = proj_dir / ".proj-index.sqlite"
            index_project(str(proj_dir), str(db_path), workers=1)
            rep_dir = proj_dir / ".proj-reports" / "out"
            conn = connect_db(str(db_path))
            try:
                generate_report(
                    conn,
                    str(rep_dir),
                    formats=("json", "html"),
                    profile_name="iec-61355",
                    scope=None,
                    with_crops=True,
                    max_crops=10,
                )
            finally:
                conn.close()

            model = json.loads((rep_dir / "report_model.json").read_text(encoding="utf-8"))
            area = next(a for a in model["areasSummary"] if a["doc_code"] == "&PR-J-ZC 8004")
            spots = {h["tag"]: h for h in area["interactivePages"][0]["hotspots"]}

            for cable_tag in ("CTT-TE3616-1", "CTT-TE65", "CP-XSHH3801", "CR-FV1-P1", "CBP-TE1610"):
                self.assertIn(cable_tag, spots)
                self.assertEqual(spots[cable_tag]["kind"], "orphan_cable")

            self.assertIn("PNL-RM1601A", spots)
            self.assertIn("PNL-RM1601B", spots)
            self.assertEqual(spots["PNL-RM1601A"]["kind"], "inst")
            self.assertEqual(spots["PNL-RM1601B"]["kind"], "inst")

            # Prose descriptions must NOT emit hotspots for embedded PUMP-101A / XV-201
            self.assertNotIn("PUMP-101A", spots)
            self.assertNotIn("XV-201", spots)


class TestHookupAudit(unittest.TestCase):
    """Unit & integration tests for declarative hook-up engine (hookup_spec / hookup_extract / hookup_audit)."""

    _EXAMPLE_SPEC_PATH = Path(__file__).resolve().parent.parent / "src" / "proj_cli" / "profiles" / "hookup-example.json"

    @staticmethod
    def _make_typical_pdf(
        path: Path,
        bom_rows: List[tuple],
        instruments: List[tuple],
        notes: List[str],
        with_gridlines: bool = True,
    ) -> None:
        """Create a synthetic 2-page process/pneumatic typical PDF (1200x800) with CAD gridlines and SHX annots."""
        path.parent.mkdir(parents=True, exist_ok=True)
        doc = pymupdf.open()
        doc.new_page(width=1200, height=800)  # Cover (p.1)
        pg = doc.new_page(width=1200, height=800)  # Typical sheet (p.2)

        pg.add_freetext_annot(pymupdf.Rect(745, 60, 775, 74), "ITEM")
        pg.add_freetext_annot(pymupdf.Rect(750, 395, 830, 409), "INSTRUMENTO")
        pg.add_freetext_annot(pymupdf.Rect(834, 395, 910, 409), "VALVULA")
        pg.add_freetext_annot(pymupdf.Rect(930, 395, 1020, 409), "LOCALIZACAO")
        pg.add_freetext_annot(pymupdf.Rect(1040, 395, 1075, 409), "P&ID")
        pg.add_freetext_annot(pymupdf.Rect(1085, 395, 1130, 409), "OBS")
        pg.add_freetext_annot(pymupdf.Rect(745, 645, 800, 659), "NOTAS")

        row_h = 22.0
        y_top = 80.0
        if with_gridlines:
            for i in range(len(bom_rows) + 1):
                yl = y_top + i * row_h
                pg.draw_line(pymupdf.Point(739.7, yl), pymupdf.Point(1161.6, yl))

        for idx, (ino, dim, desc, cod, parc, ger) in enumerate(bom_rows):
            ya = y_top + idx * row_h + 4.0
            pg.add_freetext_annot(pymupdf.Rect(748, ya, 764, ya + 14), str(ino))
            if dim:
                pg.add_freetext_annot(pymupdf.Rect(772, ya, 820, ya + 20), dim)
            pg.add_freetext_annot(pymupdf.Rect(828, ya, 940, ya + 20), desc)
            if cod:
                pg.add_freetext_annot(pymupdf.Rect(1008, ya, 1085, ya + 14), cod)
            if parc:
                pg.add_freetext_annot(pymupdf.Rect(1092, ya, 1122, ya + 14), parc)
            pg.add_freetext_annot(pymupdf.Rect(1128, ya, 1180, ya + 14), ger)

        for idx, (tag, loc, pid, obs) in enumerate(instruments):
            yi = 415.0 + idx * 18.0
            pg.add_freetext_annot(pymupdf.Rect(755, yi, 825, yi + 12), tag)
            if loc:
                pg.add_freetext_annot(pymupdf.Rect(932, yi, 1025, yi + 12), loc)
            if pid:
                pg.add_freetext_annot(pymupdf.Rect(1042, yi, 1075, yi + 12), pid)
            if obs:
                pg.add_freetext_annot(pymupdf.Rect(1088, yi, 1150, yi + 12), obs)

        for idx, note in enumerate(notes):
            yn = 660.0 + idx * 16.0
            pg.add_freetext_annot(pymupdf.Rect(748, yn, 1150, yn + 12), note)

        doc.save(str(path))
        doc.close()

    @staticmethod
    def _make_elec_typical_pdf(path: Path) -> None:
        """Create a synthetic 2-page electrical typical PDF (portrait 620x840)."""
        path.parent.mkdir(parents=True, exist_ok=True)
        doc = pymupdf.open()
        doc.new_page(width=620, height=840)
        pg = doc.new_page(width=620, height=840)

        pg.add_freetext_annot(pymupdf.Rect(120, 30, 480, 50), "ELECTRICAL TRANSMITTER TYPICAL")
        pg.add_freetext_annot(pymupdf.Rect(335, 110, 390, 122), "PT-100")
        pg.add_freetext_annot(pymupdf.Rect(405, 110, 510, 122), "UNIT-A")
        pg.add_freetext_annot(pymupdf.Rect(540, 110, 585, 122), "PID-101")

        for yl in (460.0, 482.0, 504.0):
            pg.draw_line(pymupdf.Point(65.0, yl), pymupdf.Point(580.0, yl))
        pg.add_freetext_annot(pymupdf.Rect(70, 534, 95, 546), "ITEM")
        pg.add_freetext_annot(pymupdf.Rect(72, 487, 90, 499), "1")
        pg.add_freetext_annot(pymupdf.Rect(110, 487, 170, 499), '3/4"')
        pg.add_freetext_annot(pymupdf.Rect(190, 487, 390, 499), "CABLE GLAND SS316")
        pg.add_freetext_annot(pymupdf.Rect(490, 487, 535, 499), "CG-34")
        pg.add_freetext_annot(pymupdf.Rect(545, 487, 575, 499), "2 ea")

        doc.save(str(path))
        doc.close()

    @staticmethod
    def _make_quote_pdf(path: Path, rows: List[tuple], header_text: str = "SUPPLIER FITTINGS QUOTE") -> None:
        """Create a synthetic supplier quote PDF with horizontal table lines and text words."""
        path.parent.mkdir(parents=True, exist_ok=True)
        doc = pymupdf.open()
        pg = doc.new_page(width=595, height=842)
        pg.insert_text(pymupdf.Point(50, 40), header_text, fontsize=10)

        y_top = 80.0
        row_h = 24.0
        for i in range(len(rows) + 1):
            yl = y_top + i * row_h
            pg.draw_line(pymupdf.Point(46.0, yl), pymupdf.Point(545.0, yl))

        for idx, (item_no, code, desc, qty_s) in enumerate(rows):
            yt = y_top + idx * row_h + 15.0
            pg.insert_text(pymupdf.Point(55, yt), str(item_no), fontsize=9)
            pg.insert_text(pymupdf.Point(170, yt), code, fontsize=9)
            pg.insert_text(pymupdf.Point(242, yt), desc, fontsize=9)
            pg.insert_text(pymupdf.Point(455, yt), qty_s, fontsize=9)

        doc.save(str(path))
        doc.close()

    def test_hookup_helpers_with_declarative_example_spec(self) -> None:
        from proj_cli.hookup import (
            canonical_bom_key,
            expand_tag_keys,
            infer_area_from_location,
            load_hookup_spec,
            norm_code,
        )

        spec = load_hookup_spec(self._EXAMPLE_SPEC_PATH)
        self.assertIsNotNone(spec)
        assert spec is not None

        self.assertEqual(expand_tag_keys("PT/FT-100"), ["PT100", "FT100"])
        self.assertEqual(expand_tag_keys("2 QY-200"), ["QY200"])
        self.assertEqual(expand_tag_keys("-"), [])

        # Declarative equivalences & suffix stripping come solely from JSON spec
        self.assertEqual(norm_code("FTG-12-8-CLEAN", spec), "FTG-12-1-8")
        self.assertEqual(norm_code("VLV-25-ALT-SC", spec), "VLV-25-STD")
        self.assertEqual(norm_code("TUB-06-089-CLEAN", spec), 'TUBING 1/4" x 0.035" (0.89mm)')
        # Without spec, no project-specific aliasing occurs
        self.assertEqual(norm_code("FTG-12-8-CLEAN"), "FTG-12-8-CLEAN")

        self.assertEqual(
            canonical_bom_key("TYP-9001", 2, "MALE CONNECTOR", '1/2"', "FTG-12-8", spec=spec, doc_id="TYP-PNEUM"),
            "FTG-12-1-8 [PNEUM]",
        )
        self.assertEqual(
            canonical_bom_key("TYP-9002", 3, "MALE CONNECTOR", '1/2"', "FTG-12-8", spec=spec, doc_id="TYP-PROC"),
            "FTG-12-1-8",
        )
        self.assertEqual(
            canonical_bom_key("TYP-9001", 2, "TUBING 316L", '1/2" x 0.049"', "", spec=spec, doc_id="TYP-PNEUM"),
            'TUBING 1/2" x 0.049" (1.24mm) [PNEUM]',
        )
        self.assertEqual(
            canonical_bom_key("TYP-9002", 4, "3-VALVE MANIFOLD", '1/2"', "BY_CLIENT", spec=spec, doc_id="TYP-PROC"),
            "BY_CLIENT",
        )
        self.assertEqual(
            canonical_bom_key("TYP-9002", 12, "HYDRAULIC HOSE", '1 1/2"', "", spec=spec, doc_id="TYP-PROC"),
            "HOSE-1.5-3M",
        )

        self.assertEqual(infer_area_from_location("UNIT-A", "PT-100", spec=spec)[0], "100")
        self.assertEqual(infer_area_from_location("TANK-200", "LT-200", spec=spec)[0], "200")
        self.assertEqual(infer_area_from_location("CONTROL ROOM", "", spec=spec)[0], "300")
        self.assertEqual(infer_area_from_location("UNIT-A", "PT-100"), ("", ""))

    def test_typical_pdf_cad_gridline_snap_and_non_overlapping_boxes(self) -> None:
        from proj_cli.hookup import load_hookup_spec, parse_typical_pdf

        spec = load_hookup_spec(self._EXAMPLE_SPEC_PATH)
        assert spec is not None

        with tempfile.TemporaryDirectory() as td:
            pdf_path = Path(td) / "TYP-9002_Rev.0.pdf"
            self._make_typical_pdf(
                pdf_path,
                bom_rows=[
                    (1, '1/2"', "MALE CONNECTOR SS316", "FTG-12-8", "2 ea", "40 ea"),
                    (2, '1/2"', "BALL VALVE SS316", "VLV-25-ALT", "1 ea", "16 ea"),
                ],
                instruments=[("PT/FT-100", "UNIT-A", "PID-101", "")],
                notes=["REQUIRES CLEAN SERVICE SPEC-CLEAN-01"],
                with_gridlines=True,
            )

            pages = parse_typical_pdf(str(pdf_path), "TYP-9002_Rev.0.pdf", "TYP-9002", spec=spec, doc_id="TYP-PROC")
            self.assertEqual(len(pages), 1)
            pg0 = pages[0]
            self.assertTrue(pg0["specialService"])
            self.assertEqual(len(pg0["bom"]), 2)

            b0, b1 = pg0["bom"][0], pg0["bom"][1]
            self.assertEqual(b0["key"], "FTG-12-1-8")
            self.assertEqual(b0["qty"], 40.0)
            self.assertEqual(b0["unit"], "pç")
            self.assertEqual(b1["key"], "VLV-25-STD")
            self.assertEqual(b1["qty"], 16.0)

            x0_0, y0_0, x1_0, y1_0 = [float(v) for v in b0["bbox"].split(",")]
            x0_1, y0_1, x1_1, y1_1 = [float(v) for v in b1["bbox"].split(",")]
            self.assertAlmostEqual(y0_0, 80.6, places=1)
            self.assertAlmostEqual(y1_0, 101.4, places=1)
            self.assertAlmostEqual(y0_1, 102.6, places=1)
            self.assertAlmostEqual(y1_1, 123.4, places=1)
            self.assertLess(y1_0, y0_1)
            self.assertGreaterEqual(x0_0, 739.7)
            self.assertLessEqual(x1_0, 1161.6)
            self.assertIsNotNone(b0["normBbox"])
            self.assertLess(b0["normBbox"][3], b1["normBbox"][1])

    def test_build_hookup_audit_declarative_profile_auto_catalog_and_report(self) -> None:
        import re
        import subprocess
        from proj_cli.hookup import build_hookup_audit

        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            proj_dir = root / "hookup_proj"
            self._make_typical_pdf(
                proj_dir / "05. INSTRUMENTATION" / "TYP-9002_Rev.0.pdf",
                bom_rows=[
                    (1, '1/2"', "MALE CONNECTOR", "FTG-12-8", "2 ea", "40 ea"),
                    (2, '1/4"', "MALE CONNECTOR", "FTG-06-1-4", "2 ea", "12 ea"),
                ],
                instruments=[("PT/FT-100", "UNIT-A", "PID-101", "")],
                notes=["REQUIRES CLEAN SERVICE"],
            )
            self._make_typical_pdf(
                proj_dir / "05. INSTRUMENTATION" / "TYP-9001_Rev.0.pdf",
                bom_rows=[
                    (1, '1/2"', "MALE CONNECTOR", "FTG-12-8", "1 ea", "18 ea"),
                ],
                instruments=[("PV-200A", "TANK-200", "PID-201", "")],
                notes=["INSTRUMENT AIR"],
            )
            self._make_elec_typical_pdf(proj_dir / "05. INSTRUMENTATION" / "TYP-9006_Rev.0.pdf")

            # Decoy quote alphabetically first — contentMatchRegex must reject it
            _make_pdf(
                proj_dir / "02 - Quotes" / "001_TRANSFORMER_QUOTE.pdf",
                ["COMMERCIAL QUOTE DRY TRANSFORMER 1500kVA"],
            )
            self._make_quote_pdf(
                proj_dir / "02 - Quotes" / "20260101_FITTINGS_QUOTE.pdf",
                rows=[
                    (1, "FTG-12-1-8-CLEAN", "MALE CONNECTOR 1/2", "40"),
                    (2, "FTG-06-1-4-CLEAN", "MALE CONNECTOR 1/4", "24"),
                ],
                header_text="FITTINGS AND TUBING QUOTE FTG-12 FTG-06",
            )

            db_path = proj_dir / ".proj-index.sqlite"
            index_project(str(proj_dir), str(db_path), workers=1)
            rep_dir = proj_dir / ".proj-reports" / "out"
            conn = connect_db(str(db_path))
            try:
                # 1) Without declarative spec, build_hookup_audit returns None (no hidden project rules)
                self.assertIsNone(build_hookup_audit(conn, str(proj_dir)))

                # 2) Explicit JSON spec (--hookup-spec)
                audit = build_hookup_audit(conn, str(proj_dir), spec=self._EXAMPLE_SPEC_PATH)
                self.assertIsNotNone(audit)
                assert audit is not None

                self.assertIn("20260101_FITTINGS_QUOTE.pdf", audit["summary"]["vendorQuoteRelPath"])
                self.assertNotIn("001_TRANSFORMER_QUOTE.pdf", audit["summary"]["vendorQuoteRelPath"])
                self.assertEqual(audit["summary"]["totalItems"], 5)

                by_key = {it["key"]: it for it in audit["items"]}
                self.assertEqual(by_key["FTG-12-1-8"]["qtdTypical"], 40.0)
                self.assertEqual(by_key["FTG-12-1-8"]["qtdQuoted"], 40.0)
                self.assertEqual(by_key["FTG-12-1-8"]["delta"], 0.0)
                self.assertEqual(by_key["FTG-12-1-8"]["status"], "OK")

                self.assertEqual(by_key["FTG-06-1-4"]["qtdTypical"], 12.0)
                self.assertEqual(by_key["FTG-06-1-4"]["qtdQuoted"], 24.0)
                self.assertEqual(by_key["FTG-06-1-4"]["delta"], 12.0)
                self.assertEqual(by_key["FTG-06-1-4"]["status"], "A_MAIS")

                self.assertEqual(by_key["FTG-12-1-8 [PNEUM]"]["qtdTypical"], 18.0)
                self.assertEqual(by_key["FTG-12-1-8 [PNEUM]"]["qtdQuoted"], 0.0)
                self.assertEqual(by_key["FTG-12-1-8 [PNEUM]"]["status"], "FALTANDO")

                self.assertEqual(by_key["BY_CLIENT"]["status"], "OWNER")
                self.assertEqual(by_key['TUBING 1/4" x 0.035" (0.89mm)']["status"], "FORA_SPEC")

                # 3) Profile with embedded 'hookup' section + omitted catalog synthesizes items automatically
                minimal_profile = json.loads(self._EXAMPLE_SPEC_PATH.read_text(encoding="utf-8"))
                minimal_profile["catalog"] = []
                prof_audit = build_hookup_audit(conn, str(proj_dir), profile={"hookup": minimal_profile})
                self.assertIsNotNone(prof_audit)
                assert prof_audit is not None
                self.assertEqual(prof_audit["summary"]["totalItems"], 3)

                sd = audit["sensorDossier"]
                self.assertIn("PT100", sd)
                self.assertIn("FT100", sd)
                self.assertTrue(sd["PT100"]["specialService"])
                self.assertEqual(sd["PT100"]["areaCode"], "100")
                kinds = {t["kind"] for t in sd["PT100"]["typicals"]}
                self.assertIn("Process", kinds)
                self.assertIn("Electrical", kinds)

                p2d_codes = {d["doc_code"] for d in audit["p2dDocs"]}
                self.assertTrue(any("TYP-9001" in c for c in p2d_codes))
                self.assertTrue(any("TYP-9002" in c for c in p2d_codes))
                self.assertTrue(any("TYP-9006" in c for c in p2d_codes))
                self.assertIn("QUOTE (Tubing)", p2d_codes)
                for d in audit["p2dDocs"]:
                    self.assertEqual(d["p2dGroup"], "03 · Hook-up Typicals & Quote")
            finally:
                conn.close()

            # 4) Full CLI `report --hookup-spec` integration
            buf = io.StringIO()
            with redirect_stdout(buf):
                rc = cli_main([
                    "report",
                    str(proj_dir),
                    "--hookup-spec",
                    str(self._EXAMPLE_SPEC_PATH),
                    "--format",
                    "json,html",
                    "--out-dir",
                    str(rep_dir),
                    "--with-crops",
                    "--max-crops",
                    "40",
                ])
            self.assertEqual(rc, 0)
            model = json.loads((rep_dir / "report_model.json").read_text(encoding="utf-8"))
            self.assertIn("hookupAudit", model)
            self.assertIsNotNone(model["hookupAudit"])
            self.assertGreaterEqual(len(model["hookupAudit"].get("p2dAreas", [])), 4)

            html_text = (rep_dir / "report.html").read_text(encoding="utf-8")
            for needle in (
                'data-mode="hookup"',
                "exportHkBtn",
                "Hookup_Audit",
                "renderSensorDossierHtml",
                "Special Clean Service",
                "03 · Hook-up Typicals & Quote",
            ):
                self.assertIn(needle, html_text)

            if shutil.which("node"):
                scripts = re.findall(r"<script>(.*?)</script>", html_text, flags=re.S)
                self.assertTrue(scripts)
                js_tmp = rep_dir / "_check_hookup_report.js"
                js_tmp.write_text("\n".join(scripts), encoding="utf-8")
                res = subprocess.run(["node", "--check", str(js_tmp)], capture_output=True, text=True)
                self.assertEqual(res.returncode, 0, msg=res.stderr)

    def test_profile_driven_keyplan_links(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            proj_dir = root / "kp_proj"
            p1 = proj_dir / "01 - Layouts" / "&PR-J-ZC 9001_Rev.0.pdf"
            p2 = proj_dir / "01 - Layouts" / "&PR-J-ZC 9002_Rev.0.pdf"
            p1.parent.mkdir(parents=True, exist_ok=True)
            for path, area_lbl in ((p1, "100"), (p2, "200")):
                d = pymupdf.open()
                pg = d.new_page(width=1000, height=700)
                pg.insert_text(pymupdf.Point(860, 480), "100" if area_lbl == "200" else "200", fontsize=12)
                d.save(str(path))
                d.close()

            prof_path = root / "kp_profile.json"
            prof_path.write_text(
                json.dumps({
                    "name": "custom-kp",
                    "extends": "iec-61355",
                    "keyplan": {
                        "docCodeRegex": "&[A-Z]{2,4}-([EJ])-ZC\\s*900([1-2])\\b",
                        "disciplineRegex": "&[A-Z]{2,4}-([EJ])-",
                        "defaultDiscipline": "J",
                        "suffixToArea": {"1": "100", "2": "200"},
                        "titleBlockBounds": [0.78, 0.54, 0.99, 0.88],
                    },
                }),
                encoding="utf-8",
            )
            db_path = proj_dir / ".proj-index.sqlite"
            index_project(str(proj_dir), str(db_path), workers=1, profile_name=str(prof_path))
            conn = connect_db(str(db_path))
            try:
                rep_dir = proj_dir / ".proj-reports" / "out"
                # Default profile (no keyplan) emits 0 keyplan hotspots
                generate_report(conn, str(rep_dir / "none"), formats=("json",), profile_name="iec-61355", with_crops=True, max_crops=5)
                m_none = json.loads((rep_dir / "none" / "report_model.json").read_text(encoding="utf-8"))
                kp_none = [h for a in m_none["areasSummary"] for pg in a.get("interactivePages", []) for h in pg.get("hotspots", []) if h.get("kind") == "keyplan"]
                self.assertEqual(len(kp_none), 0)

                # Wait: report reads profile path via model["meta"]["profileUsed"] — pass custom JSON path
                generate_report(conn, str(rep_dir / "kp"), formats=("json",), profile_name=str(prof_path), with_crops=True, max_crops=5)
                m_kp = json.loads((rep_dir / "kp" / "report_model.json").read_text(encoding="utf-8"))
                kp_spots = [h for a in m_kp["areasSummary"] for pg in a.get("interactivePages", []) for h in pg.get("hotspots", []) if h.get("kind") == "keyplan"]
                self.assertEqual(len(kp_spots), 2)
                self.assertEqual({h["targetDocCode"] for h in kp_spots}, {"&PR-J-ZC 9001", "&PR-J-ZC 9002"})
            finally:
                conn.close()


class TestDiffRev(unittest.TestCase):
    def test_diff_rev_two_sqlite_dbs_standalone_and_determinism(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            rev0 = root / "rev0"
            rev1 = root / "rev1"

            # --- Rev 0 ---
            _make_pdf(rev0 / "&PR-J-ZC 8002_Rev.0.pdf", ["Area 8002 TT-202"])
            _make_pdf(
                rev0 / "&PR-J-ZC 8003_Rev.0.pdf",
                ["Area 8003"],
                annots_page1=["PIT-101", "JB-101"],
            )
            _make_pdf(rev0 / "&PR-J-ZH 9001_Rev.0.pdf", ["Tipico fixo"])
            _make_xlsx(
                rev0 / "&PR-E-LB 9002_Rev.0.xlsx",
                {
                    "Lista": [
                        ["ITEM", "AGRUPAMENTO", "CÓD. ENG.", "DESCRIÇÃO"],
                        ["1", "Instrumentação", "CBL-001", "Cabo 1 par 1.5mm2"],
                        ["2", "Instrumentação", "CBL-002", "Cabo 2 pares 1.5mm2"],
                        ["3", "Instrumentação", "SUP-100", "Suporte padrao inox"],
                    ]
                },
            )
            _make_xlsx(
                rev0 / "&PR-J-LC 8001_Rev.0.xlsx",
                {
                    "LC_Planilhada": [
                        ["TAG", "TAG_CABO", "COD. ENG", "COMP", "BOBINA_CABO"],
                        ["PIT-101", "CSUV101A", "CBL-001", "50", "SITE CONSTRUCTOR"],
                    ]
                },
            )

            # --- Rev 1 ---
            # 8002 removed; 8003 changed (Rev.1, 2 pages, extra annot); 8004 added; ZH 9001 unchanged (exact copy)
            _make_pdf(
                rev1 / "&PR-J-ZC 8003_Rev.1.pdf",
                ["Area 8003 Rev 1", "Sheet 2"],
                annots_page1=["PIT-101", "JB-101", "FIT-301"],
            )
            _make_pdf(
                rev1 / "&PR-J-ZC 8004_Rev.0.pdf",
                ["Area 8004 PIT-101"],
                annots_page1=["CSUV301A"],
            )
            shutil.copy2(rev0 / "&PR-J-ZH 9001_Rev.0.pdf", rev1 / "&PR-J-ZH 9001_Rev.0.pdf")
            _make_xlsx(
                rev1 / "&PR-E-LB 9002_Rev.1.xlsx",
                {
                    "Lista": [
                        ["ITEM", "AGRUPAMENTO", "CÓD. ENG.", "DESCRIÇÃO"],
                        ["1", "Instrumentação", "CBL-001", "Cabo 1 par 1.5mm2 blindado"],
                        ["2", "Instrumentação", "CBL-003", "Cabo 4 pares 1.5mm2"],
                        ["3", "Instrumentação", "SUP-100", "Suporte padrao inox"],
                    ]
                },
            )
            _make_xlsx(
                rev1 / "&PR-J-LC 8001_Rev.1.xlsx",
                {
                    "LC_Planilhada": [
                        ["TAG", "TAG_CABO", "COD. ENG", "COMP", "BOBINA_CABO"],
                        ["PIT-101", "CSUV101A", "CBL-001", "75", "SITE CONSTRUCTOR"],
                        ["FIT-301", "CSUV301A", "CBL-001", "25", "SITE CONSTRUCTOR"],
                    ]
                },
            )

            db0 = rev0 / ".proj-index.sqlite"
            db1 = rev1 / ".proj-index.sqlite"
            index_project(str(rev0), str(db0), workers=1)
            index_project(str(rev1), str(db1), workers=1)

            # Run CLI twice and verify byte-for-byte deterministic output
            buf1 = io.StringIO()
            with redirect_stdout(buf1):
                rc1 = cli_main(["diff-rev", str(db0), str(db1)])
            buf2 = io.StringIO()
            with redirect_stdout(buf2):
                rc2 = cli_main(["diff-rev", str(db0), str(db1)])
            self.assertEqual(rc1, 0)
            self.assertEqual(rc2, 0)
            self.assertEqual(buf1.getvalue(), buf2.getvalue())

            payload = json.loads(buf1.getvalue())
            self.assertTrue(payload["ok"])
            self.assertEqual(payload["verb"], "diff-rev")
            data = payload["data"]
            self.assertTrue(data["hasChanges"])

            # Drawings diff
            d_added = {d["key"] for d in data["drawings"]["added"]}
            d_removed = {d["key"] for d in data["drawings"]["removed"]}
            d_changed = {d["key"]: d["changes"] for d in data["drawings"]["changed"]}
            self.assertEqual(d_added, {"&PR-J-ZC 8004"})
            self.assertEqual(d_removed, {"&PR-J-ZC 8002"})
            self.assertIn("&PR-J-ZC 8003", d_changed)
            self.assertEqual(d_changed["&PR-J-ZC 8003"]["rev"], {"from": "0", "to": "1"})
            self.assertEqual(d_changed["&PR-J-ZC 8003"]["pages"], {"from": 1, "to": 2})
            self.assertEqual(data["summary"]["drawings"]["unchanged"], 1)

            # Tags diff
            t_added = {t["tag"] for t in data["tags"]["added"]}
            t_removed = {t["tag"] for t in data["tags"]["removed"]}
            t_changed = {t["tag"]: t for t in data["tags"]["changed"]}
            self.assertIn("FIT-301", t_added)
            self.assertIn("CSUV301A", t_added)
            self.assertIn("TT-202", t_removed)
            self.assertIn("PIT-101", t_changed)
            self.assertEqual(t_changed["PIT-101"]["addedDocs"], ["&PR-J-ZC 8004"])

            # BOM diff
            b_added = {b["codigo"] for b in data["bom"]["added"]}
            b_removed = {b["codigo"] for b in data["bom"]["removed"]}
            b_changed = {b["codigo"]: b["changes"] for b in data["bom"]["changed"]}
            self.assertEqual(b_added, {"CBL-003"})
            self.assertEqual(b_removed, {"CBL-002"})
            self.assertIn("CBL-001", b_changed)
            self.assertIn("descricao", b_changed["CBL-001"])
            self.assertEqual(b_changed["CBL-001"]["qty"], {"from": 50.0, "to": 100.0, "delta": 50.0})
            self.assertEqual(b_changed["CBL-001"]["occurrences"], {"from": 1, "to": 2, "delta": 1})
            self.assertEqual(data["summary"]["bom"]["unchanged"], 1)

            # Standalone SQLite DBs (original project dirs deleted) still diff drawings, tags, AND BOM chunks!
            copy0 = root / "standalone_0.sqlite"
            copy1 = root / "standalone_1.sqlite"
            shutil.copy2(db0, copy0)
            shutil.copy2(db1, copy1)
            shutil.rmtree(rev0)
            shutil.rmtree(rev1)

            rc_st, out_st = _run_cli(["diff-rev", str(copy0), str(copy1)])
            self.assertEqual(rc_st, 0)
            st_bom_added = {b["codigo"] for b in out_st["data"]["bom"]["added"]}
            st_bom_removed = {b["codigo"] for b in out_st["data"]["bom"]["removed"]}
            self.assertEqual(st_bom_added, {"CBL-003"})
            self.assertEqual(st_bom_removed, {"CBL-002"})
            self.assertTrue(any(b["codigo"] == "CBL-001" for b in out_st["data"]["bom"]["changed"]))

    def test_diff_rev_json_snapshots_report_model_and_in_db_emissions(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)

            # 1. Native JSON snapshots
            snap_a = root / "snap_a.json"
            snap_b = root / "snap_b.json"
            snap_a.write_text(
                json.dumps(
                    {
                        "drawings": [{"key": "DWG-01", "rev": "0", "pages": 1, "sha256": "aaa111"}],
                        "tags": [{"tag": "PT-100", "kind": "inst_tag", "docs": ["DWG-01"]}],
                        "bom": [{"codigo": "MAT-1", "descricao": "Valvula 1/2", "qty": 4, "unit": "Un"}],
                    }
                ),
                encoding="utf-8",
            )
            snap_b.write_text(
                json.dumps(
                    {
                        "drawings": [
                            {"key": "DWG-01", "rev": "1", "pages": 2, "sha256": "bbb222"},
                            {"key": "DWG-02", "rev": "0", "pages": 1, "sha256": "ccc333"},
                        ],
                        "tags": [
                            {"tag": "PT-100", "kind": "inst_tag", "docs": ["DWG-01", "DWG-02"]},
                            {"tag": "FT-200", "kind": "inst_tag", "docs": ["DWG-02"]},
                        ],
                        "bom": [{"codigo": "MAT-1", "descricao": "Valvula 1/2", "qty": 6, "unit": "Un"}],
                    }
                ),
                encoding="utf-8",
            )

            rc_sn, out_sn = _run_cli(["diff-rev", str(snap_a), str(snap_b), "--only", "tags,bom"])
            self.assertEqual(rc_sn, 0)
            self.assertNotIn("drawings", out_sn["data"])
            self.assertEqual(out_sn["data"]["summary"]["tags"]["added"], 1)
            self.assertEqual(out_sn["data"]["summary"]["tags"]["changed"], 1)
            self.assertEqual(out_sn["data"]["bom"]["changed"][0]["changes"]["qty"]["delta"], 2.0)

            # Invalid --only section returns ok=False cleanly
            rc_bad, out_bad = _run_cli(["diff-rev", str(snap_a), str(snap_b), "--only", "bogus"])
            self.assertEqual(rc_bad, 1)
            self.assertFalse(out_bad["ok"])

            # 2. In-DB emission diff (EMISSAO-A vs EMISSAO-B inside a single SQLite DB)
            proj_dir = root / "single_proj"
            _make_pdf(proj_dir / "EMISSAO-A" / "&PR-J-ZC 8003_Rev.0.pdf", ["Layout Rev 0 PIT-101"])
            _make_pdf(proj_dir / "EMISSAO-B" / "&PR-J-ZC 8003_Rev.1.pdf", ["Layout Rev 1 PIT-101 FIT-202"])
            db_path = proj_dir / ".proj-index.sqlite"
            index_project(str(proj_dir), str(db_path), workers=1)

            rc_em, out_em = _run_cli(["diff-rev", "EMISSAO-A", "EMISSAO-B", "--db", str(db_path)])
            self.assertEqual(rc_em, 0)
            self.assertEqual(out_em["data"]["base"]["kind"], "db_scope")
            self.assertEqual(out_em["data"]["summary"]["drawings"]["changed"], 1)
            self.assertEqual([t["tag"] for t in out_em["data"]["tags"]["added"]], ["FIT-202"])

    def test_diff_rev_inline_cap_9500_bytes_and_out_file(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            snap_a = root / "large_a.json"
            snap_b = root / "large_b.json"

            snap_a.write_text(
                json.dumps({"drawings": [], "tags": [], "bom": []}),
                encoding="utf-8",
            )
            snap_b.write_text(
                json.dumps(
                    {
                        "drawings": [
                            {
                                "key": f"&PR-J-ZC {8000 + i}",
                                "doc_code": f"&PR-J-ZC {8000 + i}",
                                "rel_path": f"EMISSAO-B/&PR-J-ZC {8000 + i}_Rev.0.pdf",
                                "rev": "0",
                                "pages": 1,
                                "sha256": f"{i:016x}",
                            }
                            for i in range(60)
                        ],
                        "tags": [
                            {"tag": f"PIT-{1000 + i}", "kind": "inst_tag", "docs": [f"&PR-J-ZC {8000 + (i % 60)}"]}
                            for i in range(180)
                        ],
                        "bom": [
                            {
                                "codigo": f"MAT-{1000 + i}",
                                "descricao": f"Material sintetico para teste de cap inline numero {i}",
                                "qty": float(i + 1),
                                "unit": "Un",
                            }
                            for i in range(120)
                        ],
                    }
                ),
                encoding="utf-8",
            )

            # Inline call must stay strictly <= 9500 UTF-8 bytes and remain valid structured JSON
            buf = io.StringIO()
            with redirect_stdout(buf):
                rc = cli_main(["diff-rev", str(snap_a), str(snap_b)])
            self.assertEqual(rc, 0)
            raw_stdout = buf.getvalue()
            self.assertLessEqual(len(raw_stdout.encode("utf-8")), 9500)

            parsed = json.loads(raw_stdout)
            self.assertTrue(parsed["ok"])
            self.assertTrue(parsed["data"]["truncated"])
            self.assertEqual(parsed["data"]["summary"]["drawings"]["added"], 60)
            self.assertEqual(parsed["data"]["summary"]["tags"]["added"], 180)
            self.assertEqual(parsed["data"]["summary"]["bom"]["added"], 120)
            spill_path = Path(parsed["data"]["spillPath"])
            self.assertTrue(spill_path.is_file())
            full_spilled = json.loads(spill_path.read_text(encoding="utf-8"))
            self.assertEqual(len(full_spilled["data"]["tags"]["added"]), 180)
            self.assertEqual(len(full_spilled["data"]["bom"]["added"]), 120)

            # --out writes full untruncated JSON and emits compact summary
            out_file = root / "full_diff.json"
            rc_out, out_summary = _run_cli(["diff-rev", str(snap_a), str(snap_b), "--out", str(out_file)])
            self.assertEqual(rc_out, 0)
            self.assertTrue(out_summary["ok"])
            self.assertEqual(Path(out_summary["writtenTo"]).resolve(), out_file.resolve())
            full_written = json.loads(out_file.read_text(encoding="utf-8"))
            self.assertEqual(len(full_written["data"]["drawings"]["added"]), 60)
            self.assertEqual(len(full_written["data"]["tags"]["added"]), 180)
            self.assertEqual(len(full_written["data"]["bom"]["added"]), 120)


class TestIoAudit(unittest.TestCase):
    def _write_manifest(self, path: Path, signals: List[Dict], *, wrap_envelope: bool = False) -> None:
        manifest = {
            "schema": "io-manifest/v1",
            "source": {
                "cli": "codesys",
                "version": "1.0.0",
                "project": "TestPlant",
                "deterministic": True,
            },
            "devices": [{"id": "PLC_01", "name": "MainPLC", "type": "plc"}],
            "signals": signals,
        }
        payload = {"ok": True, "verb": "io-manifest", "data": manifest} if wrap_envelope else manifest
        path.write_text(json.dumps(payload, indent=2), encoding="utf-8")

    def test_clean_audit_passes_strict(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            _make_xlsx(
                root / "01_IO_List.xlsx",
                {
                    "IO": [
                        ["TAG", "ADDRESS", "DIRECTION", "DATATYPE"],
                        ["LIT_101_PV", "%IW64", "AI", "INT"],
                        ["PUMP_01_CMD", "%QX0.0", "DO", "BOOL"],
                    ]
                },
            )
            _make_pdf(root / "02_PID.pdf", ["Loop drawing: LIT_101_PV %IW64 AI"])
            index_project(str(root), str(root / ".proj-index.sqlite"), workers=1)

            manifest = root / "manifest.json"
            self._write_manifest(
                manifest,
                [
                    {"tag": "LIT_101_PV", "address": "%IW64", "direction": "AI", "dataType": "INT"},
                    {"tag": "PUMP_01_CMD", "address": "%QX0.0", "direction": "DO", "dataType": "BOOL"},
                ],
                wrap_envelope=True,
            )

            rc, out = _run_cli(["io-audit", "--manifest", str(manifest), "--dir", str(root), "--strict"])
            self.assertEqual(rc, 0)
            self.assertTrue(out["ok"])
            self.assertTrue(out["data"]["passed"])
            self.assertEqual(out["data"]["summary"]["issueCount"], 0)
            self.assertEqual(out["data"]["summary"]["matched"], 2)
            self.assertEqual(out["data"]["issues"], [])

    def test_seeded_defects_sorted_and_strict_exit(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            _make_xlsx(
                root / "01_IO_List.xlsx",
                {
                    "IO": [
                        ["TAG", "ADDRESS", "DIRECTION"],
                        ["LIT_101_PV", "%IW64", "AI"],
                        ["PIT_201_PV", "%IW99", "AI"],  # ADDRESS_MISMATCH vs %IW66
                        ["VALVE_01_CMD", "%QX0.1", "DI"],  # DIRECTION_MISMATCH vs DO
                        ["DOC_ONLY_TAG", "%IX1.0", "DI"],  # MISSING_IN_PLC
                    ]
                },
            )
            # Also include a PDF with Portuguese "do" / "ai" prose to verify no false dir matches
            _make_pdf(root / "02_Notes.pdf", ["Nota do projeto ai com LIT_101_PV"])
            # Scoped-out doc that should be ignored when --scope 01_IO_List is passed
            _make_xlsx(
                root / "99_Other.xlsx",
                {
                    "IO": [
                        ["TAG", "ADDRESS", "DIRECTION"],
                        ["OTHER_EXTRA", "%IX5.0", "DI"],
                    ]
                },
            )
            index_project(str(root), str(root / ".proj-index.sqlite"), workers=1)

            manifest = root / "manifest.json"
            self._write_manifest(
                manifest,
                [
                    {"tag": "LIT_101_PV", "address": "%IW64", "direction": "AI", "dataType": "INT"},
                    {"tag": "PIT_201_PV", "address": "%IW66", "direction": "AI", "dataType": "INT"},
                    {"tag": "VALVE_01_CMD", "address": "%QX0.1", "direction": "DO", "dataType": "BOOL"},
                    {"tag": "PLC_ONLY_TAG", "address": "%IX0.7", "direction": "DI", "dataType": "BOOL"},
                ],
            )

            # Non-strict exits 0 with all 4 canonical defects sorted by (code, tag)
            rc, out = _run_cli(
                ["io-audit", "--manifest", str(manifest), "--dir", str(root), "--scope", "01_IO_List"]
            )
            self.assertEqual(rc, 0)
            self.assertTrue(out["ok"])
            self.assertFalse(out["data"]["passed"])
            issues = out["data"]["issues"]
            expected_order = [
                ("ADDRESS_MISMATCH", "PIT_201_PV"),
                ("DIRECTION_MISMATCH", "VALVE_01_CMD"),
                ("MISSING_IN_DOCS", "PLC_ONLY_TAG"),
                ("MISSING_IN_PLC", "DOC_ONLY_TAG"),
            ]
            self.assertEqual([(it["code"], it["tag"]) for it in issues], expected_order)
            self.assertEqual(
                out["data"]["summary"]["byCode"],
                {
                    "ADDRESS_MISMATCH": 1,
                    "DIRECTION_MISMATCH": 1,
                    "MISSING_IN_DOCS": 1,
                    "MISSING_IN_PLC": 1,
                },
            )

            # Strict exits non-zero (1) when defects exist
            rc_strict, out_strict = _run_cli(
                ["io-audit", "--manifest", str(manifest), "--dir", str(root), "--scope", "01_IO_List", "--strict"]
            )
            self.assertEqual(rc_strict, 1)
            self.assertTrue(out_strict["data"]["strict"])
            self.assertEqual(out_strict["data"]["summary"]["issueCount"], 4)

    def test_inline_cap_spill_and_out_file(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            _make_xlsx(root / "empty.xlsx", {"IO": [["TAG", "ADDRESS", "DIRECTION"]]})
            index_project(str(root), str(root / ".proj-index.sqlite"), workers=1)

            manifest = root / "big_manifest.json"
            self._write_manifest(
                manifest,
                [
                    {"tag": f"SIG_{i:04d}_PV", "address": f"%IW{i * 2}", "direction": "AI", "dataType": "INT"}
                    for i in range(180)
                ],
            )

            buf = io.StringIO()
            with redirect_stdout(buf):
                rc = cli_main(["io-audit", "--manifest", str(manifest), "--dir", str(root), "--strict"])
            self.assertEqual(rc, 1)
            raw_stdout = buf.getvalue()
            self.assertLessEqual(len(raw_stdout.encode("utf-8")), 9500)

            parsed = json.loads(raw_stdout)
            self.assertTrue(parsed["ok"])
            self.assertTrue(parsed["data"]["truncated"])
            self.assertEqual(parsed["data"]["summary"]["issueCount"], 180)
            spill_path = Path(parsed["data"]["spillPath"])
            self.assertTrue(spill_path.is_file())
            spilled = json.loads(spill_path.read_text(encoding="utf-8"))
            self.assertEqual(len(spilled["data"]["issues"]), 180)

            out_file = root / "audit_full.json"
            rc_out, out_summary = _run_cli(
                ["io-audit", "--manifest", str(manifest), "--dir", str(root), "--out", str(out_file)]
            )
            self.assertEqual(rc_out, 0)
            self.assertEqual(Path(out_summary["writtenTo"]).resolve(), out_file.resolve())
            full_written = json.loads(out_file.read_text(encoding="utf-8"))
            self.assertEqual(len(full_written["data"]["issues"]), 180)

    def test_invalid_manifest_schema_rejected(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            _make_xlsx(root / "empty.xlsx", {"IO": [["TAG", "ADDRESS"]]})
            index_project(str(root), str(root / ".proj-index.sqlite"), workers=1)
            bad = root / "bad.json"
            bad.write_text(json.dumps({"schema": "wrong/v0", "signals": []}), encoding="utf-8")

            rc, out = _run_cli(["io-audit", "--manifest", str(bad), "--dir", str(root)])
            self.assertEqual(rc, 1)
            self.assertFalse(out["ok"])
            self.assertIn("io-manifest/v1", out["error"])


class TestCommercialGradePhase2(unittest.TestCase):
    def test_builtin_json_profiles_isa_detect_and_index_profile_flag(self) -> None:
        from proj_cli.profiles import BUILTIN_PROFILE_NAMES, BUILTIN_PROFILES, list_profiles

        self.assertEqual(BUILTIN_PROFILE_NAMES, ("generic", "isa-5.1", "iec-61355"))
        for name in BUILTIN_PROFILE_NAMES:
            self.assertIn(name, BUILTIN_PROFILES)
            self.assertEqual(BUILTIN_PROFILES[name]["name"], name)
        self.assertEqual(len(list_profiles()), 3)

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            # Detect isa-5.1 when >= 5 distinct ISA instrument tags exist without IEC 61355 doc codes
            _make_pdf(root / "loop_notes.pdf", ["PIT-101 PT-102 TIT-103 FIT-104 LIT-105 XV-106"])
            rc, out = _run_cli(["index", str(root), "--workers", "1", "--profile", "auto"])
            self.assertEqual(rc, 0)
            self.assertEqual(out["data"]["profile"], "isa-5.1")

            # Custom JSON profile path passed to --profile
            custom = root / "plant-profile.json"
            custom.write_text(
                json.dumps({"name": "my-mill", "extends": "isa-5.1", "roleKeywords": {"pid": ["esquema_p"]}}),
                encoding="utf-8",
            )
            rc2, out2 = _run_cli(["index", str(root), "--workers", "1", "--profile", str(custom)])
            self.assertEqual(rc2, 0)
            self.assertEqual(out2["data"]["profile"], "my-mill")

    def test_zip_transmittal_indexing_dedup_and_security_guards(self) -> None:
        import zipfile
        from proj_cli.archive import inspect_zip_transmittal, validate_zip_entry_name

        # Zip-slip rejections
        for bad in ("../evil.pdf", "a/../../evil.pdf", "/etc/passwd.pdf", "C:\\Windows\\bad.pdf", "dir\\..\\bad.pdf", "x\x00.pdf"):
            with self.assertRaises(ValueError):
                validate_zip_entry_name(bad)

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            # Create loose PDF + duplicate copy inside zip + unique PDF/XLSX/DOCX inside zip + malicious zip-slip entry
            loose_pdf = root / "loose_plan.pdf"
            _make_pdf(loose_pdf, ["SHARED-DOC PIT-700"])
            loose_bytes = loose_pdf.read_bytes()

            unique_pdf_path = root / "_tmp_unique.pdf"
            _make_pdf(unique_pdf_path, ["TRANSMITTAL-ONLY FIT-800"])
            unique_pdf_bytes = unique_pdf_path.read_bytes()
            unique_pdf_path.unlink()

            xlsx_tmp = root / "_tmp_io.xlsx"
            _make_xlsx(xlsx_tmp, {"IO": [["TAG", "ADDRESS", "DIRECTION"], ["TT-900", "%IW12", "AI"]]})
            xlsx_bytes = xlsx_tmp.read_bytes()
            xlsx_tmp.unlink()

            zpath = root / "transmittal_01.zip"
            with zipfile.ZipFile(zpath, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                zf.writestr("drawings/dup_plan.pdf", loose_bytes)
                zf.writestr("drawings/new_pid.pdf", unique_pdf_bytes)
                zf.writestr("lists/io_sheet.xlsx", xlsx_bytes)
                zf.writestr("../escape.pdf", b"%PDF-1.4 bad")
                zf.writestr("/abs/escape.pdf", b"%PDF-1.4 bad")

            rc, out = _run_cli(["index", str(root), "--workers", "1", "--force"])
            self.assertEqual(rc, 0)
            data = out["data"]
            self.assertEqual(data["zipEntriesIndexed"], 3)
            self.assertEqual(data["zipSecuritySkipped"], 2)
            # 4 files total (1 loose + 3 zip), 3 unique hashes because dup_plan.pdf == loose_plan.pdf
            self.assertEqual(data["totalFiles"], 4)
            self.assertEqual(data["uniqueHashes"], 3)
            # Ensure no extraction polluted project root
            self.assertFalse((root / "drawings").exists())
            self.assertFalse((root / "lists").exists())

            # Virtual path format archive.zip!/inner/path.pdf & searchable
            rc_s, out_s = _run_cli(["search", "FIT-800", "--dir", str(root)])
            self.assertEqual(rc_s, 0)
            self.assertTrue(any(h["rel_path"] == "transmittal_01.zip!/drawings/new_pid.pdf" for h in out_s["data"]["hits"]))

            # Zip-bomb checks (ratio & entry count & entry size)
            bomb_zip = root / "bomb.zip"
            with zipfile.ZipFile(bomb_zip, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                zf.writestr("zeros.pdf", b"\x00" * (2 * 1024 * 1024))
            acc_r, rej_r = inspect_zip_transmittal(str(bomb_zip), max_ratio=20.0)
            self.assertEqual(acc_r, [])
            self.assertTrue(any("zip_bomb_ratio" in r["reason"] for r in rej_r))

            acc_s, rej_s = inspect_zip_transmittal(str(bomb_zip), max_entry_bytes=1024)
            self.assertEqual(acc_s, [])
            self.assertTrue(any("zip_bomb_entry_size" in r["reason"] for r in rej_s))

            many_zip = root / "many.zip"
            with zipfile.ZipFile(many_zip, "w") as zf:
                for i in range(5):
                    zf.writestr(f"f{i}.pdf", b"%PDF-1.4")
            acc_c, rej_c = inspect_zip_transmittal(str(many_zip), max_entries=3)
            self.assertEqual(acc_c, [])
            self.assertTrue(any("zip_bomb_entry_count" in r["reason"] for r in rej_c))

    def test_ocr_fallback_skipped_and_mocked_applied(self) -> None:
        from unittest.mock import patch
        from proj_cli.extractors import extract_pdf

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            # Create scanned PDF: blank page with 0 text chars and 0 SHX annots
            scan_pdf = root / "scanned.pdf"
            doc = pymupdf.open()
            doc.new_page(width=400, height=300)
            doc.save(str(scan_pdf))
            doc.close()

            # 1) No OCR engine -> graceful skipped_no_engine without crash
            with patch("proj_cli.extractors._find_ocr_engine", return_value=(None, None)):
                res_skip = extract_pdf(str(scan_pdf))
            self.assertEqual(res_skip["ocr_status"], "skipped_no_engine")
            self.assertEqual(res_skip["chunks"], [])

            # 2) Mocked OCR engine -> applied, extracts pdf_ocr chunk + entities
            with patch("proj_cli.extractors._find_ocr_engine", return_value=("pytesseract", object())), patch(
                "proj_cli.extractors._run_ocr_on_page", return_value="SCANNED TAG PIT-901 PRESSURE TRANSMITTER"
            ):
                res_ok = extract_pdf(str(scan_pdf))
            self.assertEqual(res_ok["ocr_status"], "applied")
            self.assertEqual(len(res_ok["chunks"]), 1)
            self.assertEqual(res_ok["chunks"][0]["kind"], "pdf_ocr")
            self.assertTrue(any(e["value"] == "PIT-901" for e in res_ok["entities"]))

            # 3) Normal text PDF -> not_needed
            txt_pdf = root / "text.pdf"
            _make_pdf(txt_pdf, ["NORMAL TEXT PT-100"])
            res_txt = extract_pdf(str(txt_pdf))
            self.assertEqual(res_txt["ocr_status"], "not_needed")

            # 4) index --no-ocr records ocr_status=skipped_no_engine cleanly
            rc, out = _run_cli(["index", str(root), "--workers", "1", "--no-ocr", "--force"])
            self.assertEqual(rc, 0)
            self.assertEqual(out["data"]["ocrSkippedNoEngine"], 1)

    def test_help_json_catalog_and_all_verb_schemas(self) -> None:
        import subprocess
        from proj_cli.schema import list_all_verbs

        rc, out = _run_cli(["help", "--json"])
        self.assertEqual(rc, 0)
        self.assertTrue(out["ok"])
        raw_cat = json.dumps(out, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        self.assertLessEqual(len(raw_cat), 9500)
        self.assertEqual(out["data"]["profiles"], ["generic", "isa-5.1", "iec-61355"])
        listed = {v["verb"] for v in out["data"]["verbs"]}
        for v in list_all_verbs():
            self.assertIn(v, listed)
            parts = ["help"] + v.split() + ["--schema"]
            rc_v, out_v = _run_cli(parts)
            self.assertEqual(rc_v, 0, msg=f"schema failed for {v}: {out_v}")
            raw_v = json.dumps(out_v, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
            self.assertLess(len(raw_v), 2048, msg=f"schema for {v} exceeded 2 KB: {len(raw_v)} B")
            self.assertIn("example", out_v["data"])

        # Verify `python -m proj_cli` entrypoint works directly
        env = dict(os.environ)
        env["PYTHONPATH"] = str(SRC)
        proc = subprocess.run([sys.executable, "-m", "proj_cli", "help", "--json"], capture_output=True, text=True, env=env)
        self.assertEqual(proc.returncode, 0, msg=proc.stderr)
        self.assertLessEqual(len(proc.stdout.encode("utf-8")), 9500)
        self.assertTrue(json.loads(proc.stdout)["ok"])

    def test_inline_cap_9500_bytes_across_verbs_and_scrub_check(self) -> None:
        import io
        import subprocess
        from contextlib import redirect_stdout
        from proj_cli.paths import emit_json

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            # Generate 220 docs with quoted/unicode descriptions to trigger spill on docs & search
            for i in range(120):
                _make_pdf(root / f"DOC_{i:03d}.pdf", [f'TAG-"X{i:03d}" descrição técnica avançada ' + ("A" * 120)])
            rc_idx, _ = _run_cli(["index", str(root), "--workers", "1", "--force"])
            self.assertEqual(rc_idx, 0)

            env = dict(os.environ)
            env["PYTHONPATH"] = str(SRC)
            env.pop("PROJ_OUTPUT_LIMIT", None)
            env.pop("START_CLI_OUTPUT_LIMIT", None)
            env.pop("OC_BUDGET", None)
            for cmd in (
                [sys.executable, "-m", "proj_cli", "docs", "--dir", str(root), "--limit", "120"],
                [sys.executable, "-m", "proj_cli", "search", "descrição", "--dir", str(root), "--limit", "120"],
            ):
                proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", env=env)
                self.assertEqual(proc.returncode, 0, msg=proc.stderr)
                out_bytes = len(proc.stdout.encode("utf-8"))
                self.assertLessEqual(out_bytes, 9500, msg=f"{cmd} exceeded 9500 B: {out_bytes}")
                parsed = json.loads(proc.stdout)
                self.assertTrue(parsed["truncated"])
                self.assertTrue(Path(parsed["spillPath"]).is_file())

            # Direct emit_json stress check with heavily escaped quotes and unicode
            buf = io.StringIO()
            with redirect_stdout(buf):
                emit_json("stress", {"items": ['"quote"\\slash\\ção' * 10 for _ in range(300)]}, project_dir=str(root), max_bytes=9500)
            out_s = buf.getvalue()
            self.assertLessEqual(len(out_s.encode("utf-8")), 9500)
            env_s = json.loads(out_s)
            self.assertTrue(env_s["truncated"])
            self.assertTrue(Path(env_s["spillPath"]).is_file())

        # Run scrub-check.py and confirm exit 0 / 0 hits
        scrub = subprocess.run([sys.executable, str(ROOT / "scripts" / "scrub-check.py")], capture_output=True, text=True)
        self.assertEqual(scrub.returncode, 0, msg=scrub.stdout + scrub.stderr)
        self.assertIn("0 hit(s)", scrub.stdout)

    def test_diag_brief_and_schema(self) -> None:
        import subprocess
        from unittest.mock import patch
        from proj_cli import __version__

        with patch("proj_cli.cli._find_ocr_engine", return_value=(None, None)), patch(
            "proj_cli.cli.shutil.which", return_value=None
        ):
            rc, out = _run_cli(["diag", "--brief"])
        self.assertEqual(rc, 0)
        self.assertTrue(out["ok"])
        self.assertEqual(out["verb"], "diag")
        raw = json.dumps(out, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        self.assertLessEqual(len(raw), 1024, msg=f"diag --brief exceeded 1 KB: {len(raw)} B")

        data = out["data"]
        self.assertEqual(data["product"], "proj")
        self.assertEqual(data["version"], __version__)
        self.assertIs(data["ring0Ready"], True)
        self.assertIsInstance(data["python"], str)
        self.assertIsInstance(data["pymupdf"], str)
        self.assertIs(data["ocrAvailable"], False)
        self.assertIs(data["cadAvailable"], False)
        self.assertIsInstance(data["next"], list)
        self.assertGreater(len(data["next"]), 0)
        brief_next_joined = " ".join(data["next"])
        self.assertIn("winget install UB-Mannheim.TesseractOCR", brief_next_joined)
        self.assertIn("pytesseract", brief_next_joined)

        with patch("proj_cli.cli._find_ocr_engine", return_value=("pytesseract", object())), patch(
            "proj_cli.cli.shutil.which", return_value="cad"
        ):
            rc_full, out_full = _run_cli(["diag"])
        self.assertEqual(rc_full, 0)
        self.assertIs(out_full["data"]["ocrAvailable"], True)
        self.assertIs(out_full["data"]["cadAvailable"], True)
        self.assertEqual(out_full["data"]["ocrEngine"], "pytesseract")
        self.assertIn("profiles", out_full["data"])
        self.assertIn("supportedExts", out_full["data"])
        full_next_joined = " ".join(out_full["data"]["next"])
        self.assertNotIn("OCR unavailable", full_next_joined)
        self.assertIn(".xlsb", full_next_joined)
        self.assertIn("pyxlsb", full_next_joined)
        self.assertIn(".xlsx", full_next_joined)

        # Subprocess CLI + help diag --schema (< 2 KB)
        env = dict(os.environ)
        env["PYTHONPATH"] = str(SRC)
        proc = subprocess.run(
            [sys.executable, "-m", "proj_cli", "diag", "--brief"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            env=env,
        )
        self.assertEqual(proc.returncode, 0, msg=proc.stderr)
        self.assertLessEqual(len(proc.stdout.encode("utf-8")), 1024)
        self.assertTrue(json.loads(proc.stdout)["data"]["ring0Ready"])

        rc_s, out_s = _run_cli(["help", "diag", "--schema"])
        self.assertEqual(rc_s, 0)
        self.assertLess(len(json.dumps(out_s, ensure_ascii=False, separators=(",", ":")).encode("utf-8")), 2048)
        self.assertEqual(out_s["data"]["verb"], "diag")

        rc_h, out_h = _run_cli(["help", "--json"])
        self.assertEqual(rc_h, 0)
        self.assertIn("diag", {v["verb"] for v in out_h["data"]["verbs"]})

    def test_index_actionable_next_hints_for_ocr_and_xlsb(self) -> None:
        from unittest.mock import patch

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            # 1) Synthetic scanned PDF (blank page with no text/annots) -> triggers ocrSkippedNoEngine
            scan_pdf = root / "scanned_drawing.pdf"
            doc = pymupdf.open()
            doc.new_page(width=400, height=300)
            doc.save(str(scan_pdf))
            doc.close()

            # 2) Synthetic .xlsb workbook -> triggers skippedByExt[".xlsb"]
            (root / "Material_Schedule.xlsb").write_bytes(b"PK\x03\x04synthetic-xlsb")

            # 3) Normal supported text file so index has valid content too
            (root / "notes.txt").write_text("TAG PIT-101\n", encoding="utf-8")

            with patch("proj_cli.extractors._find_ocr_engine", return_value=(None, None)):
                rc, out = _run_cli(["index", str(root), "--workers", "1", "--force"])

            self.assertEqual(rc, 0)
            data = out["data"]
            self.assertEqual(data["ocrSkippedNoEngine"], 1)
            self.assertEqual(data["skippedByExt"], {".xlsb": 1})
            self.assertIsInstance(data["next"], list)
            next_joined = " ".join(data["next"])
            self.assertIn("winget install UB-Mannheim.TesseractOCR", next_joined)
            self.assertIn("pytesseract", next_joined)
            self.assertIn(".xlsb", next_joined)
            self.assertIn("pyxlsb", next_joined)
            self.assertIn(".xlsx", next_joined)

            # Clean project without scanned PDF or .xlsb has generic next hint (no OCR/xlsb warnings)
            clean_dir = root / "clean"
            clean_dir.mkdir()
            (clean_dir / "clean.txt").write_text("PIT-202\n", encoding="utf-8")
            rc_clean, out_clean = _run_cli(["index", str(clean_dir), "--workers", "1", "--force"])
            self.assertEqual(rc_clean, 0)
            self.assertEqual(out_clean["data"]["ocrSkippedNoEngine"], 0)
            self.assertEqual(out_clean["data"]["skippedByExt"], {})
            clean_next = " ".join(out_clean["data"]["next"])
            self.assertNotIn("TesseractOCR", clean_next)
            self.assertNotIn(".xlsb", clean_next)


class TestFeedbackA3A4(unittest.TestCase):
    def test_a3_utf8_subprocess_stdout_matches_out_file(self) -> None:
        import subprocess

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            doc_dir = root / "Documentação"
            doc_dir.mkdir(parents=True, exist_ok=True)
            (doc_dir / "Especificação.md").write_text(
                "# Seção Técnica\nVálvula de pressão com medição PT-101 e calibração técnica\n",
                encoding="utf-8",
            )
            index_project(str(root), str(root / ".proj-index.sqlite"), workers=1)

            out_file = root / "search_out.json"
            env = dict(os.environ)
            env["PYTHONPATH"] = str(SRC)
            env.pop("PYTHONUTF8", None)
            env.pop("PYTHONIOENCODING", None)

            p_inline = subprocess.run(
                [sys.executable, str(ROOT / "proj.py"), "search", "calibração", "--dir", str(root)],
                capture_output=True,
                env=env,
            )
            self.assertEqual(p_inline.returncode, 0, msg=p_inline.stderr)
            raw_utf8 = p_inline.stdout.decode("utf-8")
            self.assertNotIn("\ufffd", raw_utf8)
            inline_json = json.loads(raw_utf8)

            p_out = subprocess.run(
                [sys.executable, str(ROOT / "proj.py"), "search", "calibração", "--dir", str(root), "--out", str(out_file)],
                capture_output=True,
                env=env,
            )
            self.assertEqual(p_out.returncode, 0, msg=p_out.stderr)
            file_json = json.loads(out_file.read_text(encoding="utf-8"))

            self.assertEqual(inline_json["data"]["shown"], 1)
            self.assertEqual(inline_json["data"]["hits"], file_json["data"]["hits"])
            self.assertIn("Documentação", inline_json["data"]["hits"][0]["rel_path"])
            self.assertIn("calibração", inline_json["data"]["hits"][0]["snippet"])

    def test_a4_md_txt_csv_indexing_skipped_inventory_and_generic_latest(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "Notas.txt").write_text("Linha 1: Instrumento PIT-205\nLinha 2: Pressao nominal\n", encoding="utf-8")
            (root / "Manual.md").write_text("# Operação\nVerifique a válvula XV-301.\n", encoding="utf-8")
            (root / "Lista_IO_Rev0.csv").write_text(
                "TAG;ADDRESS;DIRECTION\nLIT_101_PV;%IW64;AI\n",
                encoding="utf-8",
            )
            (root / "Lista_IO_Rev1.csv").write_text(
                "TAG;ADDRESS;DIRECTION\nLIT_101_PV;%IW64;AI\nPUMP_01_CMD;%QX0.0;DO\n",
                encoding="utf-8",
            )
            (root / "Transmittal.rar").write_bytes(b"Rar!dummy")

            from unittest.mock import patch
            with patch("proj_cli.db.find_rar_tool", return_value=None):
                stats = index_project(str(root), str(root / ".proj-index.sqlite"), workers=1)
            self.assertEqual(stats["totalFiles"], 4)
            self.assertEqual(stats["skippedByExt"], {".rar": 1})
            self.assertIn("rarNote", stats)
            # Rev0 superseded by Rev1 -> 3 latest files (Notas.txt, Manual.md, Lista_IO_Rev1.csv)
            self.assertEqual(stats["latestFiles"], 3)

            rc_d, out_d = _run_cli(["docs", "--dir", str(root)])
            self.assertEqual(rc_d, 0)
            by_name = {Path(f["rel_path"]).name: f for f in out_d["data"]["files"]}
            self.assertEqual(by_name["Lista_IO_Rev1.csv"]["is_latest"], 1)
            self.assertEqual(by_name["Lista_IO_Rev1.csv"]["latest_reason"], "highest_rev_in_group")
            self.assertEqual(by_name["Lista_IO_Rev0.csv"]["is_latest"], 0)
            self.assertTrue(by_name["Lista_IO_Rev0.csv"]["latest_reason"].startswith("superseded_by:Rev.1"))

    def test_a4_io_audit_classes_mem_exclusion_coverage_sources_aliases_and_csv(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "IO_Approved_Rev1.csv").write_text(
                "TAG;ADDRESS;DIRECTION\n"
                "LIT_101;%IW64;AI\n"
                "PIT_201_PV;%IW99;AI\n",
                encoding="utf-8",
            )
            (root / "IO_Draft_Rev0.csv").write_text(
                "TAG;ADDRESS;DIRECTION\n"
                "DRAFT_ONLY;%IX9.0;DI\n",
                encoding="utf-8",
            )
            index_project(str(root), str(root / ".proj-index.sqlite"), workers=1)

            manifest = root / "manifest.json"
            manifest.write_text(
                json.dumps(
                    {
                        "schema": "io-manifest/v1",
                        "signals": [
                            {"tag": "LIT_101_PV", "address": "%IW64", "direction": "AI"},
                            {"tag": "PIT_201_PV", "address": "%IW66", "direction": "AI"},
                            {"tag": "PLC_ONLY_DI", "address": "%IX0.1", "direction": "DI"},
                            {"tag": "MEM_FLAG_01", "address": "%M0.0", "direction": "MEM"},
                            {"tag": "MEM_FLAG_02", "address": "%M0.1", "direction": "MEM"},
                        ],
                    }
                ),
                encoding="utf-8",
            )
            aliases_file = root / "aliases.json"
            aliases_file.write_text(json.dumps({"LIT_101": "LIT_101_PV"}), encoding="utf-8")

            rc, out = _run_cli(
                [
                    "io-audit",
                    "--manifest",
                    str(manifest),
                    "--dir",
                    str(root),
                    "--sources",
                    "IO_Approved",
                    "--aliases",
                    str(aliases_file),
                ]
            )
            self.assertEqual(rc, 0)
            data = out["data"]
            self.assertEqual(data["summary"]["manifestSignalsTotal"], 5)
            self.assertEqual(data["summary"]["manifestSignals"], 3)
            self.assertEqual(data["summary"]["excludedByClass"], {"MEM": 2})
            self.assertEqual(data["coverage"]["evaluatedSignals"], 3)
            self.assertEqual(data["coverage"]["matched"], 2)
            self.assertEqual(len(data["conflicts"]), 1)
            self.assertEqual(data["conflicts"][0]["code"], "ADDRESS_MISMATCH")
            self.assertEqual(data["conflicts"][0]["rev"], "1")
            self.assertEqual(len(data["missingEvidence"]), 1)
            self.assertEqual(data["missingEvidence"][0]["code"], "MISSING_IN_DOCS")
            self.assertEqual(data["missingEvidence"][0]["tag"], "PLC_ONLY_DI")

    def test_rar_zero_extract_inspection_and_security_guards(self) -> None:
        from proj_cli.archive import inspect_rar_transmittal

        fake_entries = [
            ("../evil.txt", 10, False),
            ("Docs/Lista_IO.csv", 42, False),
            ("Docs/Huge.pdf", 200 * 1024 * 1024, False),
            ("Docs/Ignored.png", 100, False),
        ]
        fake_csv = b"TAG;ADDRESS;DIRECTION\nPT_101;%IW64;AI\n"

        accepted, rejected = inspect_rar_transmittal(
            "fake.rar",
            tool=("7z", "7z.exe"),
            list_fn=lambda _p, _t: fake_entries,
            read_fn=lambda _p, _n, _t, _m: fake_csv,
        )
        self.assertEqual(len(accepted), 1)
        self.assertEqual(accepted[0]["inner_path"], "Docs/Lista_IO.csv")
        self.assertEqual(accepted[0]["ext"], ".csv")
        self.assertEqual(len(rejected), 2)
        reasons = [r["reason"] for r in rejected]
        self.assertTrue(any("zip_slip" in r for r in reasons))
        self.assertTrue(any("rar_bomb_entry_size" in r for r in reasons))


class TestFeedbackA1A2A3(unittest.TestCase):
    @unittest.skipUnless(os.name == "nt", "Windows cmd.exe shim test")
    def test_a1_proj_cmd_preserves_strict_exit_code_windows(self) -> None:
        import shutil
        import subprocess

        pwsh = shutil.which("pwsh") or shutil.which("powershell")
        if not pwsh:
            self.skipTest("pwsh/powershell not available")

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            out_dir = root / "dist"
            pack = subprocess.run(
                [
                    pwsh,
                    "-NoProfile",
                    "-File",
                    str(ROOT / "scripts" / "pack-standalone.ps1"),
                    "-OutDir",
                    str(out_dir),
                    "-Version",
                    "0.2.1-test",
                ],
                capture_output=True,
                text=True,
            )
            self.assertEqual(pack.returncode, 0, msg=pack.stdout + pack.stderr)

            stage = out_dir / "stage"
            shim = stage / "proj.cmd"
            shim_txt = shim.read_text(encoding="ascii")
            self.assertIn("goto :use_embed", shim_txt)
            self.assertNotIn("exit /b %ERRORLEVEL%\n)", shim_txt.replace("\r\n", "\n"))

            proj_dir = root / "amostra"
            proj_dir.mkdir(parents=True, exist_ok=True)
            (proj_dir / "approved.csv").write_text(
                "Tag,Address,Direction,Data Type\nDOC_AI,%IW10,AI,INT\n",
                encoding="utf-8",
            )
            (proj_dir / "direcao-divergente.csv").write_text(
                "Tag,Address,Direction\nDOC_AI,%IW12,AO\n",
                encoding="utf-8",
            )
            manifest = root / "manifest.json"
            manifest.write_text(
                json.dumps(
                    {
                        "schema": "io-manifest/v1",
                        "source": {"cli": "test"},
                        "signals": [{"tag": "PLC_AI", "address": "%IW10", "direction": "AI", "dataType": "Int"}],
                    }
                ),
                encoding="utf-8",
            )
            aliases = root / "aliases.json"
            aliases.write_text(json.dumps({"DOC_AI": "PLC_AI"}), encoding="utf-8")
            db_path = root / "amostra.sqlite"
            index_project(str(proj_dir), str(db_path), workers=1)

            env = dict(os.environ)
            env["PATH"] = str(Path(sys.executable).parent) + os.pathsep + env.get("PATH", "")

            def _run_shim(extra_args: List[str]) -> subprocess.CompletedProcess[str]:
                return subprocess.run(
                    ["cmd.exe", "/d", "/c", str(shim), *extra_args],
                    capture_output=True,
                    text=True,
                    encoding="utf-8",
                    env=env,
                )

            base_args = [
                "io-audit",
                "--manifest",
                str(manifest),
                "--db",
                str(db_path),
                "--aliases",
                str(aliases),
                "--classes",
                "AI",
                "--strict",
            ]

            # 1. Fallback `python` branch: clean (0) & conflict (1) for inline + --out
            p_clean = _run_shim(base_args + ["--sources", "approved.csv"])
            self.assertEqual(p_clean.returncode, 0, msg=p_clean.stdout + p_clean.stderr)
            self.assertTrue(json.loads(p_clean.stdout)["data"]["passed"])

            out_clean = root / "clean.json"
            p_clean_out = _run_shim(base_args + ["--sources", "approved.csv", "--out", str(out_clean)])
            self.assertEqual(p_clean_out.returncode, 0, msg=p_clean_out.stdout + p_clean_out.stderr)
            self.assertTrue(json.loads(out_clean.read_text(encoding="utf-8"))["data"]["passed"])

            p_fail = _run_shim(base_args + ["--sources", "direcao-divergente.csv"])
            self.assertEqual(p_fail.returncode, 1, msg=p_fail.stdout + p_fail.stderr)
            self.assertFalse(json.loads(p_fail.stdout)["data"]["passed"])

            out_fail = root / "fail.json"
            p_fail_out = _run_shim(base_args + ["--sources", "direcao-divergente.csv", "--out", str(out_fail)])
            self.assertEqual(p_fail_out.returncode, 1, msg=p_fail_out.stdout + p_fail_out.stderr)
            self.assertFalse(json.loads(out_fail.read_text(encoding="utf-8"))["data"]["passed"])

            # 2. `:use_embed` branch via junction to Python directory (isolated `-I` mode)
            embed_dir = stage / "python"
            mk = subprocess.run(
                ["cmd.exe", "/d", "/c", "mklink", "/J", str(embed_dir), str(Path(sys.executable).parent)],
                capture_output=True,
                text=True,
                errors="replace",
            )
            self.assertEqual(mk.returncode, 0, msg=mk.stdout + mk.stderr)
            try:
                p_emb_clean = _run_shim(base_args + ["--sources", "approved.csv"])
                self.assertEqual(p_emb_clean.returncode, 0, msg=p_emb_clean.stdout + p_emb_clean.stderr)

                p_emb_fail = _run_shim(base_args + ["--sources", "direcao-divergente.csv"])
                self.assertEqual(p_emb_fail.returncode, 1, msg=p_emb_fail.stdout + p_emb_fail.stderr)

                out_emb_fail = root / "embed_fail.json"
                p_emb_out = _run_shim(base_args + ["--sources", "direcao-divergente.csv", "--out", str(out_emb_fail)])
                self.assertEqual(p_emb_out.returncode, 1, msg=p_emb_out.stdout + p_emb_out.stderr)
                self.assertEqual(json.loads(out_emb_fail.read_text(encoding="utf-8"))["data"]["summary"]["conflictCount"], 2)
            finally:
                if embed_dir.exists():
                    os.rmdir(embed_dir)

    def test_a2_appendix_three_csv_fixtures_and_coverage(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            amostra = root / "amostra"
            amostra.mkdir(parents=True, exist_ok=True)
            (amostra / "approved.csv").write_text(
                "Tag,Address,Direction,Data Type\nDOC_AI,%IW10,AI,INT\n",
                encoding="utf-8",
            )
            (amostra / "tipo-ambiguo.csv").write_text(
                "Tag,Address,Type\nDOC_AI,%IW10,INT\n",
                encoding="utf-8",
            )
            (amostra / "direcao-divergente.csv").write_text(
                "Tag,Address,Direction\nDOC_AI,%IW12,AO\n",
                encoding="utf-8",
            )
            manifest = root / "manifest.json"
            manifest.write_text(
                json.dumps(
                    {
                        "schema": "io-manifest/v1",
                        "source": {"cli": "test"},
                        "devices": [{"id": "cpu", "name": "CPU de teste", "type": "plc", "vendor": "generic", "protocol": "local"}],
                        "signals": [
                            {
                                "tag": "PLC_AI",
                                "address": "%IW10",
                                "direction": "AI",
                                "dataType": "Int",
                                "description": "",
                                "device": "cpu",
                            }
                        ],
                    }
                ),
                encoding="utf-8",
            )
            aliases = root / "aliases.json"
            aliases.write_text(json.dumps({"DOC_AI": "PLC_AI"}), encoding="utf-8")

            db_path = root / "amostra.sqlite"
            index_project(str(amostra), str(db_path), workers=1)

            common = [
                "io-audit",
                "--manifest",
                str(manifest),
                "--db",
                str(db_path),
                "--aliases",
                str(aliases),
                "--classes",
                "AI",
                "--strict",
            ]

            # 1) approved.csv -> 0 conflicts, 100% on tag/address/direction
            rc_app, out_app = _run_cli(common + ["--sources", "approved.csv"])
            self.assertEqual(rc_app, 0)
            d_app = out_app["data"]
            self.assertTrue(d_app["passed"])
            self.assertEqual(d_app["conflicts"], [])
            self.assertEqual(d_app["directionMissingOrAmbiguous"], [])
            self.assertEqual(d_app["coverage"]["tagMatched"], {"count": 1, "evaluated": 1, "pct": 100.0})
            self.assertEqual(d_app["coverage"]["addressValidated"], {"count": 1, "evaluated": 1, "pct": 100.0})
            self.assertEqual(d_app["coverage"]["directionValidated"], {"count": 1, "evaluated": 1, "pct": 100.0})

            # 2) tipo-ambiguo.csv -> Type=INT classified as dataType, NOT DIRECTION_MISMATCH, exit 0 under --strict
            rc_amb, out_amb = _run_cli(common + ["--sources", "tipo-ambiguo.csv"])
            self.assertEqual(rc_amb, 0)
            d_amb = out_amb["data"]
            self.assertTrue(d_amb["passed"])
            self.assertEqual(d_amb["conflicts"], [])
            self.assertEqual(d_amb["issues"], [])
            self.assertEqual(d_amb["coverage"]["tagMatched"], {"count": 1, "evaluated": 1, "pct": 100.0})
            self.assertEqual(d_amb["coverage"]["addressValidated"], {"count": 1, "evaluated": 1, "pct": 100.0})
            self.assertEqual(d_amb["coverage"]["directionValidated"], {"count": 0, "evaluated": 1, "pct": 0.0})
            amb_list = d_amb["directionMissingOrAmbiguous"]
            self.assertEqual(len(amb_list), 1)
            self.assertEqual(amb_list[0]["tag"], "PLC_AI")
            self.assertEqual(amb_list[0]["actual"], "INT")
            self.assertEqual(amb_list[0]["dataType"], "INT")
            self.assertEqual(amb_list[0]["sourceFile"], "tipo-ambiguo.csv")
            self.assertEqual(amb_list[0]["line"], 2)

            # 3) direcao-divergente.csv -> ADDRESS_MISMATCH + DIRECTION_MISMATCH, exit 1 under --strict
            rc_div, out_div = _run_cli(common + ["--sources", "direcao-divergente.csv"])
            self.assertEqual(rc_div, 1)
            d_div = out_div["data"]
            self.assertFalse(d_div["passed"])
            self.assertEqual(d_div["summary"]["byCode"], {"ADDRESS_MISMATCH": 1, "DIRECTION_MISMATCH": 1})
            self.assertEqual(d_div["directionMissingOrAmbiguous"], [])
            self.assertEqual(d_div["coverage"]["tagMatched"], {"count": 1, "evaluated": 1, "pct": 100.0})
            self.assertEqual(d_div["coverage"]["addressValidated"], {"count": 0, "evaluated": 1, "pct": 0.0})
            self.assertEqual(d_div["coverage"]["directionValidated"], {"count": 0, "evaluated": 1, "pct": 0.0})

    def test_a2_plc_datatypes_classified_and_inline_cap_with_ambiguous_rows(self) -> None:
        from proj_cli.io_audit import cap_io_audit_payload_for_inline

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            # Test BOOL/INT/DINT/REAL/WORD/UDT in Type column + header with Type BEFORE Direction
            (root / "types.csv").write_text(
                "Tag,Address,Type\n"
                "SIG_BOOL,%IX0.0,BOOL\n"
                "SIG_INT,%IW2,INT\n"
                "SIG_DINT,%ID4,DINT\n"
                "SIG_REAL,%ID8,REAL\n"
                "SIG_WORD,%QW10,WORD\n"
                "SIG_UDT,%DB1.DBX0.0,UDT_Motor\n",
                encoding="utf-8",
            )
            (root / "priority.csv").write_text(
                "Tag,Address,Type,Direction\n"
                "SIG_PRIO,%QX1.0,BOOL,DO\n",
                encoding="utf-8",
            )
            manifest = root / "manifest.json"
            manifest.write_text(
                json.dumps(
                    {
                        "schema": "io-manifest/v1",
                        "signals": [
                            {"tag": "SIG_BOOL", "address": "%IX0.0", "direction": "DI"},
                            {"tag": "SIG_INT", "address": "%IW2", "direction": "AI"},
                            {"tag": "SIG_DINT", "address": "%ID4", "direction": "AI"},
                            {"tag": "SIG_REAL", "address": "%ID8", "direction": "AI"},
                            {"tag": "SIG_WORD", "address": "%QW10", "direction": "AO"},
                            {"tag": "SIG_UDT", "address": "%DB1.DBX0.0", "direction": "DI"},
                            {"tag": "SIG_PRIO", "address": "%QX1.0", "direction": "DO"},
                        ],
                    }
                ),
                encoding="utf-8",
            )
            db_path = root / "idx.sqlite"
            index_project(str(root), str(db_path), workers=1)

            rc, out = _run_cli(["io-audit", "--manifest", str(manifest), "--db", str(db_path), "--strict"])
            self.assertEqual(rc, 0)
            data = out["data"]
            self.assertEqual(data["conflicts"], [])
            self.assertEqual(data["coverage"]["tagMatched"], {"count": 7, "evaluated": 7, "pct": 100.0})
            self.assertEqual(data["coverage"]["addressValidated"], {"count": 7, "evaluated": 7, "pct": 100.0})
            self.assertEqual(data["coverage"]["directionValidated"], {"count": 1, "evaluated": 7, "pct": 14.3})
            by_tag = {it["tag"]: it for it in data["directionMissingOrAmbiguous"]}
            self.assertEqual(set(by_tag.keys()), {"SIG_BOOL", "SIG_INT", "SIG_DINT", "SIG_REAL", "SIG_WORD", "SIG_UDT"})
            self.assertEqual(by_tag["SIG_UDT"]["dataType"], "UDT_MOTOR")
            self.assertEqual(by_tag["SIG_DINT"]["dataType"], "DINT")

            # Verify inline cap holds even when directionMissingOrAmbiguous has 300 rows and issues is empty
            big_data = dict(data)
            big_data["directionMissingOrAmbiguous"] = [
                {
                    "code": "DIRECTION_MISSING_OR_AMBIGUOUS",
                    "tag": f"TAG_{i:04d}",
                    "actual": "INT",
                    "dataType": "INT",
                    "source": f"doc_{i:04d}.csv!CSV!R{i + 2}",
                }
                for i in range(300)
            ]
            capped = cap_io_audit_payload_for_inline("io-audit", big_data, max_bytes=9500, project_dir=str(root))
            raw = json.dumps(capped, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
            self.assertLessEqual(len(raw), 9500)
            self.assertTrue(capped["data"]["truncated"])

    def test_a3_rar_7z_scc_utf8_and_empty_extract_guard(self) -> None:
        from unittest.mock import MagicMock, patch
        from proj_cli.archive import inspect_rar_transmittal, read_rar_entry_bounded

        pdf_tmp = None
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            pdf_tmp = root / "sample.pdf"
            _make_pdf(pdf_tmp, ["Desenho técnico PIT-404"])
            valid_pdf_bytes = pdf_tmp.read_bytes()
            pdf_tmp.unlink()

            rar_file = root / "transmittal.rar"
            rar_file.write_bytes(b"Rar!dummy")

            slt_stdout = (
                "\n"
                "----------\n"
                "Path = Documentação\\Desenho.pdf\n"
                f"Size = {len(valid_pdf_bytes)}\n"
                "Folder = -\n"
                "Attributes = A\n"
                "\n"
            ).encode("utf-8")

            seen_cmds: List[List[str]] = []

            def fake_run(cmd, **kwargs):
                seen_cmds.append(list(cmd))
                res = MagicMock()
                res.returncode = 0
                res.stdout = slt_stdout
                res.stderr = b""
                return res

            def fake_popen(cmd, **kwargs):
                seen_cmds.append(list(cmd))
                proc = MagicMock()
                proc.returncode = 0
                proc.stdout = io.BytesIO(valid_pdf_bytes)
                proc.stderr = io.BytesIO(b"")
                proc.wait.return_value = 0
                return proc

            with patch("proj_cli.archive.subprocess.run", side_effect=fake_run), patch(
                "proj_cli.archive.subprocess.Popen", side_effect=fake_popen
            ):
                accepted, rejected = inspect_rar_transmittal(
                    str(rar_file),
                    tool=("7z", "7z.exe"),
                )

            self.assertEqual(rejected, [])
            self.assertEqual(len(accepted), 1)
            self.assertEqual(accepted[0]["inner_path"], "Documentação/Desenho.pdf")
            self.assertEqual(accepted[0]["size"], len(valid_pdf_bytes))
            self.assertIn("-sccUTF-8", seen_cmds[0])
            self.assertIn("-sccUTF-8", seen_cmds[1])
            self.assertIn("Documentação\\Desenho.pdf", seen_cmds[1])

            # Empty extract guard in read_rar_entry_bounded when expected_size > 0
            def fake_empty_popen(cmd, **kwargs):
                proc = MagicMock()
                proc.returncode = 0
                proc.stdout = io.BytesIO(b"")
                proc.stderr = io.BytesIO(b"")
                proc.wait.return_value = 0
                return proc

            with patch("proj_cli.archive.subprocess.Popen", side_effect=fake_empty_popen):
                with self.assertRaises(RuntimeError) as ctx:
                    read_rar_entry_bounded(
                        str(rar_file),
                        "Documentação/Desenho.pdf",
                        ("7z", "7z.exe"),
                        expected_size=1531244,
                    )
            self.assertIn("rar_empty_extract", str(ctx.exception))
            self.assertIn("Documentação/Desenho.pdf", str(ctx.exception))

            # Full index_project surfaces exact virtual path error when RAR extraction yields 0 bytes
            with patch("proj_cli.db.find_rar_tool", return_value=("7z", "7z.exe")), patch(
                "proj_cli.archive.subprocess.run", side_effect=fake_run
            ), patch("proj_cli.archive.subprocess.Popen", side_effect=fake_empty_popen):
                stats = index_project(str(root), str(root / ".proj-index.sqlite"), workers=1)

            self.assertTrue(any(e["path"] == "transmittal.rar!/Documentação/Desenho.pdf" for e in stats["errors"]))
            self.assertTrue(any("rar_empty_extract" in e["error"] for e in stats["errors"]))
            self.assertFalse(any("Cannot open empty stream" in e["error"] for e in stats["errors"]))
            self.assertTrue(
                any(
                    r["entry"] == "Documentação/Desenho.pdf" and "transmittal.rar!/Documentação/Desenho.pdf" in r["reason"]
                    for r in stats["zipSecurityDetails"]
                )
            )


if __name__ == "__main__":
    unittest.main()
