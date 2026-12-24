"""Unit tests for `proj io-manifest` (Wave 8A: Client Spec -> io-manifest/v1)."""

from __future__ import annotations

import io
import json
import sys
import tempfile
import unittest
import zipfile
from contextlib import redirect_stdout
from pathlib import Path
from typing import Dict, List, Tuple
from xml.sax.saxutils import escape

import pymupdf

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))

from proj_cli import __version__  # noqa: E402
from proj_cli.cli import main as cli_main  # noqa: E402
from proj_cli.db import index_project  # noqa: E402
from proj_cli.io_audit import load_io_manifest  # noqa: E402
from proj_cli.paths import long_path  # noqa: E402


def _col_name(idx: int) -> str:
    name = ""
    n = idx + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        name = chr(65 + rem) + name
    return name


def _make_xlsx(path: Path, sheets: Dict[str, List[List[str]]]) -> None:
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


def _make_pdf_lines(path: Path, pages: List[List[str]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    doc = pymupdf.open()
    try:
        for lines in pages:
            page = doc.new_page(width=700, height=500)
            y = 50.0
            for ln in lines:
                page.insert_text((36, y), ln, fontsize=10)
                y += 18.0
        doc.save(long_path(path))
    finally:
        doc.close()


def _make_pdf_grid_table(path: Path, rows: List[List[str]]) -> None:
    """Create a PDF with a drawn gridline table to test PyMuPDF find_tables() extraction."""
    path.parent.mkdir(parents=True, exist_ok=True)
    doc = pymupdf.open()
    try:
        page = doc.new_page(width=720, height=400)
        x_cols = [30, 120, 220, 300, 390, 680]
        row_h = 24
        y_top = 40
        for r_idx, row in enumerate(rows):
            y0 = y_top + r_idx * row_h
            y1 = y0 + row_h
            for c_idx, cell in enumerate(row):
                rect = pymupdf.Rect(x_cols[c_idx], y0, x_cols[c_idx + 1], y1)
                page.draw_rect(rect, color=(0, 0, 0), width=0.5)
                page.insert_text((x_cols[c_idx] + 4, y0 + 16), cell, fontsize=9)
        doc.save(long_path(path))
    finally:
        doc.close()


def _run_cli_raw(argv: List[str]) -> Tuple[int, str, Dict]:
    buf = io.StringIO()
    with redirect_stdout(buf):
        rc = cli_main(argv)
    raw = buf.getvalue()
    return rc, raw, json.loads(raw.strip())


class TestIoManifest(unittest.TestCase):
    def test_xlsx_portuguese_headers_and_sheet_filter(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            xlsx = root / "lista_io_cliente.xlsx"
            _make_xlsx(
                xlsx,
                {
                    "Capa": [["Projeto Sintetico", "Rev 0"]],
                    "Lista_IO": [
                        ["LISTA DE SINAIS DE I/O — UNIDADE DEMO"],
                        [
                            "Tag",
                            "Endereço",
                            "Tipo I/O",
                            "Descrição",
                            "Painel",
                            "Rack",
                            "Slot",
                            "Unidade",
                            "Faixa",
                        ],
                        [
                            "PIT-101",
                            "%IW64",
                            "Entrada Analógica",
                            "Pressão linha descarga",
                            "PNL-PLC-01",
                            "0",
                            "2",
                            "bar",
                            "0-16",
                        ],
                        [
                            "XV-101",
                            "%QX0.0",
                            "Saída Digital",
                            "Comando válvula bloqueio",
                            "PNL-PLC-01",
                            "0",
                            "3",
                            "",
                            "",
                        ],
                        [
                            "ZSC-101",
                            "%IX0.1",
                            "ED",
                            "Fim de curso fechado",
                            "PNL-PLC-01",
                            "0",
                            "1",
                            "",
                            "",
                        ],
                        [
                            "FV-101",
                            "%QW64",
                            "SA",
                            "Comando válvula controle",
                            "PNL-PLC-01",
                            "0",
                            "4",
                            "%",
                            "0-100",
                        ],
                        [
                            "ALM_GEN",
                            "%MX10.0",
                            "Interno",
                            "Alarme geral processo",
                            "PNL-PLC-01",
                            "",
                            "",
                            "",
                            "",
                        ],
                        ["RESERVA", "%IX0.7", "DI", "Canal reserva", "PNL-PLC-01", "0", "1", "", ""],
                    ],
                    "Outra_Aba": [
                        ["Tag", "Endereço", "Tipo I/O", "Descrição"],
                        ["TT-999", "%IW90", "AI", "Temperatura auxiliar"],
                    ],
                },
            )

            rc, raw, out = _run_cli_raw(
                ["io-manifest", str(xlsx), "--sheet", "Lista_IO", "--project", "DemoPlant"]
            )
            self.assertEqual(rc, 0)
            self.assertLessEqual(len(raw.encode("utf-8")), 9000)
            self.assertTrue(out["ok"])
            self.assertEqual(out["verb"], "io-manifest")

            data = out["data"]
            self.assertEqual(data["schema"], "io-manifest/v1")
            self.assertEqual(data["source"]["cli"], "proj")
            self.assertEqual(data["source"]["version"], __version__)
            self.assertEqual(data["source"]["project"], "DemoPlant")
            self.assertEqual(data["source"]["input"], "lista_io_cliente.xlsx")
            self.assertTrue(data["source"]["deterministic"])

            by_tag = {s["tag"]: s for s in data["signals"]}
            self.assertEqual(set(by_tag.keys()), {"ALM_GEN", "FV-101", "PIT-101", "XV-101", "ZSC-101"})

            self.assertEqual(by_tag["PIT-101"]["direction"], "AI")
            self.assertEqual(by_tag["PIT-101"]["dataType"], "REAL")
            self.assertEqual(by_tag["PIT-101"]["panel"], "PNL-PLC-01")
            self.assertEqual(by_tag["PIT-101"]["rack"], "0")
            self.assertEqual(by_tag["PIT-101"]["slot"], "2")
            self.assertEqual(by_tag["PIT-101"]["unit"], "bar")
            self.assertEqual(by_tag["PIT-101"]["range"], "0-16")
            self.assertEqual(by_tag["PIT-101"]["sheet"], "Lista_IO")

            self.assertEqual(by_tag["XV-101"]["direction"], "DO")
            self.assertEqual(by_tag["XV-101"]["dataType"], "BOOL")

            self.assertEqual(by_tag["ZSC-101"]["direction"], "DI")
            self.assertEqual(by_tag["ZSC-101"]["dataType"], "BOOL")

            self.assertEqual(by_tag["FV-101"]["direction"], "AO")
            self.assertEqual(by_tag["FV-101"]["dataType"], "REAL")

            self.assertEqual(by_tag["ALM_GEN"]["direction"], "INTERNAL")
            self.assertEqual(by_tag["ALM_GEN"]["dataType"], "BOOL")

    def test_xlsx_english_headers_and_explicit_datatypes(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            xlsx = root / "io_spec_en.xlsx"
            _make_xlsx(
                xlsx,
                {
                    "IO_List": [
                        ["Signal", "Address", "Direction", "DataType", "Description", "Panel", "Terminal"],
                        ["FIT-201", "%ID100", "AI", "REAL", "Feed flow rate", "PLC-02", "TB1-1"],
                        ["PMP-201_RUN", "%IX2.0", "IN", "BOOL", "Pump running status", "PLC-02", "TB1-2"],
                        ["PMP-201_CMD", "%QX2.0", "OUT", "BOOL", "Pump start command", "PLC-02", "TB1-3"],
                        ["CNT-201", "%MW20", "INTERNAL", "INT", "Batch cycle counter", "PLC-02", ""],
                    ]
                },
            )

            rc, raw, out = _run_cli_raw(["io-manifest", str(xlsx)])
            self.assertEqual(rc, 0)
            self.assertLessEqual(len(raw.encode("utf-8")), 9000)
            by_tag = {s["tag"]: s for s in out["data"]["signals"]}
            self.assertEqual(len(by_tag), 4)
            self.assertEqual(by_tag["FIT-201"]["direction"], "AI")
            self.assertEqual(by_tag["FIT-201"]["dataType"], "REAL")
            self.assertEqual(by_tag["FIT-201"]["terminal"], "TB1-1")
            self.assertEqual(by_tag["PMP-201_RUN"]["direction"], "IN")
            self.assertEqual(by_tag["PMP-201_CMD"]["direction"], "OUT")
            self.assertEqual(by_tag["CNT-201"]["direction"], "INTERNAL")
            self.assertEqual(by_tag["CNT-201"]["dataType"], "INT")

    def test_pdf_tabular_multipage_and_grid_extraction(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            pdf_lines = root / "spec_io_lines.pdf"
            _make_pdf_lines(
                pdf_lines,
                [
                    [
                        "TECHNICAL SPECIFICATION - I/O SCHEDULE",
                        "Tag | Address | Direction | DataType | Description",
                        "LT-301 | %IW10 | AI | REAL | Tank 301 level",
                        "LSH-301 | %IX1.0 | DI | BOOL | Tank 301 high level switch",
                    ],
                    [
                        "Tag | Endereço | Tipo I/O | Descrição",
                        "YV-301 | %QX1.0 | DO | Solenoide drenagem tanque",
                    ],
                ],
            )

            rc, raw, out = _run_cli_raw(["io-manifest", str(pdf_lines)])
            self.assertEqual(rc, 0)
            self.assertLessEqual(len(raw.encode("utf-8")), 9000)
            by_tag = {s["tag"]: s for s in out["data"]["signals"]}
            self.assertEqual(set(by_tag.keys()), {"LT-301", "LSH-301", "YV-301"})
            self.assertEqual(by_tag["LT-301"]["sourcePage"], 1)
            self.assertEqual(by_tag["LSH-301"]["sourcePage"], 1)
            self.assertEqual(by_tag["YV-301"]["sourcePage"], 2)
            self.assertEqual(by_tag["YV-301"]["direction"], "DO")
            self.assertEqual(by_tag["YV-301"]["dataType"], "BOOL")

            # Also test drawn-gridline PDF table
            pdf_grid = root / "spec_io_grid.pdf"
            _make_pdf_grid_table(
                pdf_grid,
                [
                    ["Tag", "Address", "Direction", "DataType", "Description"],
                    ["TT-401", "%IW20", "AI", "REAL", "Reactor temperature"],
                    ["XV-401", "%QX2.1", "DO", "BOOL", "Emergency shutoff valve"],
                ],
            )
            rc2, _, out2 = _run_cli_raw(["io-manifest", str(pdf_grid)])
            self.assertEqual(rc2, 0)
            by_tag2 = {s["tag"]: s for s in out2["data"]["signals"]}
            self.assertEqual(set(by_tag2.keys()), {"TT-401", "XV-401"})
            self.assertEqual(by_tag2["TT-401"]["sourcePage"], 1)
            self.assertEqual(by_tag2["TT-401"]["description"], "Reactor temperature")
            self.assertEqual(by_tag2["XV-401"]["dataType"], "BOOL")

    def test_directory_and_sqlite_inputs(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            spec_dir = root / "plant_specs"
            _make_xlsx(
                spec_dir / "01_io.xlsx",
                {
                    "Signals": [
                        ["Tag", "Endereço", "Tipo I/O", "Descrição"],
                        ["PT-501", "%IW50", "AI", "Pressão entrada"],
                    ]
                },
            )
            _make_pdf_lines(
                spec_dir / "02_spec.pdf",
                [
                    [
                        "Tag | Address | Direction | Description",
                        "XV-501 | %QX5.0 | DO | Main inlet valve",
                    ]
                ],
            )

            # 1) Directory input
            rc_dir, _, out_dir = _run_cli_raw(["io-manifest", str(spec_dir)])
            self.assertEqual(rc_dir, 0)
            self.assertEqual(out_dir["data"]["filesScanned"], 2)
            dir_tags = {s["tag"] for s in out_dir["data"]["signals"]}
            self.assertEqual(dir_tags, {"PT-501", "XV-501"})

            # 2) Existing proj SQLite index DB input
            db_path = root / "plant.sqlite"
            index_project(str(spec_dir), str(db_path), workers=1)
            rc_db, _, out_db = _run_cli_raw(["io-manifest", str(db_path), "--project", "PlantFromDB"])
            self.assertEqual(rc_db, 0)
            self.assertEqual(out_db["data"]["source"]["project"], "PlantFromDB")
            db_tags = {s["tag"] for s in out_db["data"]["signals"]}
            self.assertEqual(db_tags, {"PT-501", "XV-501"})

    def test_out_dry_run_vs_apply_and_roundtrip_compatibility(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            xlsx = root / "client_io.xlsx"
            _make_xlsx(
                xlsx,
                {
                    "IO": [
                        ["Tag", "Address", "Direction", "Description"],
                        ["PT-601", "%IW60", "AI", "Discharge pressure"],
                        ["XV-601", "%QX6.0", "DO", "Discharge valve"],
                    ]
                },
            )
            out_file = root / "exports" / "client.io-manifest.json"

            # Dry-run: --out WITHOUT --apply must write 0 files
            rc_dry, raw_dry, out_dry = _run_cli_raw(["io-manifest", str(xlsx), "--out", str(out_file)])
            self.assertEqual(rc_dry, 0)
            self.assertLessEqual(len(raw_dry.encode("utf-8")), 9000)
            self.assertFalse(out_file.exists())
            self.assertFalse(out_file.parent.exists())
            d_dry = out_dry["data"]
            self.assertTrue(d_dry["dryRun"])
            self.assertEqual(d_dry["signalCount"], 2)
            self.assertEqual(d_dry["byDirection"], {"AI": 1, "DO": 1})
            self.assertEqual(len(d_dry["sampleSignals"]), 2)
            self.assertIn("--apply", d_dry["hint"])

            # Apply: --out WITH --apply writes full raw io-manifest/v1 atomically
            rc_app, raw_app, out_app = _run_cli_raw(
                ["io-manifest", str(xlsx), "--out", str(out_file), "--apply"]
            )
            self.assertEqual(rc_app, 0)
            self.assertLessEqual(len(raw_app.encode("utf-8")), 9000)
            self.assertTrue(out_file.exists())
            d_app = out_app["data"]
            self.assertFalse(d_app["dryRun"])
            self.assertTrue(d_app["applied"])
            self.assertEqual(d_app["signalCount"], 2)

            written_bytes_1 = out_file.read_bytes()
            manifest_json = json.loads(written_bytes_1.decode("utf-8"))
            self.assertEqual(manifest_json["schema"], "io-manifest/v1")
            self.assertEqual(manifest_json["source"]["cli"], "proj")
            self.assertEqual(manifest_json["source"]["version"], __version__)
            self.assertEqual(len(manifest_json["signals"]), 2)

            # Deterministic across repeated --apply runs
            rc_app2, _, _ = _run_cli_raw(
                ["io-manifest", str(xlsx), "--out", str(out_file), "--apply"]
            )
            self.assertEqual(rc_app2, 0)
            self.assertEqual(written_bytes_1, out_file.read_bytes())

            # Loads cleanly in proj io-audit's strict io-manifest/v1 loader
            loaded = load_io_manifest(str(out_file))
            self.assertEqual(loaded["schema"], "io-manifest/v1")
            self.assertEqual(len(loaded["signals"]), 2)

    def test_large_500_tag_spreadsheet_inline_capped_under_9000_bytes(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            xlsx = root / "large_500_tags.xlsx"
            rows: List[List[str]] = [["Tag", "Endereço", "Tipo I/O", "Descrição", "Painel"]]
            dirs = ["DI", "DO", "AI", "AO"]
            for i in range(1, 501):
                d = dirs[(i - 1) % 4]
                addr = f"%IX{i // 8}.{i % 8}" if d == "DI" else (
                    f"%QX{i // 8}.{i % 8}" if d == "DO" else (
                        f"%IW{i * 2}" if d == "AI" else f"%QW{i * 2}"
                    )
                )
                rows.append([f"TAG-{i:04d}", addr, d, f"Instrument signal description number {i:04d}", "PNL-MAIN"])
            _make_xlsx(xlsx, {"IO_500": rows})

            rc, raw, out = _run_cli_raw(["io-manifest", str(xlsx)])
            self.assertEqual(rc, 0)
            raw_bytes = len(raw.encode("utf-8"))
            self.assertLessEqual(raw_bytes, 9000)

            data = out["data"]
            self.assertEqual(data["schema"], "io-manifest/v1")
            self.assertTrue(data["truncated"])
            self.assertEqual(data["totalSignals"], 500)
            self.assertEqual(data["signalCount"], 500)
            self.assertEqual(len(data["signals"]), data["shownSignals"])
            self.assertGreater(data["shownSignals"], 0)
            self.assertLess(data["shownSignals"], 500)
            self.assertIn("--out", data["hint"])
            self.assertIn("--apply", data["hint"])
            self.assertEqual(data["byDirection"], {"AI": 125, "AO": 125, "DI": 125, "DO": 125})

    def test_help_catalog_schema_and_diag_version(self) -> None:
        rc_diag, _, out_diag = _run_cli_raw(["diag", "--brief"])
        self.assertEqual(rc_diag, 0)
        self.assertEqual(out_diag["data"]["version"], "0.4.2")

        rc_help, raw_help, out_help = _run_cli_raw(["help", "--json"])
        self.assertEqual(rc_help, 0)
        self.assertLessEqual(len(raw_help.encode("utf-8")), 9500)
        verbs = {v["verb"] for v in out_help["data"]["verbs"]}
        self.assertIn("io-manifest", verbs)

        rc_sch, raw_sch, out_sch = _run_cli_raw(["help", "io-manifest", "--schema"])
        self.assertEqual(rc_sch, 0)
        self.assertLessEqual(len(raw_sch.encode("utf-8")), 2000)
        self.assertEqual(out_sch["data"]["verb"], "io-manifest")


if __name__ == "__main__":
    unittest.main()
