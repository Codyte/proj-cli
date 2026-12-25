"""Regression tests for licensee bugs A1-A4 reported against proj-cli 0.4.2."""
from __future__ import annotations

import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
for _p in (str(SRC), str(ROOT / "tests")):
    if _p not in sys.path:
        sys.path.insert(0, _p)

from proj_cli.db import connect_db, index_project  # noqa: E402
from proj_cli.dwg_provider import resolve_cad_scratch_dir  # noqa: E402
from proj_cli.report import generate_report  # noqa: E402
from test_proj_cli import _make_pdf, _run_cli  # noqa: E402


class TestA1CadScratch(unittest.TestCase):
    def test_scratch_follows_detected_cad_install_root(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp) / ".agents" / "skills" / "autocad-cli"
            (root / "bin").mkdir(parents=True)
            (root / "workspace").mkdir()
            exe = root / "bin" / "cad.exe"
            exe.write_text("", encoding="utf-8")
            with patch.dict(os.environ, {}, clear=False):
                os.environ.pop("PROJ_CAD_SCRATCH", None)
                got = Path(resolve_cad_scratch_dir(str(exe)))
            self.assertEqual(os.path.realpath(got), os.path.realpath(root / "workspace" / "scratch" / "proj_cli"))

    def test_env_override(self) -> None:
        with patch.dict(os.environ, {"PROJ_CAD_SCRATCH": "X:/sb"}):
            self.assertEqual(resolve_cad_scratch_dir("cad"), "X:/sb")

    def test_dwg_failure_flags_metadata_vs_content(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "A-001_Rev.0.dwg").write_bytes(b"AC1032" + b"\0" * 64)
            fail = ({"pages": 0, "annots": 0, "chunks": [], "entities": []}, "cad convert failed: not-sandbox")
            with patch("proj_cli.db.extract_dwg_via_cad", return_value=fail):
                res = index_project(str(root), str(root / ".proj-index.sqlite"), workers=1, with_dwg=True)
            errs = json.dumps(res)
            self.assertIn('"metadataCataloged": true', errs.replace('":true', '": true'))
            self.assertIn('"contentExtracted": false', errs.replace('":false', '": false'))


class TestA2TrailingPunct(unittest.TestCase):
    def test_term_and_tag_before_period_are_searchable(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "a.txt").write_text("TEXTOÚNICO LIT-101 solução.\n", encoding="utf-8")
            (root / "b.md").write_text("pressão diferencial FIT-105.\n", encoding="utf-8")
            index_project(str(root), str(root / ".proj-index.sqlite"), workers=1)
            rc, out = _run_cli(["search", "solução", "--type", "txt", "--dir", str(root)])
            self.assertEqual(out["data"]["totalMatched"] if "totalMatched" in out["data"] else len(out["data"].get("results", out["data"].get("hits", []))), 1, out)
            rc, out = _run_cli(["search", "FIT-105", "--type", "md", "--dir", str(root)])
            self.assertTrue(json.dumps(out).count("b.md") >= 1, out)
            rc, out = _run_cli(["search", "LIT-101", "--type", "txt", "--dir", str(root)])
            self.assertTrue(json.dumps(out).count("a.txt") >= 1, out)
            rc, out = _run_cli(["search", "FIT-105.", "--type", "md", "--dir", str(root)])
            self.assertTrue(json.dumps(out).count("b.md") >= 1, out)


class TestA3CrlfEnvelope(unittest.TestCase):
    def test_docs_spill_envelope_raw_bytes_within_limit(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            for i in range(150):
                (root / f"doc_{i:03d}_with_a_reasonably_long_name.txt").write_text(f"conteudo {i}", encoding="utf-8")
            index_project(str(root), str(root / ".proj-index.sqlite"), workers=1)
            env = {k: v for k, v in os.environ.items() if k not in ("PROJ_OUTPUT_LIMIT", "START_CLI_OUTPUT_LIMIT", "OC_BUDGET")}
            env["PYTHONPATH"] = str(SRC)
            proc = subprocess.run(
                [sys.executable, "-I", "-X", "utf8", str(ROOT / "proj.py"), "docs", "--dir", str(root), "--limit", "120"],
                capture_output=True,
                env=env,
                cwd=tmp,
            )
            raw = proc.stdout
            self.assertLessEqual(len(raw), 9500, len(raw))
            env_json = json.loads(raw.decode("utf-8"))
            self.assertTrue(env_json.get("truncated"))
            self.assertTrue(os.path.exists(env_json["spillPath"]))
            if os.linesep == "\r\n":
                self.assertTrue(raw.endswith(b"\r\n"))


class TestA4MaxCrops(unittest.TestCase):
    def test_max_crops_is_strict_total_png_ceiling(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            _make_pdf(root / "&PR-J-ZC 8005_Rev.1.pdf", ["Area 8005"], annots_page1=["ES-101", "FIT-501"])
            db_path = root / ".proj-index.sqlite"
            index_project(str(root), str(db_path), workers=1)
            conn = connect_db(str(db_path))
            try:
                res = generate_report(
                    conn, str(root / "rep"), formats=("json",), with_crops=True, max_crops=1, strict_total=True
                )
            finally:
                conn.close()
            pngs = list((root / "rep" / "crops").rglob("*.png"))
            self.assertLessEqual(len(pngs), 1, pngs)
            self.assertEqual(res["totalPngsGenerated"], len(pngs))
            self.assertEqual(res["cropsGenerated"] + res["pageImagesGenerated"], len(pngs))
            self.assertLessEqual(res["cropsGenerated"], 1)


if __name__ == "__main__":
    unittest.main()
