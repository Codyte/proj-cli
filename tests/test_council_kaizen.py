"""Regression tests: MTEXT cleanup, error-retry, FTS5 stale postings, 0-byte DXF."""
from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
for _p in (str(ROOT / "src"), str(ROOT / "tests")):
    if _p not in sys.path:
        sys.path.insert(0, _p)

from proj_cli import dwg_provider  # noqa: E402
from proj_cli.db import _store_extracted, connect_db, index_project  # noqa: E402
from proj_cli.dwg_provider import _clean_dxf_text, extract_dwg_via_cad  # noqa: E402
from test_proj_cli import _make_pdf  # noqa: E402


def _res(text: str) -> dict:
    return {
        "pages": 1, "annots": 0, "entities": [],
        "chunks": [{"kind": "t", "location": "x", "page": 1, "row_num": None, "bbox": None, "text": text}],
    }


def _fts_ok(conn) -> None:
    conn.execute("INSERT INTO chunks_fts(chunks_fts) VALUES('integrity-check')")


class TestMtextClean(unittest.TestCase):
    def test_paragraph_break_keeps_both_lines(self) -> None:
        self.assertEqual(_clean_dxf_text(r"TAG-1\PPUMP-02; note"), "TAG-1 PUMP-02; note")

    def test_codes_stripped_and_symbols_decoded(self) -> None:
        self.assertEqual(_clean_dxf_text(r"{\fArial|b0;P-01}\L x\O y"), "P-01 x y")
        self.assertEqual(_clean_dxf_text("%%C50 %%D %%P2"), "Ø50 ° ±2")


class TestErrorRetry(unittest.TestCase):
    def test_error_status_retried_without_force(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            proj = Path(tmp) / "p"
            _make_pdf(proj / "a.pdf", ["PUMP-77 alpha"])
            db = str(Path(tmp) / "x.db")
            index_project(str(proj), db)
            conn = connect_db(db)
            conn.execute("UPDATE indexed_hashes SET status='error', error='cad convert timeout'")
            conn.commit()
            conn.close()
            index_project(str(proj), db)
            conn = connect_db(db)
            st = conn.execute("SELECT status FROM indexed_hashes").fetchone()[0]
            conn.close()
            self.assertEqual(st, "ok")


class TestFtsStale(unittest.TestCase):
    def test_reindex_removes_old_postings(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            conn = connect_db(str(Path(tmp) / "f.db"))
            _store_extracted(conn, "s1", ".pdf", _res("OLDTAG-1 pump"), "ok", None)
            _store_extracted(conn, "s1", ".pdf", _res("NEWTAG-2 valve"), "ok", None)
            _fts_ok(conn)
            q = lambda t: conn.execute("SELECT count(*) FROM chunks_fts WHERE chunks_fts MATCH ?", (t,)).fetchone()[0]
            self.assertEqual(q('"oldtag-1"'), 0)
            self.assertEqual(q('"newtag-2"'), 1)
            conn.close()

    def test_force_leaves_fts_consistent(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            proj = Path(tmp) / "p"
            _make_pdf(proj / "a.pdf", ["PUMP-77 alpha"])
            db = str(Path(tmp) / "x.db")
            index_project(str(proj), db)
            index_project(str(proj), db, force=True)
            conn = connect_db(db)
            _fts_ok(conn)
            n = conn.execute("SELECT count(*) FROM chunks_fts WHERE chunks_fts MATCH 'alpha'").fetchone()[0]
            conn.close()
            self.assertEqual(n, 1)


class TestZeroByteDxf(unittest.TestCase):
    def _run(self, cache: str, writer):
        def fake_run(cmd, **kw):
            out = cmd[cmd.index("--out") + 1]
            writer(out)
            return SimpleNamespace(returncode=0, stdout="", stderr="")

        scratch = str(Path(cache) / "scratch")
        with patch.object(dwg_provider.shutil, "which", return_value="cad"), \
             patch.object(dwg_provider, "resolve_cad_scratch_dir", return_value=scratch), \
             patch.object(dwg_provider.subprocess, "run", side_effect=fake_run):
            return extract_dwg_via_cad(str(Path(cache) / "a.dwg"), "a" * 64, str(Path(cache) / "c"))

    def test_zero_byte_conversion_rejected(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            res, err = self._run(tmp, lambda p: Path(p).write_bytes(b""))
            self.assertIn("cad convert failed", err)
            self.assertFalse((Path(tmp) / "c" / ("a" * 16 + ".dxf")).exists())

    def test_zero_byte_cache_not_trusted(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            cache = Path(tmp) / "c"
            cache.mkdir()
            (cache / ("a" * 16 + ".dxf")).write_bytes(b"")
            dxf = "0\nSECTION\n2\nENTITIES\n0\nTEXT\n10\n1\n20\n2\n1\nHELLO\n0\nENDSEC\n0\nEOF\n"
            res, err = self._run(tmp, lambda p: Path(p).write_text(dxf))
            self.assertEqual(err, "")


if __name__ == "__main__":
    unittest.main()
