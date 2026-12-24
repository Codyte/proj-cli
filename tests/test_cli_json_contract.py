"""JSON contract for --version/version/status and argparse usage errors."""

from __future__ import annotations

import io
import json
import sqlite3
import sys
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from proj_cli import __version__  # noqa: E402
from proj_cli.cli import main as cli_main  # noqa: E402


def _run(argv):
    out, err = io.StringIO(), io.StringIO()
    with redirect_stdout(out), redirect_stderr(err):
        try:
            rc = cli_main(argv)
        except SystemExit as exc:
            rc = exc.code
    return rc, out.getvalue(), err.getvalue()


@pytest.mark.parametrize("argv", [["--version"], ["version"]])
def test_version_json(argv):
    rc, out, _ = _run(argv)
    assert rc == 0
    assert out.count("\n") == 1
    d = json.loads(out)
    assert d == {"ok": True, "verb": "version", "data": {"product": "Proj-CLI", "version": __version__}}


def test_diag_brief_still_works():
    rc, out, _ = _run(["diag", "--brief"])
    assert rc == 0 and json.loads(out)["data"]["version"] == __version__


def test_status_no_index_does_not_create_db(tmp_path):
    rc, out, _ = _run(["status", "--dir", str(tmp_path)])
    d = json.loads(out)
    assert rc == 0 and d["verb"] == "status"
    assert d["data"]["indexed"] is False and d["data"]["docCount"] == 0
    assert ".pdf" in d["data"]["supportedExtensions"]
    assert not (tmp_path / ".proj-index.sqlite").exists()


def test_status_with_index(tmp_path):
    from proj_cli.db import connect_db

    db = tmp_path / ".proj-index.sqlite"
    conn = connect_db(str(db))
    for i, ext in enumerate([".pdf", ".pdf", ".xlsx"]):
        conn.execute(
            "INSERT INTO files(rel_path, ext, size, mtime, sha256) VALUES (?,?,?,?,?)",
            (f"f{i}{ext}", ext, 1, 0.0, f"h{i}"),
        )
    conn.execute("INSERT OR REPLACE INTO meta(key,value) VALUES ('indexed_at','2026-12-24T10:00:00Z')")
    conn.commit()
    conn.close()
    rc, out, _ = _run(["status", "--dir", str(tmp_path)])
    d = json.loads(out)["data"]
    assert rc == 0 and len(out.encode()) <= 9500
    assert d["indexed"] is True and d["docCount"] == 3
    assert d["extensions"] == {".pdf": 2, ".xlsx": 1}
    assert d["lastIndexedAt"] == "2026-12-24T10:00:00Z"
    assert d["dbPath"].endswith(".proj-index.sqlite")


@pytest.mark.parametrize(
    "argv,verb",
    [(["bogus"], "proj"), (["--nope"], "proj"), (["index"], "index"), (["status", "--bad"], "status")],
)
def test_invalid_args_json(argv, verb):
    rc, out, err = _run(argv)
    assert rc == 2 and err == ""
    assert out.count("\n") == 1
    d = json.loads(out)
    assert d["ok"] is False and d["verb"] == verb
    assert d["error"]["code"] == "invalid-args" and d["error"]["next"] == "proj help"
    assert d["error"]["message"]
