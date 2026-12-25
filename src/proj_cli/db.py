"""SQLite + FTS5 project index engine with deduplication, revision ranking, and entity graph."""
# ====================== BEGIN NAV INDEX ======================
# NAV INDEX — auto-generated symbol map (refresh via the navindex skill: https://github.com/Codyte/navindex)
#   L34     185B  OCR_ENABLE_HINT
#   L38     167B  XLSB_HINT
#   L43     2.0K  SCHEMA_SQL
#   L124     66B  _FTS_TRAIL_PUNCT_RE
#   L127    206B  fts_normalize
#   L132    673B  connect_db
#   L146    2.6K  _recompute_latest
#   L196     18K  index_project
#   L598    3.5K  _enrich_zero_annot_pdfs_from_dwg
#   L690    1.3K  _store_extracted
# ======================= END NAV INDEX =======================


from __future__ import annotations

import os
import re
import sqlite3
import tempfile
import time
import zipfile
from concurrent.futures import ProcessPoolExecutor
from typing import Any, Dict, List, Optional, Tuple

from .archive import find_rar_tool, inspect_rar_transmittal, inspect_zip_transmittal, read_zip_entry_bounded
from .dwg_provider import extract_dwg_via_cad, plot_dwg_shx_pdf
from .extractors import extract_bytes, extract_file_worker, extract_pdf
from .paths import SUPPORTED_EXTS, long_path, parse_doc_metadata, sha256_file, strip_long_path
from .profiles import load_profile

OCR_ENABLE_HINT = (
    "Enable local OCR for scanned PDFs: `winget install UB-Mannheim.TesseractOCR` "
    "(or `pip install pytesseract pillow`), then re-run `proj index --force`."
)
XLSB_HINT = (
    "Binary `.xlsb` workbooks are skipped: requires `pyxlsb` or converting to `.xlsx` "
    "(e.g. via Excel/LibreOffice), then re-run `proj index`."
)

SCHEMA_SQL = """
PRAGMA journal_mode=WAL;
PRAGMA synchronous=NORMAL;

CREATE TABLE IF NOT EXISTS meta (
    key TEXT PRIMARY KEY,
    value TEXT
);

CREATE TABLE IF NOT EXISTS files (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    rel_path TEXT UNIQUE NOT NULL,
    ext TEXT NOT NULL,
    size INTEGER NOT NULL,
    mtime REAL NOT NULL,
    sha256 TEXT NOT NULL,
    doc_code TEXT,
    rev TEXT,
    rev_num REAL DEFAULT -1,
    emissao TEXT,
    emissao_rank INTEGER DEFAULT 0,
    source_rank INTEGER DEFAULT 0,
    is_old INTEGER DEFAULT 0,
    is_latest INTEGER DEFAULT 1,
    latest_reason TEXT DEFAULT 'unique_doc',
    pages INTEGER DEFAULT 0,
    annots INTEGER DEFAULT 0,
    ocr_status TEXT DEFAULT 'not_needed',
    status TEXT DEFAULT 'ok',
    error TEXT
);

CREATE INDEX IF NOT EXISTS idx_files_sha ON files(sha256);
CREATE INDEX IF NOT EXISTS idx_files_doc ON files(doc_code, is_latest);
CREATE INDEX IF NOT EXISTS idx_files_ext ON files(ext, is_latest);

CREATE TABLE IF NOT EXISTS indexed_hashes (
    sha256 TEXT PRIMARY KEY,
    ext TEXT NOT NULL,
    pages INTEGER DEFAULT 0,
    annots INTEGER DEFAULT 0,
    ocr_status TEXT DEFAULT 'not_needed',
    status TEXT DEFAULT 'ok',
    error TEXT
);

CREATE TABLE IF NOT EXISTS chunks (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    sha256 TEXT NOT NULL,
    kind TEXT NOT NULL,
    location TEXT NOT NULL,
    page INTEGER,
    row_num INTEGER,
    bbox TEXT,
    text TEXT NOT NULL
);

CREATE INDEX IF NOT EXISTS idx_chunks_sha ON chunks(sha256);

CREATE VIRTUAL TABLE IF NOT EXISTS chunks_fts USING fts5(
    text,
    content='chunks',
    content_rowid='id',
    tokenize="unicode61 tokenchars '-_./&()'"
);

CREATE TABLE IF NOT EXISTS entities (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    sha256 TEXT NOT NULL,
    kind TEXT NOT NULL,
    value TEXT NOT NULL,
    location TEXT NOT NULL,
    page INTEGER,
    bbox TEXT
);

CREATE INDEX IF NOT EXISTS idx_entities_val ON entities(value, kind);
CREATE INDEX IF NOT EXISTS idx_entities_sha ON entities(sha256);
"""


_FTS_TRAIL_PUNCT_RE = re.compile(r"[.,;:!?]+(?=\s|$|[)\]\"'])")


def fts_normalize(text: str) -> str:
    """Detach sentence-ending punctuation from tokens (tokenchars keeps '.'), preserving internal hyphens/dots."""
    return _FTS_TRAIL_PUNCT_RE.sub(" ", text or "")


def connect_db(db_path: str) -> sqlite3.Connection:
    conn = sqlite3.connect(long_path(db_path))
    conn.row_factory = sqlite3.Row
    conn.executescript(SCHEMA_SQL)
    # Lightweight schema migration for pre-existing index DBs
    for table in ("files", "indexed_hashes"):
        cols = {r[1] for r in conn.execute(f"PRAGMA table_info({table})").fetchall()}
        if "ocr_status" not in cols:
            conn.execute(f"ALTER TABLE {table} ADD COLUMN ocr_status TEXT DEFAULT 'not_needed'")
        if table == "files" and "latest_reason" not in cols:
            conn.execute("ALTER TABLE files ADD COLUMN latest_reason TEXT DEFAULT 'unique_doc'")
    return conn


def _recompute_latest(conn: sqlite3.Connection) -> None:
    """Mark is_latest=1 on newest non-old file(s) per doc_code or normalized rev-stem group, recording latest_reason."""
    conn.execute(
        "UPDATE files SET is_latest = CASE WHEN is_old = 1 THEN 0 ELSE 1 END, "
        "latest_reason = CASE WHEN is_old = 1 THEN 'obsolete_folder' ELSE 'unique_doc' END"
    )
    rows = conn.execute(
        "SELECT id, rel_path, doc_code, rev, rev_num, emissao_rank, source_rank, is_old, ext "
        "FROM files"
    ).fetchall()
    # Group by (doc_code, ext_group), or fallback to normalized rev-stripped stem when doc_code is absent
    groups: Dict[Tuple[str, str], List[sqlite3.Row]] = {}
    for r in rows:
        ext_grp = "xlsx" if r["ext"] in (".xlsx", ".xlsm") else r["ext"].lstrip(".")
        grp_key: Optional[str] = r["doc_code"]
        if not grp_key:
            meta = parse_doc_metadata(r["rel_path"])
            grp_key = meta.get("doc_group")
            if not grp_key:
                # Also group identical non-rev stems across directories/copies if rev is absent
                base_stem = os.path.splitext(os.path.basename(r["rel_path"].replace("/", "\\")))[0].strip().upper()
                if base_stem:
                    grp_key = "STEM:" + base_stem
        if grp_key:
            groups.setdefault((grp_key, ext_grp), []).append(r)

    updates: List[Tuple[int, str, int]] = []
    for (grp_key, _eg), items in groups.items():
        active = [x for x in items if x["is_old"] == 0]
        if not active:
            continue
        if len(active) == 1:
            reason = "unique_in_group" if len(items) > 1 else "unique_doc"
            updates.append((1, reason, active[0]["id"]))
            continue
        # Only collapse STEM:-only groups if at least one file has an explicit rev or identical stem duplicates exist
        if grp_key.startswith("STEM:") and all(x["rev"] is None for x in active):
            # Multiple files with identical filename in different dirs -> pick highest (emissao_rank, source_rank)
            pass
        best = max(active, key=lambda x: (x["rev_num"], x["emissao_rank"], x["source_rank"]))
        winner_id = best["id"]
        winner_label = f"Rev.{best['rev']}" if best["rev"] else os.path.basename(best["rel_path"].replace("/", "\\"))
        updates.append((1, "highest_rev_in_group", winner_id))
        for x in active:
            if x["id"] != winner_id:
                updates.append((0, f"superseded_by:{winner_label}", x["id"]))
    if updates:
        conn.executemany("UPDATE files SET is_latest = ?, latest_reason = ? WHERE id = ?", updates)


def index_project(
    project_dir: str,
    db_path: str,
    *,
    with_dwg: bool = False,
    workers: int = 8,
    force: bool = False,
    profile_name: str = "auto",
    ocr_fallback: bool = True,
) -> Dict[str, Any]:
    t0 = time.perf_counter()
    lroot = long_path(project_dir)
    conn = connect_db(db_path)

    existing_files: Dict[str, Tuple[int, float, str]] = {}
    if not force:
        for r in conn.execute("SELECT rel_path, size, mtime, sha256 FROM files"):
            existing_files[r["rel_path"]] = (r["size"], r["mtime"], r["sha256"])

    indexed_hashes: Dict[str, Tuple[int, int, str, str, Optional[str]]] = {}
    if not force:
        for r in conn.execute("SELECT sha256, pages, annots, ocr_status, status, error FROM indexed_hashes WHERE status != 'error'"):
            indexed_hashes[r["sha256"]] = (
                r["pages"],
                r["annots"],
                r["ocr_status"] or "not_needed",
                r["status"],
                r["error"],
            )
    else:
        conn.executescript(
            "DELETE FROM files; DELETE FROM chunks; DELETE FROM entities; DELETE FROM indexed_hashes;"
        )
        conn.execute("INSERT INTO chunks_fts(chunks_fts) VALUES('delete-all')")

    discovered: List[Dict[str, Any]] = []
    zip_refs: Dict[str, Tuple[str, str]] = {}  # sha256 -> (zip_abs_path, zip_info_name)
    zip_security_skipped: List[Dict[str, str]] = []
    zip_entries_discovered = 0
    rar_entries_discovered = 0
    rar_bytes_by_sha: Dict[str, Tuple[bytes, str, str]] = {}  # sha -> (raw_bytes, ext, vrel)
    rar_tool = find_rar_tool()
    skipped_by_ext: Dict[str, int] = {}
    seen_rel = set()
    errors: List[Dict[str, str]] = []

    for dp, dns, fns in os.walk(lroot):
        dns[:] = [d for d in dns if not d.startswith(".proj-")]
        for fn in fns:
            if fn.startswith("~$") or fn.startswith(".proj-"):
                continue
            ext = os.path.splitext(fn)[1].lower()
            full = os.path.join(dp, fn)
            rel = os.path.relpath(full, lroot)

            if ext == ".zip":
                st = os.stat(full)
                try:
                    accepted, rejected = inspect_zip_transmittal(full, supported_exts=SUPPORTED_EXTS)
                except Exception as exc:
                    errors.append({"sha256": "", "path": strip_long_path(full), "error": f"zip error: {exc}"})
                    continue
                zip_rel_fwd = rel.replace("\\", "/")
                for rej in rejected:
                    zip_security_skipped.append(
                        {"archive": zip_rel_fwd, "entry": rej["entry"], "reason": rej["reason"]}
                    )
                for zitem in accepted:
                    inner = str(zitem["inner_path"])
                    vrel = f"{zip_rel_fwd}!/{inner}"
                    zsha = str(zitem["sha256"])
                    zext = str(zitem["ext"])
                    zsize = int(zitem["size"])
                    seen_rel.add(vrel)
                    zip_entries_discovered += 1
                    meta = parse_doc_metadata(f"{zip_rel_fwd}/{inner}")
                    discovered.append(
                        {
                            "rel_path": vrel,
                            "abs_path": "",
                            "ext": zext,
                            "size": zsize,
                            "mtime": st.st_mtime,
                            "sha256": zsha,
                            "from_zip": True,
                            "zip_abs": full,
                            "zip_info_name": str(zitem["zip_info_name"]),
                            **meta,
                        }
                    )
                    if zsha not in zip_refs:
                        zip_refs[zsha] = (full, str(zitem["zip_info_name"]))
                continue

            if ext == ".rar":
                if rar_tool is None:
                    skipped_by_ext[".rar"] = skipped_by_ext.get(".rar", 0) + 1
                    continue
                st = os.stat(full)
                try:
                    accepted, rejected = inspect_rar_transmittal(full, supported_exts=SUPPORTED_EXTS, tool=rar_tool)
                except Exception as exc:
                    errors.append({"sha256": "", "path": strip_long_path(full), "error": f"rar error: {exc}"})
                    continue
                rar_rel_fwd = rel.replace("\\", "/")
                for rej in rejected:
                    zip_security_skipped.append(
                        {"archive": rar_rel_fwd, "entry": rej["entry"], "reason": rej["reason"]}
                    )
                    if any(tok in str(rej.get("reason", "")) for tok in ("rar_empty_extract:", "7z extract failed", "unrar extract failed")):
                        errors.append(
                            {
                                "sha256": "",
                                "path": f"{rar_rel_fwd}!/{rej['entry']}",
                                "error": rej["reason"],
                            }
                        )
                for ritem in accepted:
                    inner = str(ritem["inner_path"])
                    vrel = f"{rar_rel_fwd}!/{inner}"
                    rsha = str(ritem["sha256"])
                    rext = str(ritem["ext"])
                    rsize = int(ritem["size"])
                    seen_rel.add(vrel)
                    rar_entries_discovered += 1
                    meta = parse_doc_metadata(f"{rar_rel_fwd}/{inner}")
                    discovered.append(
                        {
                            "rel_path": vrel,
                            "abs_path": "",
                            "ext": rext,
                            "size": rsize,
                            "mtime": st.st_mtime,
                            "sha256": rsha,
                            "from_zip": False,
                            "from_rar": True,
                            **meta,
                        }
                    )
                    if rsha not in rar_bytes_by_sha and isinstance(ritem.get("raw_bytes"), (bytes, bytearray)):
                        rar_bytes_by_sha[rsha] = (bytes(ritem["raw_bytes"]), rext, vrel)
                continue

            if ext not in SUPPORTED_EXTS:
                ext_key = ext if ext else "(no-ext)"
                skipped_by_ext[ext_key] = skipped_by_ext.get(ext_key, 0) + 1
                continue
            seen_rel.add(rel)
            st = os.stat(full)
            prev = existing_files.get(rel)
            if prev and prev[0] == st.st_size and abs(prev[1] - st.st_mtime) < 1e-3:
                sha = prev[2]
            else:
                sha = sha256_file(full)
            meta = parse_doc_metadata(rel)
            discovered.append(
                {
                    "rel_path": rel,
                    "abs_path": full,
                    "ext": ext,
                    "size": st.st_size,
                    "mtime": st.st_mtime,
                    "sha256": sha,
                    "from_zip": False,
                    **meta,
                }
            )

    # Remove deleted files
    removed = [r for r in existing_files if r not in seen_rel]
    if removed:
        conn.executemany("DELETE FROM files WHERE rel_path = ?", [(r,) for r in removed])

    # Determine unique hashes needing extraction
    to_extract: Dict[str, Tuple[str, str]] = {}
    zip_to_extract: Dict[str, Tuple[str, str, str]] = {}  # sha -> (zip_abs, zip_info_name, ext)
    dwg_to_extract: Dict[str, Tuple[str, bool, str]] = {}  # sha -> (path_or_zip, from_zip, zip_info_name)
    for item in discovered:
        sha = item["sha256"]
        ext = item["ext"]
        if sha in indexed_hashes:
            if ext == ".dwg" and with_dwg and indexed_hashes[sha][3] == "skipped_dwg":
                if item.get("from_zip"):
                    dwg_to_extract[sha] = (item["zip_abs"], True, item["zip_info_name"])
                else:
                    dwg_to_extract[sha] = (item["abs_path"], False, "")
            continue
        if ext == ".dwg":
            if with_dwg:
                if item.get("from_zip"):
                    dwg_to_extract[sha] = (item["zip_abs"], True, item["zip_info_name"])
                else:
                    dwg_to_extract[sha] = (item["abs_path"], False, "")
            else:
                indexed_hashes[sha] = (0, 0, "not_needed", "skipped_dwg", "Run with --with-dwg to index via cad CLI")
                conn.execute(
                    "INSERT OR REPLACE INTO indexed_hashes(sha256, ext, pages, annots, ocr_status, status, error) VALUES (?,?,?,?,?,?,?)",
                    (sha, ext, 0, 0, "not_needed", "skipped_dwg", "Run with --with-dwg to index via cad CLI"),
                )
        elif item.get("from_rar"):
            # Handled directly from in-memory rar_bytes_by_sha below
            continue
        elif item.get("from_zip"):
            if sha not in to_extract and sha not in zip_to_extract:
                zip_to_extract[sha] = (item["zip_abs"], item["zip_info_name"], ext)
        else:
            if sha not in to_extract:
                to_extract[sha] = (item["abs_path"], ext)
                zip_to_extract.pop(sha, None)

    # Parallel extract PDF / XLSX / DOCX from filesystem
    extracted_count = 0
    if to_extract:
        jobs = [(sha, ap, ext, ocr_fallback) for sha, (ap, ext) in to_extract.items()]
        max_w = max(1, min(workers, len(jobs), os.cpu_count() or 4))
        if max_w == 1 or len(jobs) <= 2:
            results = [extract_file_worker(j) for j in jobs]
        else:
            with ProcessPoolExecutor(max_workers=max_w) as ex:
                results = list(ex.map(extract_file_worker, jobs))

        for sha, res, err in results:
            ext = to_extract[sha][1]
            status = "error" if err else "ok"
            ocr_st = str(res.get("ocr_status") or "not_needed")
            if err:
                errors.append({"sha256": sha[:12], "path": strip_long_path(to_extract[sha][0]), "error": err})
            _store_extracted(conn, sha, ext, res, status, err or None)
            indexed_hashes[sha] = (res["pages"], res["annots"], ocr_st, status, err or None)
            extracted_count += 1

    # In-memory extraction for unique .zip transmittal entries (zero extraction to project tree)
    if zip_to_extract:
        by_zip: Dict[str, List[Tuple[str, str, str]]] = {}
        for sha, (zabs, zname, ext) in zip_to_extract.items():
            by_zip.setdefault(zabs, []).append((sha, zname, ext))
        for zabs, zentries in by_zip.items():
            try:
                with zipfile.ZipFile(long_path(zabs), "r") as zf:
                    for sha, zname, ext in zentries:
                        try:
                            info = zf.getinfo(zname)
                            raw_bytes = read_zip_entry_bounded(zf, info)
                            res = extract_bytes(raw_bytes, ext, ocr_fallback=ocr_fallback)
                            err = ""
                        except Exception as exc:
                            res = {"pages": 0, "annots": 0, "ocr_status": "not_needed", "chunks": [], "entities": []}
                            err = str(exc)
                        status = "error" if err else "ok"
                        ocr_st = str(res.get("ocr_status") or "not_needed")
                        if err:
                            errors.append({"sha256": sha[:12], "path": f"{strip_long_path(zabs)}!/{zname}", "error": err})
                        _store_extracted(conn, sha, ext, res, status, err or None)
                        indexed_hashes[sha] = (res["pages"], res["annots"], ocr_st, status, err or None)
                        extracted_count += 1
            except Exception as exc:
                for sha, zname, ext in zentries:
                    err = f"zip open error: {exc}"
                    res = {"pages": 0, "annots": 0, "ocr_status": "not_needed", "chunks": [], "entities": []}
                    errors.append({"sha256": sha[:12], "path": f"{strip_long_path(zabs)}!/{zname}", "error": err})
                    _store_extracted(conn, sha, ext, res, "error", err)
                    indexed_hashes[sha] = (0, 0, "not_needed", "error", err)

    # In-memory extraction for unique .rar transmittal entries (zero extraction to project tree)
    if rar_bytes_by_sha:
        for sha, (raw_bytes, ext, vrel) in rar_bytes_by_sha.items():
            if sha in indexed_hashes or ext == ".dwg":
                continue
            try:
                res = extract_bytes(raw_bytes, ext, ocr_fallback=ocr_fallback)
                err = ""
            except Exception as exc:
                res = {"pages": 0, "annots": 0, "ocr_status": "not_needed", "chunks": [], "entities": []}
                err = str(exc)
            status = "error" if err else "ok"
            ocr_st = str(res.get("ocr_status") or "not_needed")
            if err:
                errors.append({"sha256": sha[:12], "path": vrel, "error": err})
            _store_extracted(conn, sha, ext, res, status, err or None)
            indexed_hashes[sha] = (res["pages"], res["annots"], ocr_st, status, err or None)
            extracted_count += 1

    # Sequential DWG extraction via cad CLI (Ring 1B headless) when --with-dwg
    dwg_extracted = 0
    if dwg_to_extract:
        cache_dir = os.path.join(os.path.abspath(project_dir), ".proj-cache", "dxf")
        for sha, (ap, from_zip, zname) in dwg_to_extract.items():
            if from_zip:
                with tempfile.TemporaryDirectory(prefix="proj_zip_dwg_") as td:
                    tmp_dwg = os.path.join(td, f"{sha[:16]}.dwg")
                    try:
                        with zipfile.ZipFile(long_path(ap), "r") as zf:
                            data = read_zip_entry_bounded(zf, zf.getinfo(zname))
                        with open(tmp_dwg, "wb") as out_f:
                            out_f.write(data)
                        res, err = extract_dwg_via_cad(tmp_dwg, sha, cache_dir)
                    except Exception as exc:
                        res, err = {"pages": 0, "annots": 0, "chunks": [], "entities": []}, str(exc)
            else:
                res, err = extract_dwg_via_cad(ap, sha, cache_dir)
            status = "error" if err else "ok"
            if err:
                errors.append({"sha256": sha[:12], "path": strip_long_path(ap), "error": err, "metadataCataloged": True, "contentExtracted": False})
            _store_extracted(conn, sha, ".dwg", res, status, err or None)
            indexed_hashes[sha] = (res["pages"], res["annots"], "not_needed", status, err or None)
            dwg_extracted += 1

    # Upsert files table
    file_rows = []
    for item in discovered:
        ih = indexed_hashes.get(item["sha256"], (0, 0, "not_needed", "ok", None))
        file_rows.append(
            (
                item["rel_path"],
                item["ext"],
                item["size"],
                item["mtime"],
                item["sha256"],
                item["doc_code"],
                item["rev"],
                item["rev_num"],
                item["emissao"],
                item["emissao_rank"],
                item["source_rank"],
                item["is_old"],
                ih[0],
                ih[1],
                ih[2],
                ih[3],
                ih[4],
            )
        )
    conn.executemany(
        """
        INSERT INTO files(
            rel_path, ext, size, mtime, sha256, doc_code, rev, rev_num,
            emissao, emissao_rank, source_rank, is_old, pages, annots, ocr_status, status, error
        ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
        ON CONFLICT(rel_path) DO UPDATE SET
            size=excluded.size, mtime=excluded.mtime, sha256=excluded.sha256,
            doc_code=excluded.doc_code, rev=excluded.rev, rev_num=excluded.rev_num,
            emissao=excluded.emissao, emissao_rank=excluded.emissao_rank,
            source_rank=excluded.source_rank, is_old=excluded.is_old,
            pages=excluded.pages, annots=excluded.annots, ocr_status=excluded.ocr_status,
            status=excluded.status, error=excluded.error
        """,
        file_rows,
    )

    _recompute_latest(conn)
    shx_enriched = _enrich_zero_annot_pdfs_from_dwg(conn, project_dir)
    resolved_prof = load_profile(profile_name, conn)
    conn.execute("INSERT OR REPLACE INTO meta(key, value) VALUES ('project_dir', ?)", (os.path.abspath(project_dir),))
    conn.execute("INSERT OR REPLACE INTO meta(key, value) VALUES ('indexed_at', ?)", (str(int(time.time())),))
    conn.execute("INSERT OR REPLACE INTO meta(key, value) VALUES ('profile', ?)", (str(resolved_prof.get("name", "generic")),))
    conn.commit()

    ocr_applied = conn.execute("SELECT COUNT(*) FROM files WHERE ocr_status = 'applied'").fetchone()[0]
    ocr_skipped = conn.execute("SELECT COUNT(*) FROM files WHERE ocr_status = 'skipped_no_engine'").fetchone()[0]

    stats = {
        "projectDir": os.path.abspath(project_dir),
        "dbPath": os.path.abspath(db_path),
        "profile": str(resolved_prof.get("name", "generic")),
        "elapsedSec": round(time.perf_counter() - t0, 2),
        "totalFiles": len(discovered),
        "uniqueHashes": len({i["sha256"] for i in discovered}),
        "extractedNow": extracted_count,
        "dwgExtractedNow": dwg_extracted,
        "zipEntriesIndexed": zip_entries_discovered,
        "rarEntriesIndexed": rar_entries_discovered,
        "zipSecuritySkipped": len(zip_security_skipped),
        "zipSecurityDetails": zip_security_skipped[:10],
        "ocrApplied": ocr_applied,
        "ocrSkippedNoEngine": ocr_skipped,
        "shxEnrichedFromDwg": shx_enriched,
        "removedFiles": len(removed),
        "totalChunks": conn.execute("SELECT COUNT(*) FROM chunks").fetchone()[0],
        "totalEntities": conn.execute("SELECT COUNT(*) FROM entities").fetchone()[0],
        "latestFiles": conn.execute("SELECT COUNT(*) FROM files WHERE is_latest = 1").fetchone()[0],
        "skippedByExt": dict(sorted(skipped_by_ext.items())),
        "errorsCount": len(errors),
        "errors": errors[:10],
    }
    if skipped_by_ext.get(".rar", 0) > 0:
        stats["rarNote"] = (
            "Detected .rar archive(s). Convert to .zip (e.g. via 7z/WinRAR preserving folder provenance) "
            "and re-run `proj index` for zero-extract transmittal indexing."
        )
    next_hints: List[str] = []
    if ocr_skipped > 0:
        next_hints.append(f"OCR skipped for {ocr_skipped} scanned PDF(s). {OCR_ENABLE_HINT}")
    if skipped_by_ext.get(".xlsb", 0) > 0:
        next_hints.append(f"Skipped {skipped_by_ext['.xlsb']} .xlsb file(s). {XLSB_HINT}")
    if skipped_by_ext.get(".rar", 0) > 0:
        next_hints.append(stats["rarNote"])
    stats["next"] = next_hints if next_hints else [
        "Run `proj docs --latest` or `proj search <query>` to inspect indexed files."
    ]
    conn.close()
    return stats


def _enrich_zero_annot_pdfs_from_dwg(conn: sqlite3.Connection, project_dir: str) -> int:
    """Enrich 0-annot latest PDFs with exact SHX annotations plotted from their same-rev .dwg sibling."""
    candidates = conn.execute(
        """
        SELECT DISTINCT sha256, doc_code, rev_num, pages, rel_path
        FROM files
        WHERE is_latest = 1 AND ext = '.pdf' AND COALESCE(annots, 0) = 0 AND status = 'ok'
        ORDER BY doc_code NULLS LAST, rel_path
        """
    ).fetchall()
    if not candidates:
        return 0

    shx_cache_dir = os.path.join(os.path.abspath(project_dir), ".proj-cache", "shx-pdf")
    enriched = 0
    seen_shas = set()
    for row in candidates:
        pdf_sha = row["sha256"]
        if pdf_sha in seen_shas:
            continue
        seen_shas.add(pdf_sha)

        dwg_row = None
        if row["doc_code"]:
            dwg_row = conn.execute(
                """
                SELECT sha256, rel_path FROM files
                WHERE ext = '.dwg' AND doc_code = ? AND rev_num = ?
                ORDER BY is_latest DESC, is_old ASC, source_rank DESC
                LIMIT 1
                """,
                (row["doc_code"], row["rev_num"]),
            ).fetchone()
        if not dwg_row:
            stem_dwg = os.path.splitext(row["rel_path"])[0] + ".dwg"
            dwg_row = conn.execute(
                "SELECT sha256, rel_path FROM files WHERE ext = '.dwg' AND LOWER(rel_path) = LOWER(?) LIMIT 1",
                (stem_dwg,),
            ).fetchone()
        if not dwg_row:
            continue

        dwg_abs = os.path.join(os.path.abspath(project_dir), dwg_row["rel_path"])
        pdf_abs = os.path.join(os.path.abspath(project_dir), row["rel_path"])
        if not os.path.exists(long_path(dwg_abs)):
            continue

        plotted_pdf, err = plot_dwg_shx_pdf(
            dwg_abs,
            dwg_row["sha256"],
            shx_cache_dir,
            target_pdf_path=pdf_abs if os.path.exists(long_path(pdf_abs)) else None,
        )
        if err or not plotted_pdf:
            continue

        try:
            res = extract_pdf(plotted_pdf)
        except Exception:
            continue

        orig_pages = int(row["pages"] or 0)
        if orig_pages > 0 and int(res.get("pages") or 0) != orig_pages:
            continue

        annot_chunks = [c for c in res.get("chunks", []) if c.get("kind") == "pdf_annot"]
        if not annot_chunks:
            continue
        annot_entities = [e for e in res.get("entities", []) if str(e.get("location", "")).endswith(":annot")]

        cur = conn.cursor()
        for ch in annot_chunks:
            cur.execute(
                "INSERT INTO chunks(sha256, kind, location, page, row_num, bbox, text) VALUES (?,?,?,?,?,?,?)",
                (pdf_sha, ch["kind"], ch["location"], ch["page"], ch["row_num"], ch["bbox"], ch["text"]),
            )
            rowid = cur.lastrowid
            cur.execute("INSERT INTO chunks_fts(rowid, text) VALUES (?, ?)", (rowid, fts_normalize(ch["text"])))
        if annot_entities:
            conn.executemany(
                "INSERT INTO entities(sha256, kind, value, location, page, bbox) VALUES (?,?,?,?,?,?)",
                [(pdf_sha, e["kind"], e["value"], e["location"], e["page"], e["bbox"]) for e in annot_entities],
            )

        annot_cnt = len(annot_chunks)
        conn.execute("UPDATE indexed_hashes SET annots = ? WHERE sha256 = ?", (annot_cnt, pdf_sha))
        conn.execute("UPDATE files SET annots = ? WHERE sha256 = ?", (annot_cnt, pdf_sha))
        enriched += 1

    return enriched


def _store_extracted(
    conn: sqlite3.Connection,
    sha: str,
    ext: str,
    res: Dict[str, Any],
    status: str,
    error: Optional[str],
) -> None:
    ocr_st = str(res.get("ocr_status") or "not_needed")
    for old_id, old_text in conn.execute("SELECT id, text FROM chunks WHERE sha256 = ?", (sha,)).fetchall():
        conn.execute(
            "INSERT INTO chunks_fts(chunks_fts, rowid, text) VALUES('delete', ?, ?)",
            (old_id, fts_normalize(old_text)),
        )
    conn.execute("DELETE FROM chunks WHERE sha256 = ?", (sha,))
    conn.execute("DELETE FROM entities WHERE sha256 = ?", (sha,))
    conn.execute(
        "INSERT OR REPLACE INTO indexed_hashes(sha256, ext, pages, annots, ocr_status, status, error) VALUES (?,?,?,?,?,?,?)",
        (sha, ext, res["pages"], res["annots"], ocr_st, status, error),
    )
    if res["chunks"]:
        cur = conn.cursor()
        for ch in res["chunks"]:
            cur.execute(
                "INSERT INTO chunks(sha256, kind, location, page, row_num, bbox, text) VALUES (?,?,?,?,?,?,?)",
                (sha, ch["kind"], ch["location"], ch["page"], ch["row_num"], ch["bbox"], ch["text"]),
            )
            rowid = cur.lastrowid
            cur.execute("INSERT INTO chunks_fts(rowid, text) VALUES (?, ?)", (rowid, fts_normalize(ch["text"])))
    if res["entities"]:
        conn.executemany(
            "INSERT INTO entities(sha256, kind, value, location, page, bbox) VALUES (?,?,?,?,?,?)",
            [(sha, e["kind"], e["value"], e["location"], e["page"], e["bbox"]) for e in res["entities"]],
        )
