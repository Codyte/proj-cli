"""Command-line interface for proj-cli."""
# ====================== BEGIN NAV INDEX ======================
# NAV INDEX — auto-generated symbol map (refresh via the navindex skill: https://github.com/Codyte/navindex)
#   L67     341B  _resolve_db
#   L75     449B  cmd_index
#   L90     2.0K  cmd_docs
#   L140    1.8K  cmd_search
#   L188    2.3K  cmd_tag
#   L254    331B  cmd_area
#   L264    450B  cmd_bom_parse
#   L276    593B  cmd_bom_audit
#   L295    956B  cmd_report
#   L320    134B  cmd_open
#   L324    1.0K  cmd_diff_rev
#   L353    1.5K  cmd_io_audit
#   L393    896B  cmd_io_manifest
#   L420    2.5K  cmd_crop
#   L485    1.0K  cmd_diag
#   L514    790B  cmd_help
#   L535    133B  cmd_version
#   L539    1.5K  cmd_status
#   L573    138B  _JsonArgumentParser
#   L576    168B  .parse_args
#   L580    853B  .error
#   L596     39B  _VersionAction
#   L597    192B  .__init__
#   L600    122B  .__call__
#   L604     11K  build_parser
#   L779    432B  _configure_utf8_stdio
#   L790    350B  main
# ======================= END NAV INDEX =======================


from __future__ import annotations

import argparse
import json
import os
import platform
import re
import shutil
import sys
from typing import Any, Dict, List, Optional

import pymupdf

from . import __version__
from .area import trace_area
from .bom import audit_bom, parse_memorial
from .db import OCR_ENABLE_HINT, XLSB_HINT, connect_db, index_project
from .diff_rev import DEFAULT_INLINE_CAP_BYTES, cap_diff_payload_for_inline, diff_revisions
from .extractors import _find_ocr_engine
from .io_audit import audit_io_manifest, cap_io_audit_payload_for_inline
from .io_manifest import (
    build_io_manifest_inline_payload,
    build_io_manifest_summary_payload,
    extract_io_manifest,
    write_manifest_atomically,
)
from .paths import SUPPORTED_EXTS, default_db_path, emit_json, long_path, output_limit_bytes, strip_long_path
from .profiles import BUILTIN_PROFILE_NAMES, load_profile
from .report import generate_report
from .schema import build_help_catalog, get_verb_schema
from .server import serve_report


def _resolve_db(args: argparse.Namespace) -> tuple[str, str]:
    proj_dir = os.path.abspath(args.dir or os.getcwd())
    db_path = args.db or default_db_path(proj_dir)
    if not os.path.exists(long_path(db_path)):
        raise FileNotFoundError(f"Index not found: {db_path}. Run `proj index <dir>` first.")
    return proj_dir, db_path


def cmd_index(args: argparse.Namespace) -> int:
    proj_dir = os.path.abspath(args.dir)
    db_path = args.db or default_db_path(proj_dir)
    stats = index_project(
        proj_dir,
        db_path,
        with_dwg=args.with_dwg,
        workers=args.workers,
        force=args.force,
        profile_name=args.profile,
        ocr_fallback=not args.no_ocr,
    )
    return emit_json("index", stats, out_path=args.out, project_dir=proj_dir)


def cmd_docs(args: argparse.Namespace) -> int:
    proj_dir, db_path = _resolve_db(args)
    conn = connect_db(db_path)
    try:
        where = ["1=1"]
        params: List[Any] = []
        if args.latest:
            where.append("is_latest = 1")
        if args.code:
            where.append("(UPPER(COALESCE(doc_code,'')) LIKE ? OR UPPER(rel_path) LIKE ?)")
            pat = f"%{args.code.upper()}%"
            params.extend([pat, pat])
        if args.type:
            t = args.type.lower().lstrip(".")
            if t == "xlsx":
                where.append("ext IN ('.xlsx', '.xlsm')")
            else:
                where.append("ext = ?")
                params.append("." + t)

        rows = conn.execute(
            f"SELECT rel_path, ext, size, sha256, doc_code, rev, emissao, is_old, is_latest, latest_reason, pages, annots, ocr_status, status "
            f"FROM files WHERE {' AND '.join(where)} ORDER BY doc_code NULLS LAST, rel_path LIMIT ?",
            params + [args.limit],
        ).fetchall()

        total = conn.execute(f"SELECT COUNT(*) FROM files WHERE {' AND '.join(where)}", params).fetchone()[0]

        data: Dict[str, Any] = {
            "totalMatched": total,
            "shown": len(rows),
            "files": [dict(r) for r in rows],
        }
        if args.profile and args.profile != "auto":
            prof = load_profile(args.profile, conn)
            data["profile"] = prof.get("name", args.profile)
        if args.dups:
            dups = conn.execute(
                "SELECT sha256, COUNT(*) as cnt, GROUP_CONCAT(rel_path, ' || ') as paths "
                "FROM files GROUP BY sha256 HAVING cnt > 1 ORDER BY cnt DESC LIMIT 30"
            ).fetchall()
            data["duplicateGroups"] = [
                {"sha256": d["sha256"][:12], "count": d["cnt"], "paths": d["paths"].split(" || ")}
                for d in dups
            ]
        return emit_json("docs", data, out_path=args.out, project_dir=proj_dir)
    finally:
        conn.close()


def cmd_search(args: argparse.Namespace) -> int:
    proj_dir, db_path = _resolve_db(args)
    conn = connect_db(db_path)
    try:
        where = ["chunks_fts MATCH ?"]
        # Quote query safely for FTS5 phrase/token search if it has special chars like - or &
        q = re.sub(r"[.,;:!?]+$", "", args.query.strip()) or args.query.strip()
        if not (q.startswith('"') and q.endswith('"')) and any(c in q for c in "-&/(). "):
            fts_q = '"' + q.replace('"', '""') + '"'
        else:
            fts_q = q
        params: List[Any] = [fts_q]

        if args.latest:
            where.append("f.is_latest = 1")
        if args.type:
            t = args.type.lower().lstrip(".")
            if t == "xlsx":
                where.append("f.ext IN ('.xlsx', '.xlsm')")
            else:
                where.append("f.ext = ?")
                params.append("." + t)
        if args.scope:
            where.append("LOWER(f.rel_path) LIKE ?")
            params.append(f"%{args.scope.lower()}%")

        sql = f"""
            SELECT f.rel_path, f.doc_code, f.rev, f.ext, c.kind, c.location, c.page, c.bbox,
                   snippet(chunks_fts, 0, '[', ']', '...', 18) AS snippet
            FROM chunks_fts
            JOIN chunks c ON c.id = chunks_fts.rowid
            JOIN files f ON f.sha256 = c.sha256
            WHERE {' AND '.join(where)}
            ORDER BY f.is_latest DESC, f.rel_path, c.page, c.row_num
            LIMIT ?
        """
        rows = conn.execute(sql, params + [args.limit]).fetchall()
        data = {
            "query": args.query,
            "latestOnly": args.latest,
            "shown": len(rows),
            "hits": [dict(r) for r in rows],
        }
        return emit_json("search", data, out_path=args.out, project_dir=proj_dir)
    finally:
        conn.close()


def cmd_tag(args: argparse.Namespace) -> int:
    proj_dir, db_path = _resolve_db(args)
    conn = connect_db(db_path)
    try:
        tag_val = args.tag.strip().upper()
        where_f = "AND f.is_latest = 1" if args.latest else ""

        # 1. Exact or prefix match in entities table
        ent_rows = conn.execute(
            f"""
            SELECT f.rel_path, f.doc_code, f.rev, f.ext, e.kind, e.value, e.location, e.page, e.bbox
            FROM entities e
            JOIN files f ON f.sha256 = e.sha256
            WHERE (e.value = ? OR e.value LIKE ?) {where_f}
            ORDER BY f.ext, f.rel_path, e.page
            LIMIT ?
            """,
            (tag_val, f"%{tag_val}%", args.limit),
        ).fetchall()

        # 2. Also grab matching FTS snippets for full row/context
        fts_q = '"' + tag_val.replace('"', '""') + '"'
        ctx_rows = conn.execute(
            f"""
            SELECT f.rel_path, f.doc_code, f.rev, f.ext, c.kind, c.location, c.page, c.bbox,
                   substr(c.text, 1, 220) AS context
            FROM chunks_fts
            JOIN chunks c ON c.id = chunks_fts.rowid
            JOIN files f ON f.sha256 = c.sha256
            WHERE chunks_fts MATCH ? {where_f}
            ORDER BY f.ext, f.rel_path, c.page, c.row_num
            LIMIT ?
            """,
            (fts_q, args.limit),
        ).fetchall()

        # Group by file for clean cross-document overview
        by_file: Dict[str, Dict[str, Any]] = {}
        for r in ctx_rows:
            rp = r["rel_path"]
            entry = by_file.setdefault(
                rp,
                {"rel_path": rp, "doc_code": r["doc_code"], "rev": r["rev"], "ext": r["ext"], "matches": []},
            )
            entry["matches"].append(
                {
                    "kind": r["kind"],
                    "location": r["location"],
                    "page": r["page"],
                    "bbox": r["bbox"],
                    "context": r["context"],
                }
            )

        data = {
            "tag": tag_val,
            "latestOnly": args.latest,
            "filesMatched": len(by_file),
            "entityHits": len(ent_rows),
            "documents": list(by_file.values()),
        }
        return emit_json("tag", data, out_path=args.out, project_dir=proj_dir)
    finally:
        conn.close()


def cmd_area(args: argparse.Namespace) -> int:
    proj_dir, db_path = _resolve_db(args)
    conn = connect_db(db_path)
    try:
        res = trace_area(conn, args.target, latest_only=args.latest, limit=args.limit)
        return emit_json("area", res, out_path=args.out, project_dir=proj_dir)
    finally:
        conn.close()


def cmd_bom_parse(args: argparse.Namespace) -> int:
    parsed = parse_memorial(args.file)
    if args.filter:
        fl = args.filter.lower()
        parsed["items"] = [
            it for it in parsed["items"]
            if fl in it["codigo"].lower() or fl in it["descricao"].lower() or fl in it["disciplina"].lower()
        ]
        parsed["filteredCount"] = len(parsed["items"])
    return emit_json("bom parse", parsed, out_path=args.out)


def cmd_bom_audit(args: argparse.Namespace) -> int:
    proj_dir, db_path = _resolve_db(args)
    conn = connect_db(db_path)
    try:
        res = audit_bom(
            conn,
            args.memorial,
            scope=args.scope,
            latest_only=not args.all_revs,
            profile_name=args.profile or "auto",
        )
        if args.profile:
            prof = load_profile(args.profile, conn)
            res["profile"] = prof.get("name", args.profile)
        return emit_json("bom audit", res, out_path=args.out, project_dir=proj_dir)
    finally:
        conn.close()


def cmd_report(args: argparse.Namespace) -> int:
    proj_dir, db_path = _resolve_db(args)
    scope_slug = re.sub(r"[^A-Za-z0-9_.-]+", "_", args.scope.strip()) if args.scope else "all"
    out_dir = args.out_dir or os.path.join(proj_dir, ".proj-reports", scope_slug)
    formats = [x.strip() for x in args.format.split(",") if x.strip()]
    conn = connect_db(db_path)
    try:
        res = generate_report(
            conn,
            out_dir,
            formats=formats,
            profile_name=args.profile,
            scope=args.scope,
            memorial_path=args.memorial,
            latest_only=not args.all_revs,
            with_crops=args.with_crops,
            max_crops=args.max_crops if args.max_crops is not None else 120,
            strict_total=args.max_crops is not None,
            hookup_spec_path=args.hookup_spec,
        )
        return emit_json("report", res, project_dir=proj_dir)
    finally:
        conn.close()


def cmd_open(args: argparse.Namespace) -> int:
    return serve_report(args.path, port=args.port, open_browser=not args.no_browser)


def cmd_diff_rev(args: argparse.Namespace) -> int:
    sections = [s.strip() for s in args.only.split(",") if s.strip()] if args.only else None
    spill_root: Optional[str] = None
    if args.dir:
        spill_root = os.path.abspath(args.dir)
    elif os.path.isdir(long_path(args.target)):
        spill_root = os.path.abspath(args.target)
    elif os.path.isfile(long_path(args.target)):
        spill_root = os.path.dirname(os.path.abspath(args.target))

    res = diff_revisions(
        args.base,
        args.target,
        db_path=args.db,
        project_dir=args.dir,
        scope=args.scope,
        latest_only=not args.all_revs,
        sections=sections,
        limit=args.limit,
    )
    if args.out:
        return emit_json("diff-rev", res, out_path=args.out, project_dir=spill_root)

    cap = min(output_limit_bytes(), DEFAULT_INLINE_CAP_BYTES)
    payload = cap_diff_payload_for_inline("diff-rev", res, max_bytes=cap, project_dir=spill_root)
    sys.stdout.write(json.dumps(payload, ensure_ascii=False, separators=(",", ":")) + "\n")
    return 0


def cmd_io_audit(args: argparse.Namespace) -> int:
    proj_dir, db_path = _resolve_db(args)
    classes_arg = [c.strip().upper() for c in args.classes.split(",") if c.strip()] if args.classes else None
    sources_arg = [s.strip() for s in args.sources.split(",") if s.strip()] if args.sources else None
    aliases_arg: Optional[Dict[str, str]] = None
    if args.aliases:
        with open(long_path(args.aliases), "r", encoding="utf-8") as af:
            loaded = json.load(af)
            if isinstance(loaded, dict):
                aliases_arg = {str(k): str(v) for k, v in loaded.items()}

    conn = connect_db(db_path)
    try:
        res = audit_io_manifest(
            conn,
            args.manifest,
            scope=args.scope,
            latest_only=not args.all_revs,
            classes=classes_arg,
            include_mem=bool(args.include_mem),
            sources=sources_arg,
            aliases=aliases_arg,
        )
    finally:
        conn.close()

    res["strict"] = bool(args.strict)
    issue_count = int(res["summary"]["issueCount"])
    exit_code = 1 if (args.strict and issue_count > 0) else 0

    if args.out:
        emit_json("io-audit", res, out_path=args.out, project_dir=proj_dir)
        return exit_code

    cap = min(output_limit_bytes(), DEFAULT_INLINE_CAP_BYTES)
    payload = cap_io_audit_payload_for_inline("io-audit", res, max_bytes=cap, project_dir=proj_dir)
    sys.stdout.write(json.dumps(payload, ensure_ascii=False, separators=(",", ":")) + "\n")
    return exit_code


def cmd_io_manifest(args: argparse.Namespace) -> int:
    manifest_doc, files_scanned = extract_io_manifest(
        args.source,
        sheet=args.sheet,
        project=args.project,
    )
    if args.out:
        dry_run = bool(args.dry_run) or not bool(args.apply)
        written_bytes: Optional[int] = None
        if not dry_run:
            _, written_bytes = write_manifest_atomically(args.out, manifest_doc)
        payload = build_io_manifest_summary_payload(
            manifest_doc,
            files_scanned=files_scanned,
            out_path=args.out,
            dry_run=dry_run,
            written_bytes=written_bytes,
        )
    else:
        payload = build_io_manifest_inline_payload(
            manifest_doc,
            files_scanned=files_scanned,
        )
    sys.stdout.write(json.dumps(payload, ensure_ascii=False, separators=(",", ":")) + "\n")
    return 0


def cmd_crop(args: argparse.Namespace) -> int:
    pdf_path = os.path.abspath(args.pdf)
    doc = pymupdf.open(long_path(pdf_path))
    try:
        pidx = args.page - 1
        if pidx < 0 or pidx >= len(doc):
            return emit_json("crop", {}, ok=False, error=f"Page {args.page} out of range (1..{len(doc)})")
        page = doc[pidx]
        rect: Optional[pymupdf.Rect] = None

        if args.bbox:
            coords = [float(x) for x in args.bbox.split(",")]
            if len(coords) != 4:
                return emit_json("crop", {}, ok=False, error="--bbox must be x0,y0,x1,y1")
            rect = pymupdf.Rect(*coords)
        elif args.match:
            needle = args.match.strip()
            # 1. Search regular text
            rects = page.search_for(needle)
            if rects:
                rect = rects[0]
            else:
                # 2. Search AutoCAD SHX annotations!
                annots = page.annots()
                if annots:
                    for a in annots:
                        c = (a.info or {}).get("content", "")
                        if needle.lower() in c.lower():
                            rect = a.rect
                            break
            if rect is None:
                return emit_json("crop", {}, ok=False, error=f"Match '{needle}' not found on page {args.page}")
        else:
            rect = page.rect

        pad = args.pad
        clip = pymupdf.Rect(
            max(page.rect.x0, rect.x0 - pad),
            max(page.rect.y0, rect.y0 - pad),
            min(page.rect.x1, rect.x1 + pad),
            min(page.rect.y1, rect.y1 + pad),
        )
        pix = page.get_pixmap(clip=clip, dpi=args.dpi)
        out_png = args.out
        if not out_png:
            safe_tag = re.sub(r"[^A-Za-z0-9_-]+", "_", args.match or "crop")
            out_png = os.path.join(os.path.dirname(pdf_path), f"crop_p{args.page}_{safe_tag}.png")
        os.makedirs(long_path(os.path.dirname(os.path.abspath(out_png))), exist_ok=True)
        pix.save(long_path(out_png))
        return emit_json(
            "crop",
            {
                "pdf": strip_long_path(pdf_path),
                "page": args.page,
                "match": args.match,
                "clip": [round(clip.x0, 1), round(clip.y0, 1), round(clip.x1, 1), round(clip.y1, 1)],
                "width": pix.width,
                "height": pix.height,
                "out": strip_long_path(os.path.abspath(out_png)),
            },
        )
    finally:
        doc.close()


def cmd_diag(args: argparse.Namespace) -> int:
    """Single-call Ring-0 boot diagnostic."""
    ocr_kind, _ = _find_ocr_engine()
    cad_ok = shutil.which("cad") is not None
    pymupdf_ver = str(getattr(pymupdf, "__version__", None) or "unknown")
    next_actions = [
        "Run `proj index <dir> --profile auto` to index a project.",
        "Run `proj help --json` for the verb catalog.",
    ]
    if ocr_kind is None:
        next_actions.append(f"OCR unavailable. {OCR_ENABLE_HINT}")
    data: Dict[str, Any] = {
        "product": "proj",
        "version": __version__,
        "ring0Ready": True,
        "python": platform.python_version(),
        "pymupdf": pymupdf_ver,
        "ocrAvailable": ocr_kind is not None,
        "cadAvailable": cad_ok,
        "next": next_actions,
    }
    if not args.brief:
        data["ocrEngine"] = ocr_kind
        data["profiles"] = list(BUILTIN_PROFILE_NAMES)
        data["supportedExts"] = sorted(SUPPORTED_EXTS)
        next_actions.append(XLSB_HINT)
    return emit_json("diag", data, out_path=args.out)


def cmd_help(args: argparse.Namespace) -> int:
    verb_parts = [p for p in (args.verb or []) if p]
    if args.schema:
        if not verb_parts:
            return emit_json("help", {}, ok=False, error="Specify a verb: proj help <verb> --schema")
        target = " ".join(verb_parts)
        try:
            schema = get_verb_schema(target)
        except KeyError as exc:
            return emit_json("help", {}, ok=False, error=str(exc))
        return emit_json("help", schema)
    if args.json or not verb_parts:
        return emit_json("help", build_help_catalog())
    target = " ".join(verb_parts)
    try:
        schema = get_verb_schema(target)
    except KeyError as exc:
        return emit_json("help", {}, ok=False, error=str(exc))
    return emit_json("help", schema)


def cmd_version(args: argparse.Namespace) -> int:
    return emit_json("version", {"product": "Proj-CLI", "version": __version__})


def cmd_status(args: argparse.Namespace) -> int:
    """Compact index-state report; never creates a DB."""
    proj_dir = os.path.abspath(args.dir or os.getcwd())
    db_path = args.db or default_db_path(proj_dir)
    data: Dict[str, Any] = {
        "indexed": False,
        "projectDir": strip_long_path(proj_dir),
        "dbPath": strip_long_path(os.path.abspath(db_path)),
        "docCount": 0,
        "chunkCount": 0,
        "extensions": {},
        "lastIndexedAt": None,
        "supportedExtensions": sorted(SUPPORTED_EXTS),
    }
    if not os.path.exists(long_path(db_path)):
        data["next"] = f"Run `proj index {proj_dir}` to build the index."
        return emit_json("status", data, project_dir=proj_dir)
    conn = connect_db(db_path)
    try:
        data["docCount"] = conn.execute("SELECT COUNT(*) FROM files").fetchone()[0]
        data["chunkCount"] = conn.execute("SELECT COUNT(*) FROM chunks").fetchone()[0]
        data["extensions"] = {
            r[0]: r[1] for r in conn.execute("SELECT ext, COUNT(*) FROM files GROUP BY ext ORDER BY ext").fetchall()
        }
        row = conn.execute("SELECT value FROM meta WHERE key='indexed_at'").fetchone()
        data["lastIndexedAt"] = row[0] if row else None
        data["indexed"] = data["docCount"] > 0
        if not data["indexed"]:
            data["next"] = f"Index is empty. Run `proj index {proj_dir}`."
    finally:
        conn.close()
    return emit_json("status", data, project_dir=proj_dir)


class _JsonArgumentParser(argparse.ArgumentParser):
    """ArgumentParser whose usage errors are single-line JSON on stdout (exit 2)."""

    def parse_args(self, args=None, namespace=None):
        self._last_argv = None if args is None else list(args)
        return super().parse_args(args, namespace)

    def error(self, message: str) -> "NoReturn":  # type: ignore[name-defined]  # noqa: F821
        verb = self.prog.split(" ", 1)[1] if " " in self.prog else "proj"
        if verb == "proj":  # top-level parser reports leftovers (e.g. unknown flag after a verb)
            argv = getattr(self, "_last_argv", None)
            argv = sys.argv[1:] if argv is None else argv
            known = {a for act in self._actions if isinstance(act, argparse._SubParsersAction) for a in act.choices}
            verb = next((a for a in argv if a in known), "proj")
        payload = {
            "ok": False,
            "verb": verb,
            "error": {"code": "invalid-args", "message": message, "next": "proj help"},
        }
        sys.stdout.write(json.dumps(payload, ensure_ascii=False, separators=(",", ":")) + "\n")
        raise SystemExit(2)


class _VersionAction(argparse.Action):
    def __init__(self, option_strings, dest=argparse.SUPPRESS, default=argparse.SUPPRESS, help=None):
        super().__init__(option_strings, dest=dest, default=default, nargs=0, help=help)

    def __call__(self, parser, namespace, values, option_string=None):
        raise SystemExit(cmd_version(namespace))


def build_parser() -> argparse.ArgumentParser:
    p = _JsonArgumentParser(prog="proj", description="Engineering project indexer & cross-document auditor (JSON).")
    p.add_argument("--version", action=_VersionAction, help="Print version as JSON.")
    sub = p.add_subparsers(dest="cmd", required=True)

    p_idx = sub.add_parser("index", help="Index or incrementally update a project folder (incl. .zip transmittals).")
    p_idx.add_argument("dir", help="Project root directory.")
    p_idx.add_argument("--db", help="Custom SQLite DB path.")
    p_idx.add_argument("--profile", default="auto", help="Project profile: auto, generic, isa-5.1, iec-61355, or JSON path.")
    p_idx.add_argument("--with-dwg", action="store_true", help="Also index .dwg files via installed `cad` CLI.")
    p_idx.add_argument("--no-ocr", action="store_true", help="Disable OCR fallback for scanned PDFs.")
    p_idx.add_argument("--workers", type=int, default=8, help="Parallel worker count (default: 8).")
    p_idx.add_argument("--force", action="store_true", help="Rebuild index from scratch.")
    p_idx.add_argument("--out", help="Write full JSON output to file.")
    p_idx.set_defaults(func=cmd_index)

    p_docs = sub.add_parser("docs", help="List indexed documents, revisions, and duplicates.")
    p_docs.add_argument("--dir", help="Project root directory (default: cwd).")
    p_docs.add_argument("--db", help="Custom SQLite DB path.")
    p_docs.add_argument("--profile", default="auto", help="Project profile: auto, generic, isa-5.1, iec-61355, or JSON path.")
    p_docs.add_argument("--latest", action="store_true", help="Show only latest non-old revision per doc.")
    p_docs.add_argument("--code", help="Filter by doc code or path substring.")
    p_docs.add_argument("--type", help="Filter by extension: pdf, xlsx, dwg, docx.")
    p_docs.add_argument("--dups", action="store_true", help="Include exact duplicate groups.")
    p_docs.add_argument("--limit", type=int, default=50)
    p_docs.add_argument("--out")
    p_docs.set_defaults(func=cmd_docs)

    p_s = sub.add_parser("search", help="Full-text search (FTS5) across PDF text, PDF SHX annots, OCR, XLSX, DOCX, DWG, ZIP.")
    p_s.add_argument("query", help="Search term or phrase.")
    p_s.add_argument("--dir")
    p_s.add_argument("--db")
    p_s.add_argument("--latest", action="store_true", default=True)
    p_s.add_argument("--all-revs", dest="latest", action="store_false", help="Include obsolete/older revisions.")
    p_s.add_argument("--type", help="Filter by extension: pdf, xlsx, dwg, docx.")
    p_s.add_argument("--scope", help="Filter by relative path substring.")
    p_s.add_argument("--limit", type=int, default=30)
    p_s.add_argument("--out")
    p_s.set_defaults(func=cmd_search)

    p_t = sub.add_parser("tag", help="Cross-document X-ray for an instrument, cable, JB, or area tag.")
    p_t.add_argument("tag", help="Tag to trace (e.g. PIT-101, FT-201, JB-101).")
    p_t.add_argument("--dir")
    p_t.add_argument("--db")
    p_t.add_argument("--latest", action="store_true", default=True)
    p_t.add_argument("--all-revs", dest="latest", action="store_false")
    p_t.add_argument("--limit", type=int, default=50)
    p_t.add_argument("--out")
    p_t.set_defaults(func=cmd_tag)

    p_area = sub.add_parser("area", help="Trace an area or drawing: tags, cross-doc links, and cited doc codes.")
    p_area.add_argument("target", help="Area code, doc code, or path substring (e.g. 8003, ZC-8003).")
    p_area.add_argument("--dir", help="Project root directory (default: cwd).")
    p_area.add_argument("--db", help="Custom SQLite DB path.")
    p_area.add_argument("--latest", action="store_true", default=True)
    p_area.add_argument("--all-revs", dest="latest", action="store_false", help="Include older/obsolete revisions.")
    p_area.add_argument("--limit", type=int, default=80, help="Max unique tags to cross-trace (default: 80).")
    p_area.add_argument("--out", help="Write full JSON output to file.")
    p_area.set_defaults(func=cmd_area)

    p_bom = sub.add_parser("bom", help="Parse or cross-audit material catalog / BOM.")
    bom_sub = p_bom.add_subparsers(dest="bom_cmd", required=True)

    p_bp = bom_sub.add_parser("parse", help="Parse material catalog .xlsm/.xlsx/.pdf into structured JSON.")
    p_bp.add_argument("file", help="Path to material catalog / BOM file.")
    p_bp.add_argument("--filter", help="Filter items by code/description/discipline substring.")
    p_bp.add_argument("--out")
    p_bp.set_defaults(func=cmd_bom_parse)

    p_ba = bom_sub.add_parser("audit", help="Audit material catalog codes against indexed project lists & drawings.")
    p_ba.add_argument("memorial", help="Path to material catalog / BOM file.")
    p_ba.add_argument("--dir", help="Project root directory.")
    p_ba.add_argument("--db")
    p_ba.add_argument("--profile", default="auto", help="Project profile: auto, generic, isa-5.1, iec-61355, or JSON path.")
    p_ba.add_argument("--scope", help="Restrict audit to path substring.")
    p_ba.add_argument("--all-revs", action="store_true", help="Include older/obsolete revisions.")
    p_ba.add_argument("--out")
    p_ba.set_defaults(func=cmd_bom_audit)

    p_crop = sub.add_parser("crop", help="Render a tight PNG crop around a TAG or bbox on a PDF drawing.")
    p_crop.add_argument("pdf", help="Path to PDF file.")
    p_crop.add_argument("--page", type=int, default=1)
    p_crop.add_argument("--match", help="Text or SHX annotation to locate and crop around.")
    p_crop.add_argument("--bbox", help="Explicit x0,y0,x1,y1 coordinates.")
    p_crop.add_argument("--pad", type=float, default=120.0, help="Padding in PDF points around match (default: 120).")
    p_crop.add_argument("--dpi", type=int, default=200)
    p_crop.add_argument("--out", help="Output PNG path.")
    p_crop.set_defaults(func=cmd_crop)

    p_rep = sub.add_parser("report", help="Generate multi-format audit report (md, csv, html, json) via IR.")
    p_rep.add_argument("dir", nargs="?", default=None, help="Project root directory (default: cwd).")
    p_rep.add_argument("--scope", help="Restrict report to path substring.")
    p_rep.add_argument("--memorial", help="Explicit path to material catalog (.xlsm/.xlsx/.pdf).")
    p_rep.add_argument("--hookup-spec", help="Optional JSON hook-up/tubing audit spec path (or profile containing a 'hookup' section).")
    p_rep.add_argument("--profile", default="auto", help="Project profile: auto, generic, isa-5.1, iec-61355, or JSON path.")
    p_rep.add_argument("--format", default="md,csv,html,json", help="Comma-separated formats (default: md,csv,html,json).")
    p_rep.add_argument("--out-dir", help="Output directory (default: <dir>/.proj-reports/<scope_or_all>).")
    p_rep.add_argument("--all-revs", action="store_true", help="Include older/obsolete revisions.")
    p_rep.add_argument("--with-crops", action="store_true", help="Render PNG evidence crops around PDF bbox tags.")
    p_rep.add_argument("--max-crops", type=int, default=None, help="Max PNGs written (crops + page images) when given; default 120 crops (page images counted separately).")
    p_rep.add_argument("--db", help="Custom SQLite DB path.")
    p_rep.set_defaults(func=cmd_report)

    p_open = sub.add_parser("open", help="Serve report.html locally (127.0.0.1) so links open files natively via OS.")
    p_open.add_argument("path", help="Path to report.html or report directory.")
    p_open.add_argument("--port", type=int, default=0, help="Local HTTP port (default: ephemeral).")
    p_open.add_argument("--no-browser", action="store_true", help="Do not auto-open the browser.")
    p_open.set_defaults(func=cmd_open)

    p_diff = sub.add_parser(
        "diff-rev",
        help="Compare two indexed revisions (SQLite DBs, project dirs, JSON snapshots, or in-DB emissions).",
    )
    p_diff.add_argument("base", help="Base revision (.sqlite DB, indexed dir, .json snapshot, or emission/path filter).")
    p_diff.add_argument("target", help="Target revision (.sqlite DB, indexed dir, .json snapshot, or emission/path filter).")
    p_diff.add_argument("--dir", help="Project root directory (for in-DB emission/scope comparison).")
    p_diff.add_argument("--db", help="Custom SQLite DB path (for in-DB emission/scope comparison).")
    p_diff.add_argument("--scope", help="Filter SQLite sources by relative path substring.")
    p_diff.add_argument("--all-revs", action="store_true", help="Include non-latest/obsolete files in SQLite sources.")
    p_diff.add_argument("--only", help="Comma-separated sections to include: drawings,tags,bom.")
    p_diff.add_argument("--limit", type=int, default=0, help="Max items per added/removed/changed list (0 = auto-cap).")
    p_diff.add_argument("--out", help="Write full untruncated JSON diff to file.")
    p_diff.set_defaults(func=cmd_diff_rev)

    p_io = sub.add_parser(
        "io-audit",
        help="Cross-check indexed PDF/Excel/DWG tags & addresses against io-manifest/v1.",
    )
    p_io.add_argument("--manifest", required=True, help="Path to io-manifest/v1 JSON file.")
    p_io.add_argument("--dir", help="Project root directory (default: cwd).")
    p_io.add_argument("--db", help="Custom SQLite DB path.")
    p_io.add_argument("--scope", help="Filter indexed docs by relative path substring.")
    p_io.add_argument("--classes", help="Comma-separated signal classes to audit (default: DI,DO,AI,AO).")
    p_io.add_argument("--include-mem", action="store_true", help="Include MEM (internal memory) signals in audit.")
    p_io.add_argument("--sources", help="Comma-separated authorized source file/doc_code substrings.")
    p_io.add_argument("--aliases", help="Path to JSON map of alias_tag -> canonical_manifest_tag.")
    p_io.add_argument("--all-revs", action="store_true", help="Include older/obsolete revisions.")
    p_io.add_argument("--strict", action="store_true", help="Exit non-zero when any audit issue exists.")
    p_io.add_argument("--out", help="Write full untruncated JSON audit report to file.")
    p_io.set_defaults(func=cmd_io_audit)

    p_iom = sub.add_parser(
        "io-manifest",
        help="Extract deterministic io-manifest/v1 JSON from client specs (.xlsx/.xlsm, .pdf, .csv, dir, or SQLite DB).",
    )
    p_iom.add_argument("source", help="Path to .xlsx/.xlsm, .pdf, .csv, spec directory, or proj .sqlite/.db index.")
    p_iom.add_argument("--out", help="Target io-manifest/v1 JSON file path (dry-run unless --apply is also passed).")
    p_iom.add_argument("--apply", action="store_true", help="Write full io-manifest/v1 JSON atomically to --out.")
    p_iom.add_argument("--dry-run", action="store_true", help="Preview extraction without writing files (default when --out lacks --apply).")
    p_iom.add_argument("--sheet", help="Filter Excel workbook(s) to a specific sheet name.")
    p_iom.add_argument("--project", help="Override project name in manifest source metadata.")
    p_iom.set_defaults(func=cmd_io_manifest)

    p_diag = sub.add_parser("diag", help="Single-call Ring-0 boot diagnostic (Python, PyMuPDF, OCR, CAD).")
    p_diag.add_argument("--brief", action="store_true", help="Return compact boot diagnostic (<= 1 KB).")
    p_diag.add_argument("--out", help="Write full JSON output to file.")
    p_diag.set_defaults(func=cmd_diag)

    p_ver = sub.add_parser("version", help="Print product version as JSON.")
    p_ver.set_defaults(func=cmd_version)

    p_stat = sub.add_parser("status", help="Compact index state (doc/chunk counts, extensions, last indexed).")
    p_stat.add_argument("--dir", help="Project root directory (default: cwd).")
    p_stat.add_argument("--db", help="Custom SQLite DB path.")
    p_stat.set_defaults(func=cmd_status)

    p_help = sub.add_parser("help", help="Show compact JSON verb catalog or per-verb runnable JSON schema.")
    p_help.add_argument("verb", nargs="*", help="Verb name (e.g. io-audit, bom audit).")
    p_help.add_argument("--json", action="store_true", help="Emit compact JSON verb catalog (<= 9.5 KB).")
    p_help.add_argument("--schema", action="store_true", help="Emit runnable JSON skeleton (< 2 KB) for verb.")
    p_help.set_defaults(func=cmd_help)

    return p


def _configure_utf8_stdio() -> None:
    """Force deterministic UTF-8 stdout/stderr on Windows (avoids cp1252/U+FFFD corruption in pipes)."""
    for stream, err_mode in ((sys.stdout, "strict"), (sys.stderr, "replace")):
        reconf = getattr(stream, "reconfigure", None)
        if callable(reconf):
            try:
                reconf(encoding="utf-8", errors=err_mode)
            except Exception:
                pass


def main(argv: Optional[List[str]] = None) -> int:
    _configure_utf8_stdio()
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        return args.func(args)
    except Exception as e:
        return emit_json(getattr(args, "cmd", "proj"), {}, ok=False, error=str(e))


if __name__ == "__main__":
    raise SystemExit(main())
