# `proj` — Detailed Commands & Examples

## Capabilities & Technical Details
- **Windows long-path safe (`\\?\`):** handles `>260`-char cloud/network paths without failures.
- **Exact content deduplication (`sha256`):** indexes each unique file once across folders, revisions, and archives.
- **Safe `.zip` / `.rar` transmittal indexing:** indexes supported documents inside `.zip` (and `.rar` via `7z -sccUTF-8` when available) using virtual paths (`archive.zip!/inner/path.pdf`) without extracting to disk, protected by zip-slip (`..` / absolute paths) and zip-bomb (entry count, size, and compression ratio) guards.
- **AutoCAD SHX PDF annotations + OCR fallback:** extracts `pdf_annot` text and `bbox` coordinates from CAD-plotted PDFs; detects scanned PDFs (0 text + 0 annots) and runs pluggable `tesseract`/`pytesseract` OCR when available (`ocr_status: "applied" | "skipped_no_engine"`).
- **Declarative JSON profiles:** ships built-in `generic`, `isa-5.1`, and `iec-61355` profiles under `src/proj_cli/profiles/`, plus `--profile <name-or-path.json>` overrides.
- **Revision awareness:** parses standard engineering doc codes, revisions, emissions, and obsolete folders to mark `is_latest=1`.
- **DWG via `cad` CLI:** converts `.dwg` -> cached `.dxf` (`cad convert`, headless) and indexes `TEXT`/`MTEXT`/`ATTRIB` with `(x, y)` coordinates.
- **AI-first JSON contract:** `proj help --json` (`<= 9.5 KB` catalog), `proj help <verb> --schema` (`< 2 KB` runnable skeletons), and strict `<= 9.5 KB` inline output guard with automatic `spillPath` across all verbs.

## Full Command Reference

```powershell
# Boot diagnostic (<= 1 KB JSON)
proj diag --brief

# Machine-readable verb catalog and per-verb schema
proj help --json
proj help io-audit --schema
proj help bom audit --schema

# Index a project directory (auto-detects profile)
proj index ./project --profile auto [--with-dwg] [--no-ocr] [--workers 8] [--force] [--db PATH] [--out PATH]

# List indexed documents, revisions, and exact sha256 duplicates
proj docs --dir ./project [--db PATH] [--profile NAME|PATH] [--latest] [--code PAT] [--type pdf|xlsx|dwg|docx] [--dups] [--limit N] [--out PATH]

# Full-text search (FTS5) across PDF text, SHX annots, OCR, XLSX, DOCX, DWG, and archives
proj search "PIT-101" --dir ./project [--db PATH] [--latest|--all-revs] [--type ...] [--scope SUBSTR] [--limit N] [--out PATH]

# Cross-document tag trace (instrument, cable, junction box, or area tag)
proj tag PIT-101 --dir ./project [--db PATH] [--latest|--all-revs] [--limit N] [--out PATH]

# Trace an area or drawing: tags, cross-doc links, and missing doc codes
proj area 8003 --dir ./project [--db PATH] [--latest|--all-revs] [--limit N] [--out PATH]

# Parse or cross-audit material catalog / BOM
proj bom parse ./catalog.xlsm [--filter TEXT] [--out PATH]
proj bom audit ./catalog.xlsm --dir ./project [--db PATH] [--profile NAME|PATH] [--scope SUBSTR] [--all-revs] [--out PATH]

# Compare two indexed revisions (SQLite DBs, dirs, JSON snapshots, or in-DB emissions)
proj diff-rev ./rev0.sqlite ./rev1.sqlite [--dir DIR] [--db PATH] [--scope SUBSTR] [--all-revs] [--only drawings,tags,bom] [--limit N] [--out PATH]

# Extract deterministic io-manifest/v1 from client I/O list (.xlsx/.xlsm, .pdf, .csv, dir, or SQLite DB)
proj io-manifest ./io-list.xlsx [--out ./client.io-manifest.json] [--apply] [--sheet NAME] [--project NAME]

# Cross-check indexed PDF/Excel/CSV/DWG tags & addresses against io-manifest/v1
proj io-audit --manifest ./io-manifest.json --dir ./project [--db PATH] [--scope SUBSTR] [--classes DI,DO,AI,AO] [--include-mem] [--sources LIST] [--aliases JSON] [--all-revs] [--strict] [--out FILE]

# Generate canonical IR + report.md, CSVs, offline 3-pane report.html, and report_model.json
proj report ./project [--scope SUBSTR] [--memorial PATH] [--hookup-spec PATH] [--profile auto|generic|isa-5.1|iec-61355|PATH] [--format md,csv,html,json] [--out-dir DIR] [--all-revs] [--with-crops] [--max-crops N] [--db PATH]

# Serve report.html locally (127.0.0.1) for native OS file opening
proj open ./.proj-reports/all/report.html [--port 0] [--no-browser]

# Render tight PNG crop around a text/SHX match or explicit bbox on a PDF
proj crop ./drawing.pdf --page 1 (--match PIT-101 | --bbox x0,y0,x1,y1) [--pad 120] [--dpi 200] [--out PATH]
```
