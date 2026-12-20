# Proj-CLI (`proj`)

Offline-first engineering document indexer and cross-discipline auditor for multi-discipline projects (PDFs including AutoCAD SHX annotations and OCR fallback, Excel `.xlsx`/`.xlsm`, DOCX, DWG via `cad` CLI, and `.zip` transmittals).

Built on local **SQLite + FTS5** with an AI-first JSON contract (`<= 9.5 KB` inline output guard with automatic `spillPath`, machine-readable verb catalog, and `< 2 KB` verb schemas).

## Key Capabilities

- **Multi-format local indexing:** PDFs (`pymupdf`), AutoCAD SHX PDF annotations (`pdf_annot` + `bbox`), optional `tesseract`/`pytesseract` OCR fallback for scanned PDFs, Excel `.xlsx`/`.xlsm`, DOCX, DWG (converted headless via `cad convert`), and `.zip` transmittals.
- **Safe `.zip` transmittal indexing:** indexes documents directly inside `.zip` archives using virtual paths (`archive.zip!/inner/path.pdf`) without extracting to disk, with zip-slip and zip-bomb guards.
- **Exact content deduplication (`sha256`):** indexes each unique file once across folders, revisions, and transmittals.
- **Windows long-path safe (`\\?\`):** handles `>260`-char cloud/network paths without failures.
- **Revision awareness:** parses engineering document codes, revisions, emissions, and obsolete folders to mark `is_latest=1`.
- **Declarative JSON profiles:** built-in `generic`, `isa-5.1`, and `iec-61355` profiles under `src/proj_cli/profiles/`, plus `--profile <path.json>` overrides.
- **Cross-discipline `io-audit`:** cross-checks indexed PDF/Excel/DWG tags, addresses, and directions against `io-manifest/v1` (`ADDRESS_MISMATCH`, `DIRECTION_MISMATCH`, `MISSING_IN_DOCS`, `MISSING_IN_PLC`).
- **AI-first JSON contract:** `proj help --json` (`<= 9.5 KB`), `proj help <verb> --schema` (`< 2 KB`), and strict `<= 9.5 KB` inline output budget across all verbs.

## Install

### Option 1 — Via Codyte CLI Hub (Recommended on Windows)

Install via [Codyte CLI](https://startautomation.com.br/codyte/) (SHA-256 verified, user-space, includes embedded Python + `pymupdf`):

```powershell
codyte install proj --apply
```

Once installed, run `proj` directly or forward through `codyte proj <args...>`.

### Option 2 — Standalone Windows Bundle (Zero-Python)

Download `proj-cli-0.1.0-win-x64.zip` from [GitHub Releases](https://github.com/Codyte/proj-cli/releases), extract it, and run `proj.cmd`.

### Option 3 — From Source (Python 3.10+)

```bash
git clone https://github.com/Codyte/proj-cli.git
cd proj-cli
pip install -e .
# Optional OCR support (requires Tesseract binary on PATH):
pip install -e ".[ocr]"
```

## Quick Start

```powershell
# Index a project directory (auto-detects profile)
proj index ./my-project --profile auto

# List latest-revision documents
proj docs --dir ./my-project --latest

# Full-text search across PDFs, Excel, DOCX, DWG, and .zip transmittals
proj search "PT-101" --dir ./my-project --latest

# Trace a tag across all disciplines
proj tag PT-101 --dir ./my-project

# Trace an area or drawing (tags, cross-doc links, missing references)
proj area "AREA-01" --dir ./my-project

# Compare two revisions
proj diff-rev ./revA ./revB --only drawings,tags,bom

# Audit PLC I/O manifest against indexed engineering documents
proj io-audit --manifest ./io-manifest.json --dir ./my-project

# Generate offline 3-pane HTML + Markdown + CSV + JSON report
proj report ./my-project --format md,csv,html,json --out-dir ./out-report
proj open ./out-report/report.html

# Crop a drawing region around a matched text or bbox
proj crop ./drawing.pdf --page 1 --match "PT-101" --pad 120 --dpi 200 --out ./crop.png
```

## Commands

| Command | Description |
|---|---|
| `proj help --json` | Compact JSON catalog of all verbs and profiles (`<= 9.5 KB`) |
| `proj help <verb> --schema` | Runnable JSON skeleton (`< 2 KB`) for any verb |
| `proj index <dir>` | Index PDF, Excel, DOCX, DWG (`--with-dwg`), and `.zip` files into SQLite + FTS5 |
| `proj docs` | List indexed documents (`--latest`, `--code`, `--type`, `--dups`) |
| `proj search <query>` | FTS5 search with scope/type/revision filters |
| `proj tag <TAG>` | Trace a tag across drawings, spreadsheets, and documents |
| `proj area <target>` | Trace an area or drawing: tags, cross-doc links, missing doc codes |
| `proj bom parse <file>` | Parse a catalog/BOM (`.xlsm`, `.xlsx`, `.pdf`) |
| `proj bom audit <file>` | Audit BOM items against indexed project documents |
| `proj diff-rev <base> <target>` | Compare two indexed revisions (DBs, dirs, snapshots, or emissions) |
| `proj io-audit --manifest <json>` | Cross-check indexed docs against `io-manifest/v1` |
| `proj report [dir]` | Generate `report.md`, CSVs, offline 3-pane `report.html`, and `report_model.json` |
| `proj open <report.html\|dir>` | Serve `report.html` locally on `127.0.0.1` |
| `proj crop <pdf>` | Render a high-DPI PNG crop around `--match` or `--bbox` |

## AI Agent Integration

`Proj-CLI` ships with a [SKILL.md](SKILL.md) contract designed for AI coding agents (Antigravity, Claude Code, Codex, Cursor). Every verb emits deterministic JSON bounded to `<= 9.5 KB` inline (automatically spilling larger payloads to `spillPath`) so tool calls never overflow agent context windows.

## Development & Packaging

```powershell
# Run unit tests
pip install -e ".[dev]"
pytest -q

# Confidentiality / path-hygiene check
python scripts/scrub-check.py

# Build standalone Windows bundle with embedded Python + PyMuPDF
pwsh scripts/pack-standalone.ps1 -DownloadEmbeddedPython -Version 0.1.0
```

## License

[MIT](LICENSE) — Copyright (c) 2026 START Automação Industrial Ltda.
