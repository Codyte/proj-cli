---
name: proj
description: Index, search, trace tags, crop drawings, and audit engineering BOMs across PDFs (including AutoCAD SHX annotations and OCR fallback), Excel (.xlsx/.xlsm), DOCX, DWG (via `cad` CLI), and `.zip` transmittals using local SQLite + FTS5 with strict `<= 9.5 KB` JSON output.
---

# `proj` — Engineering Project Indexer & Auditor

Offline-first CLI (`proj` / `python -m proj_cli`) for PDFs, `.xlsx`/`.xlsm`, DOCX, `.md`/`.txt`/`.csv`, DWG (via `cad`), and `.zip`/`.rar` transmittals.

## Boot & AI Contract
- `proj diag --brief` — Ring-0 boot check (`<= 1 KB`).
- `proj help --json` — verb catalog (`<= 9.5 KB`); `proj help <verb> --schema` — runnable skeleton (`< 2 KB`).
- All verbs enforce `<= 9.5 KB` inline JSON and spill oversized payloads to `.proj-cache/spill/` (`spillPath`).

## Invariants
- Windows `\\?\` long-path safe; `sha256` dedup; `is_latest=1` by doc code/rev/emission/obsolete rules.
- Zero-extract `.zip`/`.rar` (`7z -sccUTF-8`) via `archive.zip!/inner` with zip-slip/zip-bomb guards.
- Extracts PDF text + AutoCAD SHX `pdf_annot` (`bbox`), optional OCR fallback, and DWG via `cad convert`.
- Profiles: `generic`, `isa-5.1`, `iec-61355`, or `--profile <path.json>`.

## Commands
- `proj diag [--brief] [--out PATH]`
- `proj help [--json | <verb> --schema]`
- `proj index <dir> [--profile auto|NAME|PATH] [--with-dwg] [--no-ocr] [--workers N] [--force] [--db PATH] [--out PATH]`
- `proj docs [--dir DIR] [--latest] [--code PAT] [--type EXT] [--dups] [--limit N] [--out PATH]`
- `proj search <query> [--dir DIR] [--latest|--all-revs] [--type EXT] [--scope SUB] [--limit N] [--out PATH]`
- `proj tag <TAG> [--dir DIR] [--latest|--all-revs] [--limit N] [--out PATH]`
- `proj area <target> [--dir DIR] [--latest|--all-revs] [--limit N] [--out PATH]`
- `proj bom <parse|audit> <file> [--filter TEXT | --dir DIR --scope SUB --all-revs] [--out PATH]`
- `proj diff-rev <base> <target> [--dir DIR] [--scope SUB] [--only drawings,tags,bom] [--out PATH]`
- `proj io-manifest <source> [--out PATH] [--apply] [--sheet NAME] [--project NAME]`
- `proj io-audit --manifest <file> [--dir DIR] [--scope SUB] [--classes DI,DO,AI,AO] [--include-mem] [--sources LIST] [--aliases JSON] [--all-revs] [--strict] [--out FILE]`
- `proj report [dir] [--scope SUB] [--memorial PATH] [--hookup-spec PATH] [--profile ...] [--format md,csv,html,json] [--out-dir DIR] [--with-crops] [--max-crops N]`
- `proj open <report.html|dir> [--port 0] [--no-browser]`
- `proj crop <pdf> --page N (--match TEXT | --bbox x0,y0,x1,y1) [--pad 120] [--dpi 200] [--out PATH]`

Full flags & examples: [references/commands-and-examples.md](references/commands-and-examples.md).
