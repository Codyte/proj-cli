# Changelog

All notable changes to `proj-cli` are documented in this file.

## [0.4.3] - 2026-12-25

### Fixed
- Licensee 0.4.2 bugs A1-A4: `cad` scratch dir now derived from the detected project root, FTS queries tolerate trailing punctuation, spill cap is CRLF-safe, and `--max-crops` is enforced strictly (`tests/test_licensee_042.py`).
- MTEXT extraction cleans paragraph breaks and formatting codes.
- Failed (error) extractions are retried on re-index.
- FTS5 stale postings are removed when a file is re-indexed or deleted.
- 0-byte DXF files are rejected instead of being indexed as empty drawings.
- Tests: stale `--max-crops` budget in the hookup audit test and OEM-codepage decode in the `proj.cmd` mklink step.

## [0.4.2] - 2026-12-24

### Added
- JSON `--version` / `version` output, new `proj status` verb, and JSON error envelopes for invalid arguments (`tests/test_cli_json_contract.py`).

## [0.4.1] - 2026-12-23

### Added
- Actionable `next` hints in `proj index` and `proj diag` when local OCR is unavailable (Tesseract / `pytesseract`) or `.xlsb` binary workbooks are skipped.
- `-SmokeTest` flag in `scripts/pack-standalone.ps1` verifying `--version` and `io-manifest` inside the packed standalone zip, plus folder `__navi__.md` navigation maps.

## [0.4.0] - 2026-12-23

### Added
- New `proj io-manifest <source> [--out <path>] [--apply] [--sheet <name>] [--project <name>]` verb extracting deterministic `io-manifest/v1` JSON directly from client I/O lists (`.xlsx`/`.xlsm`), technical spec `.pdf` files, `.csv`, directories, or existing `proj` SQLite index DBs.
- Bilingual (PT + EN) header auto-detection (`Tag`/`Sinal`/`Instrumento`, `Address`/`Endereço`/`Canal`/`Cartão`, `Direction`/`I/O`/`E/S`/`Tipo I/O`, `DataType`/`Tipo Dado`, `Description`/`Descrição`/`Serviço`/`Função`, plus optional `Panel`, `Rack`, `Slot`, `Unit`, `Range`, `Terminal`, `SourcePage`/`Sheet`).
- Safe dry-run by default when `--out` is passed without `--apply`, atomic writes with `--apply`, and strict `<= 9,000 B` inline stdout budgeting with safe signal truncation.

## [0.3.0] - 2026-12-22

### Added
- Declarative `--hookup-spec <path.json>` support (and `profile["hookup"]`) for hook-up, tubing, and supplier-quote audits with a synthetic example spec at `src/proj_cli/profiles/hookup-example.json`.
- Modular hook-up engine split across `hookup_spec.py`, `hookup_extract.py`, and `hookup_audit.py` with backward-compatible re-exports in `hookup.py`.
- Profile-driven keyplan hotspot linking (`profile["keyplan"]`) and `catalogExcludePatterns` in project profiles.
- Ring-0 `proj diag --brief` diagnostic verb, slim `SKILL.md` (`<= 3 KB`), and GitHub Actions CI workflow.
- Optional Authenticode signing hook (`START_SIGN_*`) in `scripts/pack-standalone.ps1` (skips cleanly when unconfigured; fails closed on invalid signatures; never signs embedded Python or third-party binaries).

### Changed
- Generalized BOM, quantities, revision diff, and HTML report views (`bomCatalog` / `bomCatalogView`) to remove hardcoded document/project identifiers.
- Updated `README.md` with the Offline 2D Explorer (`proj report --with-crops`) workflow and synthetic end-to-end example.
- Expanded `scripts/scrub-check.py` guards against project-specific rules and identifiers.

## [0.2.0] - 2026-12-20

### Added
- UTF-8 stdio handling, `.md`/`.txt`/`.csv`/`.rar` (`7z -sccUTF-8`) indexing, `io-audit` signal classes and coverage reporting, and generic latest-revision detection.

### Fixed
- Preserved `proj.cmd` exit codes and separated PLC `dataType` from `io-audit` direction.

## [0.1.0] - 2026-12-20

### Added
- Initial standalone MIT release: PDF (including AutoCAD SHX annotations and OCR fallback), Excel `.xlsx`/`.xlsm`, DOCX, DWG (via `cad` CLI), and `.zip` transmittal indexing on SQLite + FTS5 with strict `<= 9.5 KB` JSON output.
