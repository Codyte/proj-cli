# Changelog

All notable changes to `proj-cli` are documented in this file.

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
