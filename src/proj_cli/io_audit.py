"""Cross-audit indexed project documents (PDF/Excel/DWG/DOCX) against io-manifest/v1."""

from __future__ import annotations

import json
import os
import re
import sqlite3
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

from .paths import long_path, strip_long_path

SCHEMA_NAME = "io-manifest/v1"
DEFAULT_INLINE_CAP_BYTES = 9500

VALID_DIRECTIONS = {"DI", "DO", "AI", "AO", "MEM"}

_DIR_ALIASES: Dict[str, str] = {
    "DI": "DI",
    "DIGITAL IN": "DI",
    "DIGITAL INPUT": "DI",
    "DIGITAL_IN": "DI",
    "DIGITAL_INPUT": "DI",
    "DISCRETE IN": "DI",
    "DISCRETE INPUT": "DI",
    "ENTRADA DIGITAL": "DI",
    "ED": "DI",
    "DO": "DO",
    "DIGITAL OUT": "DO",
    "DIGITAL OUTPUT": "DO",
    "DIGITAL_OUT": "DO",
    "DIGITAL_OUTPUT": "DO",
    "DISCRETE OUT": "DO",
    "DISCRETE OUTPUT": "DO",
    "SAIDA DIGITAL": "DO",
    "SAÍDA DIGITAL": "DO",
    "SD": "DO",
    "AI": "AI",
    "ANALOG IN": "AI",
    "ANALOG INPUT": "AI",
    "ANALOG_IN": "AI",
    "ANALOG_INPUT": "AI",
    "ANALOGUE IN": "AI",
    "ANALOGUE INPUT": "AI",
    "ENTRADA ANALOGICA": "AI",
    "ENTRADA ANALÓGICA": "AI",
    "EA": "AI",
    "AO": "AO",
    "ANALOG OUT": "AO",
    "ANALOG OUTPUT": "AO",
    "ANALOG_OUT": "AO",
    "ANALOG_OUTPUT": "AO",
    "ANALOGUE OUT": "AO",
    "ANALOGUE OUTPUT": "AO",
    "SAIDA ANALOGICA": "AO",
    "SAÍDA ANALÓGICA": "AO",
    "SA": "AO",
    "MEM": "MEM",
    "MEMORY": "MEM",
    "MEMORIA": "MEM",
    "MEMÓRIA": "MEM",
    "INTERNAL": "MEM",
    "INTERNO": "MEM",
    "M": "MEM",
}

# Unambiguous PLC / IEC 61131-3 / S7 DB / Modbus-style addresses in unstructured text
_UNSTRUCTURED_ADDR_RE = re.compile(
    r"(?<![A-Z0-9_])("
    r"%[IQM][XBWDL]?\d+(?:\.\d+)?"
    r"|DB\d+\.DB[XBWD]\d+(?:\.\d+)?"
    r"|M[BWD]\d+"
    r")(?![A-Z0-9_])",
    re.IGNORECASE,
)

# Case-sensitive direction tokens in unstructured text (avoids PT-BR "do", "ai")
_UNSTRUCTURED_DIR_RE = re.compile(r"(?<![A-Za-z0-9_])(DI|DO|AI|AO|MEM)(?![A-Za-z0-9_])")

_TAG_HEADER_TOKENS = {
    "TAG",
    "TAGNAME",
    "TAG_NAME",
    "TAG NAME",
    "SIGNAL",
    "SIGNAL NAME",
    "SIGNAL_NAME",
    "SINAL",
    "SYMBOL",
    "SYM",
    "POINT",
    "PONTO",
    "INSTRUMENT",
    "INSTRUMENTO",
    "NAME",
    "NOME",
}
_ADDR_HEADER_TOKENS = {
    "ADDRESS",
    "ADDR",
    "PLC_ADDR",
    "PLC ADDR",
    "PLC ADDRESS",
    "PLC_ADDRESS",
    "ENDERECO",
    "ENDEREÇO",
    "IO",
    "I/O",
    "IO_ADDR",
    "I/O ADDR",
    "I/O ADDRESS",
    "CHANNEL",
    "CANAL",
    "REGISTER",
    "REGISTRO",
    "REG",
    "MODBUS",
    "MODBUS_ADDR",
    "MODBUS ADDRESS",
}
_EXPLICIT_DIR_HEADER_TOKENS = {
    "DIR",
    "DIRECTION",
    "DIRECAO",
    "DIREÇÃO",
    "IO_TYPE",
    "I/O TYPE",
    "IO TYPE",
    "SIGNAL_TYPE",
    "SIGNAL TYPE",
    "TIPO_SINAL",
    "TIPO SINAL",
}
_AMBIGUOUS_TYPE_HEADER_TOKENS = {
    "TYPE",
    "TIPO",
    "KIND",
}
_DIR_HEADER_TOKENS = _EXPLICIT_DIR_HEADER_TOKENS | _AMBIGUOUS_TYPE_HEADER_TOKENS
_DATATYPE_HEADER_TOKENS = {
    "DATATYPE",
    "DATA TYPE",
    "DATA_TYPE",
    "TIPO_DADO",
    "TIPO DADO",
    "TIPO DE DADO",
    "TIPO_DE_DADO",
    "PLC_TYPE",
    "PLC TYPE",
}

_PLC_ELEMENTARY_TYPES = {
    "BOOL",
    "BYTE",
    "WORD",
    "DWORD",
    "LWORD",
    "SINT",
    "USINT",
    "INT",
    "UINT",
    "DINT",
    "UDINT",
    "LINT",
    "ULINT",
    "REAL",
    "LREAL",
    "STRING",
    "WSTRING",
    "CHAR",
    "WCHAR",
    "TIME",
    "LTIME",
    "DATE",
    "TOD",
    "LTOD",
    "DT",
    "LDT",
    "S5TIME",
    "TIME_OF_DAY",
    "DATE_AND_TIME",
    "TIMER",
    "COUNTER",
    "POINTER",
    "ANY",
    "VARIANT",
    "STRUCT",
    "ARRAY",
    "HW_IO",
    "HW_ANY",
    "OB_ANY",
    "DB_ANY",
}
_PLC_ARRAY_OR_LEN_RE = re.compile(
    r"^(?:(?:W?STRING|BOOL|BYTE|D?L?WORD|U?[SD]?L?INT|L?REAL)\[\d+\]|ARRAY\[.*\](?:\s+OF\s+.+)?)$",
    re.IGNORECASE,
)
_PLC_UDT_RE = re.compile(
    r"^(?:UDT(?:[_A-Z0-9-]*)?|(?:ST|TYP|TYPE|FB|FC|DB)_[A-Z0-9_]+|[A-Z0-9_]*_UDT)$",
    re.IGNORECASE,
)

_SKIP_TAG_VALUES = {
    "-",
    "--",
    "---",
    "N/A",
    "NA",
    "TBD",
    "SPARE",
    "RESERVA",
    "NONE",
    "TOTAL",
    "SUBTOTAL",
}


def _norm_tag(tag: str) -> str:
    return re.sub(r"\s+", " ", (tag or "").strip()).upper()


def _tag_alias_key(tag: str) -> str:
    return re.sub(r"[^A-Z0-9]+", "", _norm_tag(tag))


def _norm_address(addr: str) -> str:
    s = re.sub(r"\s+", "", (addr or "").strip()).upper()
    return s


def _norm_direction(raw: str) -> str:
    if not raw:
        return ""
    s = re.sub(r"\s+", " ", raw.strip()).upper()
    norm = _DIR_ALIASES.get(s, "")
    return norm if norm in VALID_DIRECTIONS else ""


def _classify_plc_datatype(raw: str) -> str:
    """Return normalized PLC data type (BOOL/INT/DINT/REAL/WORD/UDT/...) or ''."""
    s = re.sub(r"\s+", " ", (raw or "").strip()).upper()
    if not s or s in _SKIP_TAG_VALUES or _norm_direction(s):
        return ""
    if s in _PLC_ELEMENTARY_TYPES or _PLC_ARRAY_OR_LEN_RE.match(s) or _PLC_UDT_RE.match(s) or "UDT" in s:
        return s
    return ""


def _detect_io_table_columns(cells: Sequence[str]) -> Tuple[Dict[str, int], bool]:
    """Detect structured I/O column indices, prioritizing explicit direction headers over Type/Tipo."""
    detected: Dict[str, int] = {}
    ambiguous_type_cols: List[int] = []
    for idx, cell in enumerate(cells):
        clean = re.sub(r"\s+", " ", (cell or "").strip()).upper()
        if not clean:
            continue
        if clean in _TAG_HEADER_TOKENS and "tag" not in detected:
            detected["tag"] = idx
        elif clean in _ADDR_HEADER_TOKENS and "address" not in detected:
            detected["address"] = idx
        elif clean in _EXPLICIT_DIR_HEADER_TOKENS and "direction" not in detected:
            detected["direction"] = idx
        elif clean in _DATATYPE_HEADER_TOKENS and "dataType" not in detected:
            detected["dataType"] = idx
        elif clean in _AMBIGUOUS_TYPE_HEADER_TOKENS:
            ambiguous_type_cols.append(idx)

    dir_is_ambiguous = False
    if ambiguous_type_cols:
        if "direction" not in detected:
            detected["direction"] = ambiguous_type_cols[0]
            dir_is_ambiguous = True
            if "dataType" not in detected and len(ambiguous_type_cols) > 1:
                detected["dataType"] = ambiguous_type_cols[1]
        elif "dataType" not in detected:
            detected["dataType"] = ambiguous_type_cols[0]

    return detected, dir_is_ambiguous


def _classify_header_cell(cell: str) -> Optional[str]:
    clean = re.sub(r"\s+", " ", (cell or "").strip()).upper()
    if not clean:
        return None
    if clean in _TAG_HEADER_TOKENS:
        return "tag"
    if clean in _ADDR_HEADER_TOKENS:
        return "address"
    if clean in _DIR_HEADER_TOKENS:
        return "direction"
    if clean in _DATATYPE_HEADER_TOKENS:
        return "dataType"
    return None


def _is_valid_doc_tag(tag: str) -> bool:
    t = _norm_tag(tag)
    if not t or len(t) < 2 or t in _SKIP_TAG_VALUES:
        return False
    if re.match(r"^\d+(?:[.,]\d+)?$", t):
        return False
    if re.match(r"^-+$", t):
        return False
    if not re.search(r"[A-Z]", t):
        return False
    return True


def load_io_manifest(manifest_path: str) -> Dict[str, Any]:
    """Load and validate an io-manifest/v1 JSON file (raw or CLI envelope)."""
    lp = long_path(manifest_path)
    if not os.path.exists(lp):
        raise FileNotFoundError(f"io-manifest not found: {manifest_path}")

    with open(lp, "r", encoding="utf-8") as f:
        raw = json.load(f)

    if isinstance(raw, dict) and isinstance(raw.get("data"), dict) and raw.get("data", {}).get("schema") == SCHEMA_NAME:
        raw = raw["data"]

    if not isinstance(raw, dict) or raw.get("schema") != SCHEMA_NAME:
        got = raw.get("schema") if isinstance(raw, dict) else type(raw).__name__
        raise ValueError(f"Expected schema '{SCHEMA_NAME}', got '{got}'.")

    signals_in = raw.get("signals")
    if not isinstance(signals_in, list):
        raise ValueError("io-manifest 'signals' must be a list.")

    signals: List[Dict[str, Any]] = []
    for item in signals_in:
        if not isinstance(item, dict):
            continue
        tag = str(item.get("tag") or "").strip()
        if not tag:
            continue
        signals.append(
            {
                "tag": _norm_tag(tag),
                "address": _norm_address(str(item.get("address") or "")),
                "direction": _norm_direction(str(item.get("direction") or "")) or str(item.get("direction") or "").strip().upper(),
                "dataType": str(item.get("dataType") or "").strip().upper(),
                "description": str(item.get("description") or "").strip(),
                "deviceId": str(item.get("deviceId") or "").strip(),
                "panel": str(item.get("panel") or "").strip(),
                "sheet": str(item.get("sheet") or "").strip(),
                "terminal": str(item.get("terminal") or "").strip(),
                "scadaPath": str(item.get("scadaPath") or "").strip(),
            }
        )

    signals.sort(key=lambda s: (s["tag"], s["address"]))
    return {
        "schema": SCHEMA_NAME,
        "source": raw.get("source") if isinstance(raw.get("source"), dict) else {},
        "devices": raw.get("devices") if isinstance(raw.get("devices"), list) else [],
        "signals": signals,
    }


def _collect_doc_signals(
    conn: sqlite3.Connection,
    manifest_tags: Set[str],
    manifest_alias_map: Dict[str, str],
    *,
    scope: Optional[str] = None,
    latest_only: bool = True,
    sources: Optional[Sequence[str]] = None,
    explicit_aliases: Optional[Dict[str, str]] = None,
) -> Tuple[Dict[str, Dict[str, Any]], int, Dict[str, str]]:
    """Extract structured and unstructured signal evidence from indexed SQLite docs.

    Returns: (doc_signals_by_tag, files_scanned, rel_path_to_rev)
    """
    where = ["1=1"]
    params: List[Any] = []
    if latest_only:
        where.append("is_latest = 1")
    if scope:
        where.append("LOWER(rel_path) LIKE ?")
        params.append(f"%{scope.strip().lower()}%")

    file_rows = conn.execute(
        f"SELECT rel_path, ext, sha256, doc_code, rev FROM files WHERE {' AND '.join(where)} ORDER BY rel_path",
        params,
    ).fetchall()

    source_filters = [s.strip().lower() for s in (sources or []) if s and s.strip()]
    if source_filters:
        file_rows = [
            r
            for r in file_rows
            if any(
                sf in r["rel_path"].replace("\\", "/").lower()
                or (r["doc_code"] and sf in str(r["doc_code"]).lower())
                for sf in source_filters
            )
        ]

    sha_to_path: Dict[str, str] = {}
    path_to_rev: Dict[str, str] = {}
    for r in file_rows:
        pnorm = r["rel_path"].replace("\\", "/")
        sha_to_path.setdefault(r["sha256"], pnorm)
        path_to_rev[pnorm] = str(r["rev"] or "")

    alias_lookup: Dict[str, str] = {}
    for k, v in (explicit_aliases or {}).items():
        nk = _norm_tag(k)
        nv = _norm_tag(v)
        if nk and nv:
            alias_lookup[nk] = nv
            alias_lookup[_tag_alias_key(nk)] = nv

    def _resolve_canonical(tag: str) -> str:
        t = _norm_tag(tag)
        if t in alias_lookup:
            return alias_lookup[t]
        ak = _tag_alias_key(t)
        if ak in alias_lookup:
            return alias_lookup[ak]
        if t in manifest_tags:
            return t
        return manifest_alias_map.get(ak, t)

    doc_signals: Dict[str, Dict[str, Any]] = {}

    def _record(
        tag: str,
        *,
        source: str,
        structured: bool,
        address: str = "",
        direction: str = "",
        data_type: str = "",
        dir_note: Optional[Dict[str, str]] = None,
    ) -> None:
        t = _resolve_canonical(tag)
        if not t:
            return
        entry = doc_signals.setdefault(
            t,
            {
                "tag": t,
                "structured": False,
                "addresses": [],
                "directions": [],
                "dataTypes": [],
                "dirNotes": [],
                "sources": [],
                "primarySource": source,
            },
        )
        if structured:
            entry["structured"] = True
        if address and address not in entry["addresses"]:
            entry["addresses"].append(address)
        if direction and direction not in entry["directions"]:
            entry["directions"].append(direction)
        if data_type and data_type not in entry["dataTypes"]:
            entry["dataTypes"].append(data_type)
        if dir_note and dir_note not in entry["dirNotes"]:
            entry["dirNotes"].append(dir_note)
        if source and source not in entry["sources"]:
            entry["sources"].append(source)

    if not sha_to_path:
        return doc_signals, 0, path_to_rev

    shas = sorted(sha_to_path.keys())
    manifest_res = {
        tag: re.compile(rf"(?<![A-Z0-9_]){re.escape(tag)}(?![A-Z0-9_])", re.IGNORECASE)
        for tag in sorted(manifest_tags)
    }

    for i in range(0, len(shas), 400):
        batch = shas[i : i + 400]
        ph = ",".join("?" for _ in batch)

        # 1. Entities already recognized by proj extractors (PDF/SHX/DWG/XLSX/DOCX)
        ent_rows = conn.execute(
            f"SELECT sha256, kind, value, location FROM entities WHERE sha256 IN ({ph}) AND kind = 'inst_tag' ORDER BY value, location",
            batch,
        ).fetchall()
        for e in ent_rows:
            val = _norm_tag(e["value"])
            src = f"{sha_to_path.get(e['sha256'], e['sha256'][:8])}!{e['location']}"
            alias_target = manifest_alias_map.get(_tag_alias_key(val))
            canonical = val if val in manifest_tags else (alias_target or val)
            if canonical in manifest_tags:
                _record(canonical, source=src, structured=False)

        # 2. Chunks (structured xlsx tables + unstructured PDF/DWG/DOCX text/annots)
        chunk_rows = conn.execute(
            f"SELECT sha256, kind, location, row_num, text FROM chunks WHERE sha256 IN ({ph}) ORDER BY sha256, kind, location, row_num, id",
            batch,
        ).fetchall()

        # Group xlsx_row and csv_row by (sha256, sheet) for header-driven table parsing
        xlsx_groups: Dict[Tuple[str, str], List[Tuple[int, str, str]]] = {}
        unstructured_rows: List[sqlite3.Row] = []
        for ch in chunk_rows:
            if ch["kind"] in ("xlsx_row", "csv_row"):
                loc = ch["location"] or ""
                sname = loc.split("!R", 1)[0] if "!R" in loc else ("CSV" if ch["kind"] == "csv_row" else "Sheet")
                xlsx_groups.setdefault((ch["sha256"], sname), []).append(
                    (int(ch["row_num"] or 0), loc, ch["text"] or "")
                )
            else:
                unstructured_rows.append(ch)

        # 2a. Parse structured Excel I/O tables
        for (sha, _sname), rows in xlsx_groups.items():
            rel = sha_to_path.get(sha, sha[:8])
            rows.sort(key=lambda x: x[0])
            col_map: Dict[str, int] = {}
            is_io_table = False
            dir_col_is_ambiguous = False

            for _rnum, loc, txt in rows:
                cells = [c.strip() for c in txt.split(" | ")]
                detected, cand_ambiguous = _detect_io_table_columns(cells)

                if "tag" in detected and ("address" in detected or "direction" in detected):
                    col_map = detected
                    is_io_table = True
                    dir_col_is_ambiguous = cand_ambiguous
                    continue

                src = f"{rel}!{loc}"
                if is_io_table and "tag" in col_map:
                    ti = col_map["tag"]
                    if ti < len(cells):
                        raw_tag = cells[ti].strip()
                        if _is_valid_doc_tag(raw_tag):
                            norm_t = _norm_tag(raw_tag)
                            addr_val = ""
                            dir_val = ""
                            dtype_val = ""
                            dir_note: Optional[Dict[str, str]] = None
                            if "address" in col_map and col_map["address"] < len(cells):
                                cand_addr = cells[col_map["address"]].strip()
                                if cand_addr and cand_addr not in _SKIP_TAG_VALUES:
                                    addr_val = _norm_address(cand_addr)
                            if "dataType" in col_map and col_map["dataType"] < len(cells):
                                cand_dt = cells[col_map["dataType"]].strip()
                                if cand_dt and cand_dt not in _SKIP_TAG_VALUES:
                                    dtype_val = cand_dt.upper()
                            if "direction" in col_map and col_map["direction"] < len(cells):
                                cand_dir = cells[col_map["direction"]].strip()
                                if not cand_dir or cand_dir.upper() in _SKIP_TAG_VALUES:
                                    dir_note = {
                                        "source": src,
                                        "reason": "direction_missing",
                                        "rawValue": cand_dir,
                                        "dataType": dtype_val,
                                    }
                                else:
                                    norm_d = _norm_direction(cand_dir)
                                    if norm_d:
                                        dir_val = norm_d
                                    else:
                                        inferred_dt = _classify_plc_datatype(cand_dir)
                                        if inferred_dt:
                                            if not dtype_val:
                                                dtype_val = inferred_dt
                                            note_reason = (
                                                "plc_datatype_in_type_column"
                                                if dir_col_is_ambiguous
                                                else "plc_datatype_in_direction_column"
                                            )
                                        else:
                                            note_reason = "unrecognized_direction"
                                        dir_note = {
                                            "source": src,
                                            "reason": note_reason,
                                            "rawValue": cand_dir,
                                            "dataType": dtype_val,
                                        }
                            else:
                                dir_note = {
                                    "source": src,
                                    "reason": "direction_column_missing",
                                    "rawValue": "",
                                    "dataType": dtype_val,
                                }
                            _record(
                                norm_t,
                                source=src,
                                structured=True,
                                address=addr_val,
                                direction=dir_val,
                                data_type=dtype_val,
                                dir_note=dir_note,
                            )
                            continue

                # Non-IO-table Excel row: still scan for exact manifest tag mentions
                upper_txt = txt.upper()
                matched_tags = [t for t, rx in manifest_res.items() if t in upper_txt and rx.search(txt)]
                if matched_tags:
                    found_addrs = [_norm_address(m.group(1)) for m in _UNSTRUCTURED_ADDR_RE.finditer(txt)]
                    found_dirs = [_norm_direction(m.group(1)) for m in _UNSTRUCTURED_DIR_RE.finditer(txt)]
                    for t in matched_tags:
                        _record(
                            t,
                            source=src,
                            structured=False,
                            address=found_addrs[0] if len(matched_tags) == 1 and found_addrs else "",
                            direction=found_dirs[0] if len(matched_tags) == 1 and found_dirs else "",
                        )

        # 2b. Scan unstructured PDF/DWG/DOCX chunks line by line
        for ch in unstructured_rows:
            rel = sha_to_path.get(ch["sha256"], ch["sha256"][:8])
            src = f"{rel}!{ch['location']}"
            txt = ch["text"] or ""
            for line in txt.splitlines():
                ls = line.strip()
                if not ls:
                    continue
                upper_line = ls.upper()
                matched_tags = [t for t, rx in manifest_res.items() if t in upper_line and rx.search(ls)]
                found_addrs = [_norm_address(m.group(1)) for m in _UNSTRUCTURED_ADDR_RE.finditer(ls)]
                found_dirs = [_norm_direction(m.group(1)) for m in _UNSTRUCTURED_DIR_RE.finditer(ls)]

                if matched_tags:
                    single = len(matched_tags) == 1
                    for t in matched_tags:
                        _record(
                            t,
                            source=src,
                            structured=False,
                            address=found_addrs[0] if single and found_addrs else "",
                            direction=found_dirs[0] if single and found_dirs else "",
                        )
                elif found_addrs:
                    # Line has an explicit PLC address (e.g., "PUMP_99_CMD %QX9.0 DO") not in manifest
                    tokens = re.findall(r"\b[A-Z][A-Z0-9_]{2,31}\b", ls.upper())
                    cand_tags = [
                        tok
                        for tok in tokens
                        if tok not in VALID_DIRECTIONS
                        and tok not in _SKIP_TAG_VALUES
                        and not _UNSTRUCTURED_ADDR_RE.fullmatch(tok)
                        and ("_" in tok or re.search(r"\d", tok))
                        and not re.match(r"^(?:BOOL|INT|DINT|REAL|WORD|DWORD|BYTE|STRING|REV\d+)$", tok)
                    ]
                    if len(cand_tags) == 1:
                        _record(
                            cand_tags[0],
                            source=src,
                            structured=True,
                            address=found_addrs[0],
                            direction=found_dirs[0] if found_dirs else "",
                        )

    return doc_signals, len(file_rows), path_to_rev


def _split_source_parts(source: str, path_to_rev: Dict[str, str]) -> Tuple[str, str, str]:
    if not source:
        return "", "", ""
    if "!" in source:
        sf, loc = source.split("!", 1)
    else:
        sf, loc = source, ""
    return sf, loc, path_to_rev.get(sf, "")


def _extract_row_line(source_location: str) -> Optional[int]:
    if not source_location:
        return None
    m = re.search(r"R(\d+)$", source_location)
    return int(m.group(1)) if m else None


def audit_io_manifest(
    conn: sqlite3.Connection,
    manifest_path: str,
    *,
    scope: Optional[str] = None,
    latest_only: bool = True,
    classes: Optional[Sequence[str]] = None,
    include_mem: bool = False,
    sources: Optional[Sequence[str]] = None,
    aliases: Optional[Dict[str, str]] = None,
) -> Dict[str, Any]:
    """Cross-check indexed project docs against io-manifest/v1 and return deterministic audit JSON."""
    manifest = load_io_manifest(manifest_path)
    all_signals = manifest["signals"]

    allowed_classes: Optional[Set[str]] = None
    if classes is not None:
        allowed_classes = {c.strip().upper() for c in classes if c and c.strip()}
    elif not include_mem:
        allowed_classes = {"DI", "DO", "AI", "AO"}

    excluded_by_class: Dict[str, int] = {}
    signals: List[Dict[str, Any]] = []
    for s in all_signals:
        d = (s.get("direction") or "").upper()
        if allowed_classes is not None and d and d not in allowed_classes:
            excluded_by_class[d] = excluded_by_class.get(d, 0) + 1
            continue
        signals.append(s)

    manifest_by_tag: Dict[str, Dict[str, Any]] = {}
    manifest_alias_map: Dict[str, str] = {}
    for s in signals:
        manifest_by_tag[s["tag"]] = s
        akey = _tag_alias_key(s["tag"])
        if akey and akey not in manifest_alias_map:
            manifest_alias_map[akey] = s["tag"]

    doc_signals, files_scanned, path_to_rev = _collect_doc_signals(
        conn,
        set(manifest_by_tag.keys()),
        manifest_alias_map,
        scope=scope,
        latest_only=latest_only,
        sources=sources,
        explicit_aliases=aliases,
    )

    conflicts: List[Dict[str, Any]] = []
    missing_evidence: List[Dict[str, Any]] = []
    direction_missing_or_ambiguous: List[Dict[str, Any]] = []
    matched_count = 0
    addr_eval_count = 0
    addr_validated_count = 0
    dir_eval_count = 0
    dir_validated_count = 0
    class_totals: Dict[str, int] = {}
    class_matched: Dict[str, int] = {}

    # 1. Check every filtered manifest signal against docs
    for tag in sorted(manifest_by_tag.keys()):
        ms = manifest_by_tag[tag]
        cls = ms["direction"] or "UNKNOWN"
        class_totals[cls] = class_totals.get(cls, 0) + 1
        if ms["address"]:
            addr_eval_count += 1
        if ms["direction"]:
            dir_eval_count += 1

        ds = doc_signals.get(tag)
        if ds is None:
            missing_evidence.append(
                {
                    "code": "MISSING_IN_DOCS",
                    "severity": "error",
                    "tag": tag,
                    "direction": cls,
                    "expected": f"{ms['address']} ({ms['direction']})".strip(),
                    "actual": "",
                    "source": "",
                    "sourceFile": "",
                    "sourceLocation": "",
                    "rev": "",
                    "message": f"Signal '{tag}' from manifest not found in indexed docs.",
                }
            )
            continue

        matched_count += 1
        class_matched[cls] = class_matched.get(cls, 0) + 1
        src = ds["primarySource"]
        sfile, sloc, srev = _split_source_parts(src, path_to_rev)

        if ms["address"] and ds["addresses"]:
            doc_addrs = sorted(ds["addresses"])
            mismatched_addrs = [a for a in doc_addrs if a != ms["address"]]
            if mismatched_addrs:
                actual_addr = mismatched_addrs[0]
                conflicts.append(
                    {
                        "code": "ADDRESS_MISMATCH",
                        "severity": "error",
                        "tag": tag,
                        "direction": cls,
                        "expected": ms["address"],
                        "actual": actual_addr,
                        "source": src,
                        "sourceFile": sfile,
                        "sourceLocation": sloc,
                        "rev": srev,
                        "message": f"Address mismatch for '{tag}': manifest '{ms['address']}' vs docs '{actual_addr}'.",
                    }
                )
            else:
                addr_validated_count += 1

        if ms["direction"]:
            if ds["directions"]:
                doc_dirs = sorted(ds["directions"])
                mismatched_dirs = [d for d in doc_dirs if d != ms["direction"]]
                if mismatched_dirs:
                    actual_dir = mismatched_dirs[0]
                    conflicts.append(
                        {
                            "code": "DIRECTION_MISMATCH",
                            "severity": "error",
                            "tag": tag,
                            "direction": cls,
                            "expected": ms["direction"],
                            "actual": actual_dir,
                            "source": src,
                            "sourceFile": sfile,
                            "sourceLocation": sloc,
                            "rev": srev,
                            "message": f"Direction mismatch for '{tag}': manifest '{ms['direction']}' vs docs '{actual_dir}'.",
                        }
                    )
                else:
                    dir_validated_count += 1
            else:
                notes = ds.get("dirNotes") or []
                if notes:
                    for note in notes:
                        nsrc = note.get("source") or src
                        nfile, nloc, nrev = _split_source_parts(nsrc, path_to_rev)
                        nline = _extract_row_line(nloc)
                        nraw = note.get("rawValue") or ""
                        ndt = note.get("dataType") or (ds["dataTypes"][0] if ds.get("dataTypes") else "")
                        nreason = note.get("reason") or "direction_missing"
                        direction_missing_or_ambiguous.append(
                            {
                                "code": "DIRECTION_MISSING_OR_AMBIGUOUS",
                                "severity": "info",
                                "tag": tag,
                                "expectedDirection": ms["direction"],
                                "actual": nraw,
                                "dataType": ndt,
                                "reason": nreason,
                                "source": nsrc,
                                "sourceFile": nfile,
                                "sourceLocation": nloc,
                                "line": nline,
                                "rev": nrev,
                                "message": (
                                    f"Direction missing or ambiguous for '{tag}' at {nsrc} "
                                    f"(reason={nreason}, raw={nraw!r}, dataType={ndt or 'none'})."
                                ),
                            }
                        )
                else:
                    direction_missing_or_ambiguous.append(
                        {
                            "code": "DIRECTION_MISSING_OR_AMBIGUOUS",
                            "severity": "info",
                            "tag": tag,
                            "expectedDirection": ms["direction"],
                            "actual": "",
                            "dataType": ds["dataTypes"][0] if ds.get("dataTypes") else "",
                            "reason": "direction_missing",
                            "source": src,
                            "sourceFile": sfile,
                            "sourceLocation": sloc,
                            "line": _extract_row_line(sloc),
                            "rev": srev,
                            "message": f"Direction missing for '{tag}' at {src}; not counted as conflict or validated.",
                        }
                    )

    # 2. Check structured doc signals absent from manifest (MISSING_IN_PLC)
    for tag in sorted(doc_signals.keys()):
        if tag in manifest_by_tag:
            continue
        ds = doc_signals[tag]
        if not ds["structured"]:
            continue
        actual_addr = ds["addresses"][0] if ds["addresses"] else ""
        actual_dir = ds["directions"][0] if ds["directions"] else ""
        if allowed_classes is not None and actual_dir and actual_dir not in allowed_classes:
            continue
        actual_desc = f"{actual_addr} ({actual_dir})".strip() if (actual_addr or actual_dir) else tag
        sfile, sloc, srev = _split_source_parts(ds["primarySource"], path_to_rev)
        missing_evidence.append(
            {
                "code": "MISSING_IN_PLC",
                "severity": "error",
                "tag": tag,
                "direction": actual_dir,
                "expected": "",
                "actual": actual_desc,
                "source": ds["primarySource"],
                "sourceFile": sfile,
                "sourceLocation": sloc,
                "rev": srev,
                "message": f"Signal '{tag}' found in docs ({ds['primarySource']}) is missing from manifest.",
            }
        )

    conflicts.sort(key=lambda it: (it["code"], it["tag"], it.get("source", ""), it.get("actual", "")))
    missing_evidence.sort(key=lambda it: (it["code"], it["tag"], it.get("source", ""), it.get("actual", "")))
    direction_missing_or_ambiguous.sort(
        key=lambda it: (it["tag"], it.get("source", ""), it.get("reason", ""), it.get("actual", ""))
    )
    issues = sorted(
        conflicts + missing_evidence,
        key=lambda it: (it["code"], it["tag"], it.get("source", ""), it.get("actual", "")),
    )

    counts_by_code: Dict[str, int] = {}
    for it in issues:
        counts_by_code[it["code"]] = counts_by_code.get(it["code"], 0) + 1

    cov_by_class: Dict[str, Dict[str, Any]] = {}
    for cls in sorted(class_totals.keys()):
        tot = class_totals[cls]
        mat = class_matched.get(cls, 0)
        cov_by_class[cls] = {
            "manifest": tot,
            "matched": mat,
            "coveragePct": round((mat * 100.0 / tot), 1) if tot > 0 else 100.0,
        }
    total_eval = len(manifest_by_tag)
    overall_pct = round((matched_count * 100.0 / total_eval), 1) if total_eval > 0 else 100.0
    addr_pct = round((addr_validated_count * 100.0 / addr_eval_count), 1) if addr_eval_count > 0 else 100.0
    dir_pct = round((dir_validated_count * 100.0 / dir_eval_count), 1) if dir_eval_count > 0 else 100.0

    return {
        "schema": SCHEMA_NAME,
        "manifest": strip_long_path(os.path.abspath(manifest_path)),
        "source": manifest.get("source", {}),
        "scope": scope or "",
        "classes": sorted(allowed_classes) if allowed_classes is not None else ["ALL"],
        "passed": len(issues) == 0,
        "coverage": {
            "overallPct": overall_pct,
            "matched": matched_count,
            "evaluatedSignals": total_eval,
            "tagMatched": {
                "count": matched_count,
                "evaluated": total_eval,
                "pct": overall_pct,
            },
            "addressValidated": {
                "count": addr_validated_count,
                "evaluated": addr_eval_count,
                "pct": addr_pct,
            },
            "directionValidated": {
                "count": dir_validated_count,
                "evaluated": dir_eval_count,
                "pct": dir_pct,
            },
            "byClass": cov_by_class,
        },
        "summary": {
            "manifestSignalsTotal": len(all_signals),
            "manifestSignals": total_eval,
            "excludedByClass": dict(sorted(excluded_by_class.items())),
            "docSignalsStructured": sum(1 for d in doc_signals.values() if d["structured"]),
            "filesScanned": files_scanned,
            "matched": matched_count,
            "conflictCount": len(conflicts),
            "missingEvidenceCount": len(missing_evidence),
            "directionMissingOrAmbiguousCount": len(direction_missing_or_ambiguous),
            "issueCount": len(issues),
            "byCode": dict(sorted(counts_by_code.items())),
        },
        "conflicts": conflicts,
        "missingEvidence": missing_evidence,
        "directionMissingOrAmbiguous": direction_missing_or_ambiguous,
        "issues": issues,
    }


def cap_io_audit_payload_for_inline(
    verb: str,
    data: Dict[str, Any],
    *,
    max_bytes: int = DEFAULT_INLINE_CAP_BYTES,
    project_dir: Optional[str] = None,
) -> Dict[str, Any]:
    """Ensure the serialized CLI envelope fits strictly within max_bytes; spill full JSON when oversized."""
    full_payload = {"ok": True, "verb": verb, "data": data}
    raw_bytes = json.dumps(full_payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    if len(raw_bytes) <= max_bytes:
        return full_payload

    spill_dir = (
        os.path.join(os.path.abspath(project_dir), ".proj-cache", "spill")
        if project_dir
        else os.path.join(os.getcwd(), ".proj-cache", "spill")
    )
    os.makedirs(long_path(spill_dir), exist_ok=True)
    spill_file = os.path.join(spill_dir, f"{verb.replace(' ', '_')}_{os.getpid()}.json")
    with open(long_path(spill_file), "w", encoding="utf-8") as f:
        json.dump(full_payload, f, ensure_ascii=False, indent=2)

    all_issues: Sequence[Dict[str, Any]] = data.get("issues") or []
    all_conflicts: Sequence[Dict[str, Any]] = data.get("conflicts") or []
    all_missing: Sequence[Dict[str, Any]] = data.get("missingEvidence") or []
    all_dir_amb: Sequence[Dict[str, Any]] = data.get("directionMissingOrAmbiguous") or []

    def _build_trimmed(n: int) -> Dict[str, Any]:
        trimmed = dict(data)
        trimmed["truncated"] = True
        trimmed["totalBytes"] = len(raw_bytes)
        trimmed["limitBytes"] = max_bytes
        trimmed["shownIssues"] = min(len(all_issues), n)
        trimmed["spillPath"] = strip_long_path(spill_file)
        trimmed["issues"] = list(all_issues[:n])
        # Keep proportional preview of conflicts first, then missingEvidence
        c_keep = min(len(all_conflicts), n)
        m_keep = max(0, n - c_keep)
        trimmed["conflicts"] = list(all_conflicts[:c_keep])
        trimmed["missingEvidence"] = list(all_missing[:m_keep])
        trimmed["directionMissingOrAmbiguous"] = list(all_dir_amb[:n])
        return {"ok": True, "verb": verb, "data": trimmed}

    lo, hi = 0, max(len(all_issues), len(all_dir_amb))
    best = _build_trimmed(0)
    while lo <= hi:
        mid = (lo + hi) // 2
        cand = _build_trimmed(mid)
        size = len(json.dumps(cand, ensure_ascii=False, separators=(",", ":")).encode("utf-8"))
        if size <= max_bytes:
            best = cand
            lo = mid + 1
        else:
            hi = mid - 1
    return best
