"""Extract deterministic io-manifest/v1 JSON from client specs (.xlsx/.xlsm, .pdf, .csv, dir, or proj SQLite DB)."""

from __future__ import annotations

import csv
import io
import json
import os
import re
import sqlite3
import tempfile
import unicodedata
from typing import Any, Dict, List, Optional, Sequence, Tuple

import pymupdf

from . import __version__
from .extractors import _decode_text_bytes, read_xlsx_sheets
from .paths import long_path, output_limit_bytes, strip_long_path

SCHEMA_NAME = "io-manifest/v1"
MAX_INLINE_BYTES = 9000

_SKIP_DIR_NAMES = {
    ".git",
    ".hg",
    ".svn",
    ".vs",
    ".vscode",
    ".proj-cache",
    ".proj-reports",
    ".handoff",
    "__pycache__",
    "node_modules",
    "dist",
    "build",
}

_SUPPORTED_SPEC_EXTS = {".xlsx", ".xlsm", ".pdf", ".csv"}

_SKIP_TAG_VALUES = {
    "",
    "-",
    "--",
    "---",
    "N/A",
    "NA",
    "TBD",
    "SPARE",
    "RESERVA",
    "RESERVADO",
    "NONE",
    "TOTAL",
    "SUBTOTAL",
    "BLANK",
    "VAZIO",
}

_HEADER_NOISE_TAGS = {
    "TAG",
    "TAGNAME",
    "TAG NAME",
    "SIGNAL",
    "SINAL",
    "IDENTIFICADOR",
    "ID",
    "INSTRUMENTO",
    "INSTRUMENT",
    "PONTO",
    "POINT",
    "ADDRESS",
    "ENDERECO",
    "DIRECTION",
    "DIRECAO",
    "DESCRIPTION",
    "DESCRICAO",
}

# Bilingual (PT + EN) header dictionaries — matched after accent-stripping, uppercasing, and separator normalization
_PRIMARY_TAG_HEADERS = {
    "TAG",
    "TAGNAME",
    "TAG NAME",
    "SINAL",
    "SIGNAL",
    "SIGNAL NAME",
    "IDENTIFICADOR",
    "INSTRUMENTO",
    "INSTRUMENT",
    "TAG INSTRUMENTO",
    "TAG DO INSTRUMENTO",
    "PONTO",
    "POINT",
    "POINT NAME",
    "PLC TAG",
    "TAG PLC",
    "CLP TAG",
    "TAG CLP",
    "SYMBOL",
    "SIMBOLO",
}

_SECONDARY_TAG_HEADERS = {
    "ID",
    "NAME",
    "NOME",
    "VARIAVEL",
    "VARIABLE",
}

_PRIMARY_ADDR_HEADERS = {
    "ADDRESS",
    "ENDERECO",
    "ADDR",
    "PLC ADDRESS",
    "PLC ADDR",
    "ENDERECO PLC",
    "ENDERECO CLP",
    "CLP ADDRESS",
    "CLP ADDR",
    "IO ADDRESS",
    "I/O ADDRESS",
    "IO ADDR",
    "I/O ADDR",
    "HW ADDRESS",
    "HARDWARE ADDRESS",
    "ENDERECO IO",
    "ENDERECO I/O",
    "ENDERECO DE IO",
    "ENDERECO DE I/O",
    "ENDERECO FISICO",
    "REGISTRO",
    "REGISTER",
    "MODBUS",
    "MODBUS ADDRESS",
    "MODBUS ADDR",
}

_SECONDARY_ADDR_HEADERS = {
    "CANAL",
    "CHANNEL",
    "CH",
    "CARTAO",
    "CARD",
    "SLOT",
    "MODULO",
    "MODULE",
}

_DIRECTION_HEADERS = {
    "DIRECTION",
    "DIR",
    "DIRECAO",
    "I/O",
    "IO",
    "E/S",
    "ES",
    "TIPO I/O",
    "TIPO IO",
    "TIPO E/S",
    "TIPO ES",
    "TIPO DE I/O",
    "TIPO DE IO",
    "TIPO DE E/S",
    "IO TYPE",
    "I/O TYPE",
    "SIGNAL TYPE",
    "TIPO SINAL",
    "TIPO DE SINAL",
    "POINT TYPE",
    "TIPO PONTO",
    "TIPO DE PONTO",
    "CLASSE",
    "CLASS",
    "NATUREZA",
}

_DATATYPE_HEADERS = {
    "DATATYPE",
    "DATA TYPE",
    "TIPO DADO",
    "TIPO DE DADO",
    "TIPO DADOS",
    "TIPO DE DADOS",
    "FORMATO",
    "FORMAT",
    "PLC TYPE",
    "IEC TYPE",
}

_AMBIGUOUS_TYPE_HEADERS = {
    "TYPE",
    "TIPO",
    "KIND",
}

_DESCRIPTION_HEADERS = {
    "DESCRIPTION",
    "DESCRICAO",
    "DESC",
    "SERVICO",
    "SERVICE",
    "FUNCAO",
    "FUNCTION",
    "COMMENT",
    "COMENTARIO",
    "COMENTARIOS",
    "OBSERVACAO",
    "OBSERVACOES",
    "OBS",
    "NOTES",
    "NOTA",
    "NOTAS",
    "TEXTO",
    "TEXT",
    "DETALHE",
    "DETAIL",
}

_PANEL_HEADERS = {
    "PANEL",
    "PAINEL",
    "QUADRO",
    "CABINET",
    "ENCLOSURE",
    "MCC",
    "CCM",
    "ESTACAO",
    "STATION",
}

_RACK_HEADERS = {
    "RACK",
    "BASTIDOR",
    "CHASSI",
    "CHASSIS",
    "REMOTA",
    "REMOTE",
    "REMOTA IO",
    "REMOTE IO",
}

_SLOT_HEADERS = {
    "SLOT",
    "CARTAO",
    "CARD",
    "MODULO",
    "MODULE",
    "POSICAO",
}

_CHANNEL_META_HEADERS = {
    "CANAL",
    "CHANNEL",
    "CH",
}

_UNIT_HEADERS = {
    "UNIT",
    "UNITS",
    "UNIDADE",
    "UNIDADES",
    "UNID",
    "UN",
    "ENG UNIT",
    "ENG UNITS",
    "EU",
    "EGU",
}

_RANGE_HEADERS = {
    "RANGE",
    "FAIXA",
    "ESCALA",
    "SCALE",
    "SPAN",
    "FAIXA DE MEDICAO",
    "CALIBRACAO",
}

_TERMINAL_HEADERS = {
    "TERMINAL",
    "BORNE",
    "BORNES",
    "BORNEIRA",
    "TB",
    "REGUA",
}

_DEVICE_HEADERS = {
    "DEVICE",
    "DEVICEID",
    "DEVICE ID",
    "PLC",
    "CLP",
    "CPU",
    "CONTROLLER",
    "CONTROLADOR",
    "EQUIPAMENTO",
}

_DIR_MAP: Dict[str, str] = {
    # DI
    "DI": "DI",
    "ED": "DI",
    "DIN": "DI",
    "DIGITAL IN": "DI",
    "DIGITAL INPUT": "DI",
    "DISCRETE IN": "DI",
    "DISCRETE INPUT": "DI",
    "BINARY IN": "DI",
    "BINARY INPUT": "DI",
    "BIN IN": "DI",
    "ENTRADA DIGITAL": "DI",
    "ENTRADA DISCRETA": "DI",
    # DO
    "DO": "DO",
    "SD": "DO",
    "DOUT": "DO",
    "DIGITAL OUT": "DO",
    "DIGITAL OUTPUT": "DO",
    "DISCRETE OUT": "DO",
    "DISCRETE OUTPUT": "DO",
    "BINARY OUT": "DO",
    "BINARY OUTPUT": "DO",
    "BIN OUT": "DO",
    "SAIDA DIGITAL": "DO",
    "SAIDA DISCRETA": "DO",
    # AI
    "AI": "AI",
    "EA": "AI",
    "AIN": "AI",
    "ANALOG IN": "AI",
    "ANALOG INPUT": "AI",
    "ANALOGUE IN": "AI",
    "ANALOGUE INPUT": "AI",
    "ENTRADA ANALOGICA": "AI",
    "RTD": "AI",
    "TC": "AI",
    "THERMOCOUPLE": "AI",
    "TERMOPAR": "AI",
    # AO
    "AO": "AO",
    "SA": "AO",
    "AOUT": "AO",
    "ANALOG OUT": "AO",
    "ANALOG OUTPUT": "AO",
    "ANALOGUE OUT": "AO",
    "ANALOGUE OUTPUT": "AO",
    "SAIDA ANALOGICA": "AO",
    # IN
    "IN": "IN",
    "INPUT": "IN",
    "ENTRADA": "IN",
    "E": "IN",
    "I": "IN",
    "READ": "IN",
    "R": "IN",
    "LEITURA": "IN",
    # OUT
    "OUT": "OUT",
    "OUTPUT": "OUT",
    "SAIDA": "OUT",
    "S": "OUT",
    "Q": "OUT",
    "O": "OUT",
    "WRITE": "OUT",
    "W": "OUT",
    "ESCRITA": "OUT",
    # INTERNAL
    "INTERNAL": "INTERNAL",
    "INTERNO": "INTERNAL",
    "INTERNA": "INTERNAL",
    "MEM": "INTERNAL",
    "MEMORY": "INTERNAL",
    "MEMORIA": "INTERNAL",
    "M": "INTERNAL",
    "VIRTUAL": "INTERNAL",
    "SOFT": "INTERNAL",
    "SOFTWARE": "INTERNAL",
    "INOUT": "INTERNAL",
    "IN/OUT": "INTERNAL",
    "IN OUT": "INTERNAL",
    "RW": "INTERNAL",
    "BIDIR": "INTERNAL",
    "FLAG": "INTERNAL",
}

_DATATYPE_NORMALIZE: Dict[str, str] = {
    "BOOL": "BOOL",
    "BOOLEAN": "BOOL",
    "BOOLEANO": "BOOL",
    "BIT": "BOOL",
    "DIGITAL": "BOOL",
    "BYTE": "BYTE",
    "SINT": "SINT",
    "USINT": "USINT",
    "INT": "INT",
    "INT16": "INT",
    "INTEGER": "INT",
    "INTEIRO": "INT",
    "SHORT": "INT",
    "UINT": "UINT",
    "UINT16": "UINT",
    "WORD": "WORD",
    "DINT": "DINT",
    "INT32": "DINT",
    "LONG": "DINT",
    "UDINT": "UDINT",
    "UINT32": "UDINT",
    "DWORD": "DWORD",
    "LINT": "LINT",
    "ULINT": "ULINT",
    "LWORD": "LWORD",
    "REAL": "REAL",
    "FLOAT": "REAL",
    "FLOAT32": "REAL",
    "SINGLE": "REAL",
    "LREAL": "LREAL",
    "DOUBLE": "LREAL",
    "FLOAT64": "LREAL",
    "STRING": "STRING",
    "WSTRING": "WSTRING",
    "STR": "STRING",
    "TEXT": "STRING",
    "TEXTO": "STRING",
    "CHAR": "CHAR",
    "WCHAR": "WCHAR",
    "TIME": "TIME",
    "DATE": "DATE",
    "TOD": "TOD",
    "DT": "DT",
}

_PLC_COMPLEX_TYPE_RE = re.compile(
    r"^(?:(?:W?STRING|BOOL|BYTE|D?L?WORD|U?[SD]?L?INT|L?REAL)[\[\(]\d+[\]\)]|"
    r"ARRAY\[.*\](?:\s+OF\s+.+)?|"
    r"UDT(?:[_A-Z0-9-]*)?|"
    r"(?:ST|TYP|TYPE|FB|FC|DB)_[A-Z0-9_]+|"
    r"[A-Z0-9_]*_UDT)$",
    re.IGNORECASE,
)

_IEC_ADDR_RE = re.compile(
    r"^%?(P?)([IQM])([XBWDL]?)(\d+(?:\.\d+)?)$",
    re.IGNORECASE,
)
_S7_DB_ADDR_RE = re.compile(
    r"^%?DB(\d+)\.DB([XBWD])(\d+(?:\.\d+)?)$",
    re.IGNORECASE,
)
_UNSTRUCTURED_ADDR_RE = re.compile(
    r"(?<![A-Z0-9_])("
    r"%[IQM][XBWDL]?\d+(?:\.\d+)?"
    r"|P?[IQ][XBWD]\d+(?:\.\d+)?"
    r"|DB\d+\.DB[XBWD]\d+(?:\.\d+)?"
    r"|M[XBWD]\d+(?:\.\d+)?"
    r")(?![A-Z0-9_])",
    re.IGNORECASE,
)
_UNSTRUCTURED_DIR_RE = re.compile(
    r"(?<![A-Za-z0-9_])(DI|DO|AI|AO|IN|OUT|INTERNAL|MEM)(?![A-Za-z0-9_])"
)
_UNSTRUCTURED_TAG_RE = re.compile(
    r"\b([A-Z][A-Z0-9]{0,5}[-_][A-Z0-9][A-Z0-9_\-\./]{1,28})\b"
)


def _strip_accents(text: str) -> str:
    nfkd = unicodedata.normalize("NFKD", text or "")
    return "".join(ch for ch in nfkd if unicodedata.category(ch) != "Mn")


def _norm_header(cell: str) -> str:
    s = _strip_accents(cell or "").upper().strip()
    # Preserve I/O and E/S before stripping punctuation
    s = re.sub(r"\s+", " ", s)
    s = s.replace("_", " ").replace("-", " ").replace(".", " ").replace(":", " ")
    s = re.sub(r"\((?:[^)]*)\)", " ", s)  # strip unit hints in parens like "Range (bar)"
    s = re.sub(r"\s+", " ", s).strip()
    return s


def _norm_direction(raw: str) -> str:
    if not raw:
        return ""
    s = _strip_accents(raw).upper().strip()
    s = s.replace("_", " ").replace("-", " ")
    s = re.sub(r"\s+", " ", s).strip()
    if s in _DIR_MAP:
        return _DIR_MAP[s]
    # Handle compound values like "AI (4-20mA)", "DI - 24VDC", "DO 24V"
    head = re.split(r"[\s(\-/]+", s, maxsplit=1)[0]
    if head in ("DI", "DO", "AI", "AO", "ED", "SD", "EA", "SA", "MEM", "INTERNAL"):
        return _DIR_MAP.get(head, "")
    if "ENTRADA DIGITAL" in s or "DIGITAL INPUT" in s or "DIGITAL IN" in s:
        return "DI"
    if "SAIDA DIGITAL" in s or "DIGITAL OUTPUT" in s or "DIGITAL OUT" in s:
        return "DO"
    if "ENTRADA ANALOG" in s or "ANALOG INPUT" in s or "ANALOG IN" in s or "ANALOGUE IN" in s:
        return "AI"
    if "SAIDA ANALOG" in s or "ANALOG OUTPUT" in s or "ANALOG OUT" in s or "ANALOGUE OUT" in s:
        return "AO"
    return ""


def _norm_datatype(raw: str) -> str:
    if not raw:
        return ""
    s = _strip_accents(raw).upper().strip()
    s = re.sub(r"\s+", " ", s)
    if s in _SKIP_TAG_VALUES or _norm_direction(s):
        return ""
    if s in _DATATYPE_NORMALIZE:
        return _DATATYPE_NORMALIZE[s]
    if _PLC_COMPLEX_TYPE_RE.match(s):
        return s
    # Strip length qualifier e.g. STRING(32) -> STRING[32] or check base
    base = re.split(r"[\[\(]", s, maxsplit=1)[0].strip()
    if base in _DATATYPE_NORMALIZE:
        return _DATATYPE_NORMALIZE[base]
    return ""


def _infer_direction_from_address(addr: str) -> str:
    if not addr:
        return ""
    a = re.sub(r"\s+", "", addr).upper()
    m = _IEC_ADDR_RE.match(a)
    if m:
        area = m.group(2).upper()
        width = m.group(3).upper()
        num = m.group(4)
        is_bit = width == "X" or (width == "" and "." in num)
        if area == "I":
            return "DI" if is_bit else "AI"
        if area == "Q":
            return "DO" if is_bit else "AO"
        if area == "M":
            return "INTERNAL"
    if _S7_DB_ADDR_RE.match(a):
        return "INTERNAL"
    return ""


def _infer_datatype(direction: str, address: str) -> str:
    d = (direction or "").upper()
    if d in ("DI", "DO"):
        return "BOOL"
    if d in ("AI", "AO"):
        return "REAL"
    if address:
        a = re.sub(r"\s+", "", address).upper()
        m = _IEC_ADDR_RE.match(a)
        if m:
            width = m.group(3).upper()
            num = m.group(4)
            if width == "X" or (width == "" and "." in num):
                return "BOOL"
            if width == "B":
                return "BYTE"
            if width == "W":
                return "INT"
            if width in ("D", "L"):
                return "REAL"
        mdb = _S7_DB_ADDR_RE.match(a)
        if mdb:
            w = mdb.group(2).upper()
            return {"X": "BOOL", "B": "BYTE", "W": "INT", "D": "REAL"}.get(w, "")
    return ""


def _clean_cell(val: Any) -> str:
    s = str(val if val is not None else "").replace("\r", " ").replace("\n", " ").strip()
    return re.sub(r"\s+", " ", s)


def _is_valid_tag(raw: str) -> bool:
    t = _clean_cell(raw)
    if not t or len(t) < 2:
        return False
    tu = _strip_accents(t).upper()
    if tu in _SKIP_TAG_VALUES or tu in _HEADER_NOISE_TAGS:
        return False
    if re.match(r"^\d+(?:[.,]\d+)?$", tu):
        return False
    if re.match(r"^[-_=*#]+$", tu):
        return False
    if not re.search(r"[A-Z]", tu):
        return False
    # Reject full prose sentences mistakenly aligned under tag column
    if len(t.split()) > 4 or len(t) > 64:
        return False
    return True


def _detect_header_map(cells: Sequence[str]) -> Optional[Tuple[Dict[str, int], bool]]:
    """Detect bilingual (PT+EN) I/O table column map from a candidate header row.

    Returns (col_map, dir_col_is_ambiguous) or None if the row is not an I/O header.
    """
    primary_tag: Optional[int] = None
    secondary_tag: Optional[int] = None
    primary_addr: Optional[int] = None
    secondary_addr: Optional[int] = None
    ambiguous_type_cols: List[int] = []
    cols: Dict[str, int] = {}

    for idx, raw in enumerate(cells):
        h = _norm_header(raw)
        if not h:
            continue
        if h in _PRIMARY_TAG_HEADERS:
            if primary_tag is None:
                primary_tag = idx
            continue
        if h in _SECONDARY_TAG_HEADERS:
            if secondary_tag is None:
                secondary_tag = idx
            continue
        if h in _PRIMARY_ADDR_HEADERS:
            if primary_addr is None:
                primary_addr = idx
            continue
        if h in _DIRECTION_HEADERS:
            if "direction" not in cols:
                cols["direction"] = idx
            continue
        if h in _DATATYPE_HEADERS:
            if "dataType" not in cols:
                cols["dataType"] = idx
            continue
        if h in _AMBIGUOUS_TYPE_HEADERS:
            ambiguous_type_cols.append(idx)
            continue
        if h in _DESCRIPTION_HEADERS:
            if "description" not in cols:
                cols["description"] = idx
            continue
        if h in _PANEL_HEADERS:
            if "panel" not in cols:
                cols["panel"] = idx
            continue
        if h in _RACK_HEADERS:
            if "rack" not in cols:
                cols["rack"] = idx
            continue
        if h in _UNIT_HEADERS:
            if "unit" not in cols:
                cols["unit"] = idx
            continue
        if h in _RANGE_HEADERS:
            if "range" not in cols:
                cols["range"] = idx
            continue
        if h in _TERMINAL_HEADERS:
            if "terminal" not in cols:
                cols["terminal"] = idx
            continue
        if h in _DEVICE_HEADERS:
            if "deviceId" not in cols:
                cols["deviceId"] = idx
            continue
        if h in _SLOT_HEADERS:
            if "slot" not in cols:
                cols["slot"] = idx
            if secondary_addr is None:
                secondary_addr = idx
            continue
        if h in _CHANNEL_META_HEADERS:
            if "channel" not in cols:
                cols["channel"] = idx
            if secondary_addr is None:
                secondary_addr = idx
            continue
        if h in _SECONDARY_ADDR_HEADERS:
            if secondary_addr is None:
                secondary_addr = idx
            continue

    tag_idx = primary_tag if primary_tag is not None else secondary_tag
    if tag_idx is None:
        return None
    cols["tag"] = tag_idx

    if primary_addr is not None:
        cols["address"] = primary_addr
    elif secondary_addr is not None:
        hw_meta_count = sum(1 for k in ("rack", "slot", "channel") if k in cols)
        if hw_meta_count <= 1:
            cols["address"] = secondary_addr

    dir_ambiguous = False
    if ambiguous_type_cols:
        if "direction" not in cols:
            cols["direction"] = ambiguous_type_cols[0]
            dir_ambiguous = True
            if "dataType" not in cols and len(ambiguous_type_cols) > 1:
                cols["dataType"] = ambiguous_type_cols[1]
        elif "dataType" not in cols:
            cols["dataType"] = ambiguous_type_cols[0]

    # Require tag + at least one meaningful I/O attribute column to avoid false header matches
    io_signal_cols = {"address", "direction", "dataType", "description", "panel", "rack", "slot", "channel"}
    matched_io = [k for k in io_signal_cols if k in cols]
    if not matched_io:
        return None
    # If only secondary tag ("ID"/"Name") matched, require at least 2 other I/O columns
    if primary_tag is None and len(matched_io) < 2:
        return None
    # Require at least one of address, direction, dataType, or (description + rack/slot/panel)
    if not any(k in cols for k in ("address", "direction", "dataType")) and len(matched_io) < 2:
        return None

    return cols, dir_ambiguous


def _row_to_signal(
    cells: Sequence[str],
    col_map: Dict[str, int],
    dir_ambiguous: bool,
    *,
    source_file: str,
    sheet: Optional[str] = None,
    source_page: Optional[int] = None,
    source_row: Optional[int] = None,
) -> Optional[Dict[str, Any]]:
    def _get(key: str) -> str:
        idx = col_map.get(key)
        if idx is None or idx < 0 or idx >= len(cells):
            return ""
        val = _clean_cell(cells[idx])
        if val.upper() in ("-", "--", "---", "N/A", "NA"):
            return ""
        return val

    raw_tag = _get("tag")
    if not _is_valid_tag(raw_tag):
        return None

    tag = raw_tag.strip()
    address = _get("address")
    rack = _get("rack")
    slot = _get("slot")
    channel = _get("channel")

    # If no explicit address cell, synthesize compact hardware location from rack/slot/channel if available
    if not address and (rack or slot or channel):
        parts = []
        if rack:
            parts.append(f"R{rack}" if not rack.upper().startswith("R") else rack)
        if slot:
            parts.append(f"S{slot}" if not slot.upper().startswith(("S", "C")) else slot)
        if channel:
            parts.append(f"CH{channel}" if not channel.upper().startswith("CH") else channel)
        address = ".".join(parts)

    raw_dir = _get("direction")
    raw_dt = _get("dataType")

    direction = _norm_direction(raw_dir) if raw_dir else ""
    data_type = _norm_datatype(raw_dt) if raw_dt else ""

    # Handle ambiguous "Type"/"Tipo" column containing PLC DataType (e.g. BOOL/INT/REAL)
    if not direction and raw_dir:
        inferred_dt_from_dir = _norm_datatype(raw_dir)
        if inferred_dt_from_dir and not data_type:
            data_type = inferred_dt_from_dir
        elif not dir_ambiguous:
            # Keep clean uppercase token if user wrote something unrecognized in an explicit direction column
            cand = _strip_accents(raw_dir).upper().strip()
            if len(cand) <= 12 and re.match(r"^[A-Z0-9_/]+$", cand):
                direction = cand

    if not direction and address:
        direction = _infer_direction_from_address(address)

    if not data_type:
        data_type = _infer_datatype(direction, address)

    description = _get("description")
    panel = _get("panel")
    unit = _get("unit")
    range_val = _get("range")
    terminal = _get("terminal")
    device_id = _get("deviceId")

    sig: Dict[str, Any] = {
        "tag": tag,
        "address": address,
        "direction": direction,
        "dataType": data_type,
        "description": description,
    }
    if device_id:
        sig["deviceId"] = device_id
    if panel:
        sig["panel"] = panel
    if rack:
        sig["rack"] = rack
    if slot:
        sig["slot"] = slot
    if unit:
        sig["unit"] = unit
    if range_val:
        sig["range"] = range_val
    if terminal:
        sig["terminal"] = terminal
    if sheet:
        sig["sheet"] = sheet
    if source_file:
        sig["sourceFile"] = source_file
    if source_page is not None:
        sig["sourcePage"] = source_page
    if source_row is not None:
        sig["sourceRow"] = source_row
    return sig


def _parse_rows_with_headers(
    rows: Sequence[Tuple[int, Sequence[str]]],
    *,
    source_file: str,
    sheet: Optional[str] = None,
    source_page: Optional[int] = None,
) -> List[Dict[str, Any]]:
    signals: List[Dict[str, Any]] = []
    col_map: Optional[Dict[str, int]] = None
    dir_ambiguous = False

    for rnum, cells in rows:
        cleaned = [_clean_cell(c) for c in cells]
        if not any(cleaned):
            continue
        hdr = _detect_header_map(cleaned)
        if hdr is not None:
            col_map, dir_ambiguous = hdr
            continue
        if col_map is None:
            continue
        sig = _row_to_signal(
            cleaned,
            col_map,
            dir_ambiguous,
            source_file=source_file,
            sheet=sheet,
            source_page=source_page,
            source_row=rnum if source_page is None else None,
        )
        if sig is not None:
            signals.append(sig)
    return signals


def _extract_from_xlsx(path: str, *, source_file: str, sheet_filter: Optional[str] = None) -> List[Dict[str, Any]]:
    sheets = read_xlsx_sheets(path)
    if sheet_filter:
        sf_low = sheet_filter.strip().lower()
        exact = [(n, r) for n, r in sheets if n.strip().lower() == sf_low]
        selected = exact if exact else [(n, r) for n, r in sheets if sf_low in n.strip().lower()]
        if not selected:
            avail = ", ".join(n for n, _ in sheets) or "(none)"
            raise ValueError(f"Sheet '{sheet_filter}' not found in '{source_file}'. Available sheets: {avail}")
    else:
        selected = sheets

    out: List[Dict[str, Any]] = []
    for sname, rows in selected:
        out.extend(_parse_rows_with_headers(rows, source_file=source_file, sheet=sname))
    return out


def _extract_from_csv(path: str, *, source_file: str) -> List[Dict[str, Any]]:
    with open(long_path(path), "rb") as f:
        text = _decode_text_bytes(f.read())
    sample = "\n".join(text.splitlines()[:20])
    delimiter = ","
    if sample.strip():
        try:
            delimiter = csv.Sniffer().sniff(sample, delimiters=";,\t|").delimiter
        except csv.Error:
            counts = {d: sample.count(d) for d in (";", ",", "\t", "|")}
            best_d, best_c = max(counts.items(), key=lambda kv: kv[1])
            if best_c > 0:
                delimiter = best_d
    rows: List[Tuple[int, List[str]]] = []
    for rnum, row in enumerate(csv.reader(io.StringIO(text), delimiter=delimiter), start=1):
        if any(_clean_cell(c) for c in row):
            rows.append((rnum, row))
    return _parse_rows_with_headers(rows, source_file=source_file, sheet="CSV")


def _split_pdf_text_line(line: str) -> List[str]:
    s = line.strip()
    if not s:
        return []
    for sep in ("|", "\t", ";"):
        if sep in s:
            parts = [p.strip() for p in s.split(sep)]
            # Strip leading/trailing empty cells from Markdown-style "| a | b |" tables
            while parts and parts[0] == "":
                parts.pop(0)
            while parts and parts[-1] == "":
                parts.pop()
            return parts
    if re.search(r"\s{2,}", s):
        return [p.strip() for p in re.split(r"\s{2,}", s) if p.strip()]
    if "," in s and s.count(",") >= 2:
        return [p.strip() for p in next(csv.reader([s]))]
    return [p.strip() for p in s.split() if p.strip()]


def _words_to_rows(page: pymupdf.Page) -> List[Tuple[int, List[str]]]:
    """Reconstruct visual table rows from PDF word coordinates (handles borderless & multi-column layouts)."""
    words = page.get_text("words") or []
    if not words:
        return []
    # words tuples: (x0, y0, x1, y1, word, block_no, line_no, word_no)
    sorted_words = sorted(words, key=lambda w: (round(float(w[1]), 1), float(w[0])))
    lines: List[List[Tuple[float, float, str]]] = []
    cur_line: List[Tuple[float, float, str]] = []
    cur_y: Optional[float] = None
    for w in sorted_words:
        x0, y0, x1, _y1, txt = float(w[0]), float(w[1]), float(w[2]), float(w[3]), str(w[4])
        if not txt.strip():
            continue
        if cur_y is None or abs(y0 - cur_y) <= 3.5:
            cur_line.append((x0, x1, txt))
            if cur_y is None:
                cur_y = y0
        else:
            lines.append(sorted(cur_line, key=lambda item: item[0]))
            cur_line = [(x0, x1, txt)]
            cur_y = y0
    if cur_line:
        lines.append(sorted(cur_line, key=lambda item: item[0]))

    rows: List[Tuple[int, List[str]]] = []
    for rnum, line_items in enumerate(lines, start=1):
        full_line = " ".join(tok for _, _, tok in line_items)
        # If line uses explicit delimiters (|, ;, \t), split by delimiter cleanly
        if "|" in full_line or ";" in full_line or "\t" in full_line:
            cells = _split_pdf_text_line(full_line)
            if cells:
                rows.append((rnum, cells))
            continue

        # Otherwise group words into cells using horizontal gap detection
        cells_out: List[str] = []
        buf: List[str] = []
        prev_x1: Optional[float] = None
        for x0, x1, tok in line_items:
            if prev_x1 is not None and (x0 - prev_x1) > 9.0:
                cells_out.append(" ".join(buf))
                buf = [tok]
            else:
                buf.append(tok)
            prev_x1 = x1
        if buf:
            cells_out.append(" ".join(buf))
        if len(cells_out) == 1 and re.search(r"\s{2,}|,", cells_out[0]):
            cells_out = _split_pdf_text_line(cells_out[0])
        if cells_out:
            rows.append((rnum, cells_out))
    return rows


def _extract_unstructured_pdf_lines(
    lines: Sequence[str],
    *,
    source_file: str,
    page_num: int,
) -> List[Dict[str, Any]]:
    """Fallback line parser for spec PDFs without table headers (e.g. 'PT-101 %IW64 AI REAL Discharge pressure')."""
    out: List[Dict[str, Any]] = []
    for raw_line in lines:
        line = _clean_cell(raw_line)
        if not line:
            continue
        addr_m = _UNSTRUCTURED_ADDR_RE.search(line)
        if not addr_m:
            continue
        addr = addr_m.group(1).upper()
        dir_m = _UNSTRUCTURED_DIR_RE.search(line)
        direction = _norm_direction(dir_m.group(1)) if dir_m else _infer_direction_from_address(addr)

        # Find tag token (preferring token before address)
        tag = ""
        for tm in _UNSTRUCTURED_TAG_RE.finditer(line):
            cand = tm.group(1)
            cu = cand.upper()
            if cu == addr or cu in _SKIP_TAG_VALUES or _norm_direction(cu) or _norm_datatype(cu):
                continue
            if _is_valid_tag(cand):
                tag = cand
                break
        if not tag:
            continue

        # Optional datatype token
        data_type = ""
        for tok in re.findall(r"\b[A-Za-z][A-Za-z0-9_\[\]]{1,18}\b", line):
            if tok.upper() == tag.upper() or tok.upper() == addr:
                continue
            dt = _norm_datatype(tok)
            if dt:
                data_type = dt
                break
        if not data_type:
            data_type = _infer_datatype(direction, addr)

        # Remaining text after address/direction/datatype as description
        tail = line
        for token in (tag, addr, dir_m.group(1) if dir_m else "", data_type):
            if token:
                tail = re.sub(rf"(?i)(?<![A-Z0-9_]){re.escape(token)}(?![A-Z0-9_])", " ", tail, count=1)
        desc = re.sub(r"^[\s\-:|;,()]+|[\s\-:|;,()]+$", "", re.sub(r"\s+", " ", tail)).strip()

        out.append(
            {
                "tag": tag,
                "address": addr,
                "direction": direction,
                "dataType": data_type,
                "description": desc,
                "sourceFile": source_file,
                "sourcePage": page_num,
            }
        )
    return out


def _extract_from_pdf(path: str, *, source_file: str) -> List[Dict[str, Any]]:
    doc = pymupdf.open(long_path(path))
    out: List[Dict[str, Any]] = []
    try:
        for pno in range(len(doc)):
            page = doc[pno]
            page_num = pno + 1
            page_signals: List[Dict[str, Any]] = []

            # Strategy 1: Drawn PDF tables via PyMuPDF find_tables() cell bboxes (avoids tbl.extract() hyphen/space mangling)
            find_tables = getattr(page, "find_tables", None)
            if callable(find_tables):
                try:
                    tf = find_tables()
                    for tbl in getattr(tf, "tables", None) or []:
                        tbl_rows = getattr(tbl, "rows", None) or []
                        indexed_rows: List[Tuple[int, List[str]]] = []
                        for idx, tbl_row in enumerate(tbl_rows, start=1):
                            cell_rects = getattr(tbl_row, "cells", None) or []
                            vals: List[str] = []
                            for rect in cell_rects:
                                if rect is None:
                                    vals.append("")
                                else:
                                    r = pymupdf.Rect(rect)
                                    # Skip degenerate sliver cells caused by overlapping draw_rect borders
                                    if r.width < 4.0 or r.height < 4.0:
                                        continue
                                    vals.append(_clean_cell(page.get_text("text", clip=r) or ""))
                            if any(vals):
                                indexed_rows.append((idx, vals))
                        page_signals.extend(
                            _parse_rows_with_headers(indexed_rows, source_file=source_file, source_page=page_num)
                        )
                except Exception:
                    pass

            # Strategy 2: Plain text lines (delimited by |, ;, \t, multi-space, or CSV)
            text = page.get_text("text") or ""
            if not page_signals and text.strip():
                text_rows: List[Tuple[int, List[str]]] = []
                for idx, ln in enumerate(text.splitlines(), start=1):
                    parts = _split_pdf_text_line(ln)
                    if parts:
                        text_rows.append((idx, parts))
                page_signals.extend(
                    _parse_rows_with_headers(text_rows, source_file=source_file, source_page=page_num)
                )

            # Strategy 3: Coordinate-reconstructed borderless columnar tables via get_text("words")
            if not page_signals:
                word_rows = _words_to_rows(page)
                if word_rows:
                    page_signals.extend(
                        _parse_rows_with_headers(word_rows, source_file=source_file, source_page=page_num)
                    )

            # Strategy 4: Fallback unstructured lines with explicit PLC addresses (text + SHX annotations)
            if not page_signals:
                candidate_lines = list(text.splitlines())
                annots = page.annots()
                if annots:
                    for a in annots:
                        c = ((a.info or {}).get("content") or "").strip()
                        if c:
                            candidate_lines.append(c)
                page_signals.extend(
                    _extract_unstructured_pdf_lines(candidate_lines, source_file=source_file, page_num=page_num)
                )

            out.extend(page_signals)
    finally:
        doc.close()
    return out


def _extract_from_sqlite(
    db_path: str,
    *,
    sheet_filter: Optional[str] = None,
) -> Tuple[List[Dict[str, Any]], int]:
    """Read-only extraction of I/O signals from an existing proj SQLite index DB."""
    conn = sqlite3.connect(long_path(db_path))
    conn.row_factory = sqlite3.Row
    try:
        tables = {r[0] for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
        if "files" not in tables or "chunks" not in tables:
            raise ValueError(f"SQLite file is not a proj index DB (missing files/chunks tables): {db_path}")

        file_rows = conn.execute(
            "SELECT rel_path, ext, sha256 FROM files WHERE is_latest = 1 ORDER BY rel_path"
        ).fetchall()
        if not file_rows:
            file_rows = conn.execute(
                "SELECT rel_path, ext, sha256 FROM files ORDER BY rel_path"
            ).fetchall()

        sha_to_path: Dict[str, str] = {}
        for r in file_rows:
            sha_to_path.setdefault(r["sha256"], r["rel_path"].replace("\\", "/"))

        if not sha_to_path:
            return [], 0

        shas = sorted(sha_to_path.keys())
        xlsx_groups: Dict[Tuple[str, str], List[Tuple[int, List[str]]]] = {}
        pdf_pages: Dict[Tuple[str, int], List[str]] = {}

        for i in range(0, len(shas), 400):
            batch = shas[i : i + 400]
            ph = ",".join("?" for _ in batch)
            rows = conn.execute(
                f"SELECT sha256, kind, location, page, row_num, text FROM chunks "
                f"WHERE sha256 IN ({ph}) ORDER BY sha256, kind, location, page, row_num, id",
                batch,
            ).fetchall()
            for ch in rows:
                kind = ch["kind"]
                sha = ch["sha256"]
                txt = ch["text"] or ""
                if kind in ("xlsx_row", "csv_row"):
                    loc = ch["location"] or ""
                    sname = loc.split("!R", 1)[0] if "!R" in loc else ("CSV" if kind == "csv_row" else "Sheet")
                    rnum = int(ch["row_num"] or 0)
                    cells = [c.strip() for c in txt.split(" | ")]
                    xlsx_groups.setdefault((sha, sname), []).append((rnum, cells))
                elif kind in ("pdf_text", "pdf_annot", "pdf_ocr"):
                    pnum = int(ch["page"] or 1)
                    pdf_pages.setdefault((sha, pnum), []).extend(txt.splitlines())

        signals: List[Dict[str, Any]] = []
        sf_low = sheet_filter.strip().lower() if sheet_filter else None

        for (sha, sname), rows in sorted(xlsx_groups.items(), key=lambda kv: (sha_to_path.get(kv[0][0], ""), kv[0][1])):
            if sf_low and sf_low not in sname.strip().lower():
                continue
            rows.sort(key=lambda x: x[0])
            signals.extend(_parse_rows_with_headers(rows, source_file=sha_to_path[sha], sheet=sname))

        if not sf_low:
            for (sha, pnum), lines in sorted(pdf_pages.items(), key=lambda kv: (sha_to_path.get(kv[0][0], ""), kv[0][1])):
                rel = sha_to_path[sha]
                text_rows = [(idx, _split_pdf_text_line(ln)) for idx, ln in enumerate(lines, start=1) if ln.strip()]
                page_sigs = _parse_rows_with_headers(text_rows, source_file=rel, source_page=pnum)
                if not page_sigs:
                    page_sigs = _extract_unstructured_pdf_lines(lines, source_file=rel, page_num=pnum)
                signals.extend(page_sigs)

        return signals, len(file_rows)
    finally:
        conn.close()


def _dedupe_and_sort_signals(raw_signals: Sequence[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Merge duplicate signals deterministically and sort by (TAG, ADDRESS)."""
    by_tag_addr: Dict[Tuple[str, str], Dict[str, Any]] = {}
    addressed_tags: Dict[str, Tuple[str, str]] = {}

    for sig in raw_signals:
        tag_key = sig["tag"].strip().upper()
        addr_key = re.sub(r"\s+", "", sig.get("address", "")).upper()
        key = (tag_key, addr_key)

        # If this signal has no address, merge into an existing addressed signal for the same tag
        if not addr_key and tag_key in addressed_tags:
            key = addressed_tags[tag_key]
        # If an unaddressed signal existed first and now we have an addressed one, upgrade it
        elif addr_key and (tag_key, "") in by_tag_addr:
            existing = by_tag_addr.pop((tag_key, ""))
            existing["address"] = sig["address"]
            by_tag_addr[key] = existing
            addressed_tags[tag_key] = key

        if key not in by_tag_addr:
            by_tag_addr[key] = dict(sig)
            if addr_key:
                addressed_tags.setdefault(tag_key, key)
        else:
            cur = by_tag_addr[key]
            for field in (
                "address",
                "direction",
                "dataType",
                "description",
                "deviceId",
                "panel",
                "rack",
                "slot",
                "unit",
                "range",
                "terminal",
                "sheet",
                "sourceFile",
                "sourcePage",
                "sourceRow",
            ):
                if not cur.get(field) and sig.get(field):
                    cur[field] = sig[field]

    result = list(by_tag_addr.values())
    result.sort(
        key=lambda s: (
            s["tag"].upper(),
            s.get("address", "").upper(),
            s.get("direction", "").upper(),
            s.get("sourceFile", ""),
            int(s.get("sourcePage") or 0),
            int(s.get("sourceRow") or 0),
        )
    )
    return result


def _count_by_direction(signals: Sequence[Dict[str, Any]]) -> Dict[str, int]:
    counts: Dict[str, int] = {}
    for s in signals:
        d = s.get("direction") or "UNKNOWN"
        counts[d] = counts.get(d, 0) + 1
    return dict(sorted(counts.items()))


def _build_devices(signals: Sequence[Dict[str, Any]]) -> List[Dict[str, Any]]:
    panels = sorted({s["panel"] for s in signals if s.get("panel")})
    devices: List[Dict[str, Any]] = []
    for p in panels:
        dev_id = re.sub(r"[^a-z0-9]+", "_", _strip_accents(p).lower()).strip("_") or "panel"
        devices.append(
            {
                "id": dev_id,
                "name": p,
                "type": "panel",
                "vendor": "client-spec",
                "protocol": "io-list",
            }
        )
    return devices


def extract_io_manifest(
    source_path: str,
    *,
    sheet: Optional[str] = None,
    project: Optional[str] = None,
) -> Tuple[Dict[str, Any], int]:
    """Extract a full deterministic io-manifest/v1 document from .xlsx/.xlsm, .pdf, .csv, directory, or SQLite DB.

    Returns (manifest_doc, files_scanned).
    """
    abs_source = os.path.abspath(source_path)
    lp_source = long_path(abs_source)
    if not os.path.exists(lp_source):
        raise FileNotFoundError(f"Source not found: {source_path}")

    display_source = strip_long_path(abs_source)
    raw_signals: List[Dict[str, Any]] = []
    files_scanned = 0

    if os.path.isdir(lp_source):
        inferred_project = os.path.basename(display_source.rstrip("\\/")) or "project"
        discovered: List[Tuple[str, str]] = []
        for dirpath, dirnames, filenames in os.walk(lp_source):
            dirnames[:] = sorted(
                d for d in dirnames if d not in _SKIP_DIR_NAMES and not d.startswith(".")
            )
            for fname in sorted(filenames):
                ext = os.path.splitext(fname)[1].lower()
                if ext in _SUPPORTED_SPEC_EXTS:
                    full = os.path.join(dirpath, fname)
                    rel = os.path.relpath(strip_long_path(full), display_source).replace("\\", "/")
                    discovered.append((rel, strip_long_path(full)))
        discovered.sort(key=lambda pair: pair[0].lower())
        for rel, full in discovered:
            ext = os.path.splitext(full)[1].lower()
            files_scanned += 1
            if ext in (".xlsx", ".xlsm"):
                try:
                    raw_signals.extend(_extract_from_xlsx(full, source_file=rel, sheet_filter=sheet))
                except ValueError:
                    # In directory mode, skip workbooks that don't have the requested --sheet
                    if not sheet:
                        raise
            elif ext == ".pdf":
                if not sheet:
                    raw_signals.extend(_extract_from_pdf(full, source_file=rel))
            elif ext == ".csv":
                if not sheet:
                    raw_signals.extend(_extract_from_csv(full, source_file=rel))
    else:
        ext = os.path.splitext(display_source)[1].lower()
        inferred_project = os.path.splitext(os.path.basename(display_source))[0] or "project"
        base_name = os.path.basename(display_source)
        if ext in (".xlsx", ".xlsm"):
            files_scanned = 1
            raw_signals = _extract_from_xlsx(display_source, source_file=base_name, sheet_filter=sheet)
        elif ext == ".pdf":
            files_scanned = 1
            raw_signals = _extract_from_pdf(display_source, source_file=base_name)
        elif ext == ".csv":
            files_scanned = 1
            raw_signals = _extract_from_csv(display_source, source_file=base_name)
        elif ext in (".db", ".sqlite", ".sqlite3"):
            raw_signals, files_scanned = _extract_from_sqlite(display_source, sheet_filter=sheet)
        else:
            raise ValueError(
                f"Unsupported source type '{ext or '(none)'}'. "
                "Expected .xlsx, .xlsm, .pdf, .csv, a directory, or a proj .sqlite/.db index."
            )

    signals = _dedupe_and_sort_signals(raw_signals)
    project_name = (project or "").strip() or inferred_project
    manifest_doc: Dict[str, Any] = {
        "schema": SCHEMA_NAME,
        "source": {
            "cli": "proj",
            "version": __version__,
            "project": project_name,
            "input": os.path.basename(display_source) or display_source,
            "deterministic": True,
        },
        "devices": _build_devices(signals),
        "signals": signals,
    }
    return manifest_doc, files_scanned


def write_manifest_atomically(out_path: str, manifest_doc: Dict[str, Any]) -> Tuple[str, int]:
    """Write full io-manifest/v1 JSON atomically to out_path and return (abs_path, utf8_bytes)."""
    abs_out = os.path.abspath(out_path)
    lp_out = long_path(abs_out)
    parent = os.path.dirname(lp_out)
    if parent:
        os.makedirs(parent, exist_ok=True)

    serialized = json.dumps(manifest_doc, ensure_ascii=False, indent=2) + "\n"
    raw_bytes = serialized.encode("utf-8")

    fd, tmp_path = tempfile.mkstemp(prefix=".proj-io-manifest-", suffix=".tmp", dir=parent or None)
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(raw_bytes)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp_path, lp_out)
    except Exception:
        try:
            os.remove(tmp_path)
        except OSError:
            pass
        raise

    return strip_long_path(abs_out), len(raw_bytes)


def _utf8_line_len(payload: Dict[str, Any]) -> int:
    return len((json.dumps(payload, ensure_ascii=False, separators=(",", ":")) + "\n").encode("utf-8"))


def build_io_manifest_summary_payload(
    manifest_doc: Dict[str, Any],
    *,
    files_scanned: int,
    out_path: str,
    dry_run: bool,
    written_bytes: Optional[int] = None,
    max_bytes: Optional[int] = None,
) -> Dict[str, Any]:
    """Build compact summary envelope (<= 9,000 B) for --out dry-run or --out --apply."""
    cap = min(output_limit_bytes(), MAX_INLINE_BYTES) if max_bytes is None else max_bytes
    signals = manifest_doc.get("signals") or []
    abs_out = strip_long_path(os.path.abspath(out_path))
    by_dir = _count_by_direction(signals)

    def _make(sample_count: int) -> Dict[str, Any]:
        data: Dict[str, Any] = {
            "schema": SCHEMA_NAME,
            "dryRun": dry_run,
            "outFile": abs_out,
            "source": manifest_doc["source"],
            "filesScanned": files_scanned,
            "signalCount": len(signals),
            "byDirection": by_dir,
            "sampleSignals": list(signals[:sample_count]),
        }
        if dry_run:
            data["hint"] = (
                f"Dry-run only (0 files written). Re-run with --out \"{abs_out}\" --apply "
                "to write full io-manifest/v1 JSON."
            )
        else:
            data["applied"] = True
            data["writtenTo"] = abs_out
            if written_bytes is not None:
                data["bytes"] = written_bytes
        return {"ok": True, "verb": "io-manifest", "data": data}

    for n in (5, 3, 2, 1, 0):
        cand = _make(min(n, len(signals)))
        if _utf8_line_len(cand) <= cap:
            return cand
    return _make(0)


def build_io_manifest_inline_payload(
    manifest_doc: Dict[str, Any],
    *,
    files_scanned: int,
    max_bytes: Optional[int] = None,
) -> Dict[str, Any]:
    """Build inline io-manifest/v1 envelope strictly <= 9,000 B, safely truncating signals if needed."""
    cap = min(output_limit_bytes(), MAX_INLINE_BYTES) if max_bytes is None else max_bytes
    all_signals: List[Dict[str, Any]] = list(manifest_doc.get("signals") or [])
    by_dir = _count_by_direction(all_signals)

    base_data: Dict[str, Any] = {
        "schema": SCHEMA_NAME,
        "source": manifest_doc["source"],
        "devices": manifest_doc.get("devices") or [],
        "filesScanned": files_scanned,
        "signalCount": len(all_signals),
        "byDirection": by_dir,
        "signals": all_signals,
    }
    full_payload = {"ok": True, "verb": "io-manifest", "data": base_data}
    if _utf8_line_len(full_payload) <= cap:
        return full_payload

    hint = (
        "Output truncated to fit inline budget (<= 9,000 B). "
        "Re-run with --out <file.json> --apply to write the full io-manifest/v1 JSON."
    )

    def _make_truncated(k: int, max_devices: Optional[int] = None) -> Dict[str, Any]:
        all_devices = manifest_doc.get("devices") or []
        devs = all_devices if max_devices is None else all_devices[:max_devices]
        data = {
            "schema": SCHEMA_NAME,
            "source": manifest_doc["source"],
            "devices": devs,
            "filesScanned": files_scanned,
            "signalCount": len(all_signals),
            "shownSignals": k,
            "totalSignals": len(all_signals),
            "byDirection": by_dir,
            "truncated": True,
            "hint": hint,
            "signals": all_signals[:k],
        }
        return {"ok": True, "verb": "io-manifest", "data": data}

    # Ensure devices list cannot blow past cap before binary-searching signals
    max_devs: Optional[int] = None
    if _utf8_line_len(_make_truncated(0)) > cap:
        max_devs = 0

    lo, hi = 0, len(all_signals)
    best = _make_truncated(0, max_devices=max_devs)
    while lo <= hi:
        mid = (lo + hi) // 2
        cand = _make_truncated(mid, max_devices=max_devs)
        if _utf8_line_len(cand) <= cap:
            best = cand
            lo = mid + 1
        else:
            hi = mid - 1
    return best
