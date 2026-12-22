"""Declarative JSON specification schema, loader, and generic helpers for hook-up audits."""

from __future__ import annotations

import copy
import json
import math
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Pattern, Tuple, Union

from .paths import long_path

SCHEMA_VERSION = "hookup-spec/v1"

DEFAULT_TAG_REGEX = (
    r"\b(?:PI|PT|PIT|PDI|PDIT|LT|LI|LIT|FT|FIT|FE|FV|PV|PIC|PCV|PSV|XV|AV|AI|AT|AIT|"
    r"QY|TT|TI|TE|TC|TL|HC|HS|HV|LS|PS|FS|SV|SOV|AE|JB|JBE|VT|ZS|ZT|XS)[-_ ]?\d{3,5}[A-Z]?\b"
)

DEFAULT_CLIENT_MARKERS: List[str] = [
    "BY_CLIENT",
    "BY CLIENT",
    "BY_OWNER",
    "BY OWNER",
    "P/CLIENT",
    "P/OWNER",
]

DEFAULT_LABELS: Dict[str, str] = {
    "tabTitle": "Hook-up & Tubing",
    "typicalLabel": "Typicals",
    "quoteLabel": "Quote PDF",
    "baseLabel": "Base",
    "serviceLabel": "Special Service",
    "noServiceLabel": "Standard Service",
    "p2dGroup": "03 · Hook-up Typicals & Quote",
    "exportSheetName": "Hookup_Audit",
    "exportFilePrefix": "hookup_audit_",
    "docErrorLabel": "DOC ERROR",
}

DEFAULT_PROCESS_LAYOUT: Dict[str, Any] = {
    "rightMinX": 700.0,
    "tblMinX0": 734.0,
    "tblMaxX0": 746.0,
    "tblMinX1": 1155.0,
    "tblMaxX1": 1170.0,
    "defaultTblX0": 739.2,
    "defaultTblX1": 1162.1,
    "itemMaxX": 768.0,
    "dimRange": [768.0, 824.0],
    "descRange": [824.0, 945.0],
    "codeRange": [1005.0, 1090.0],
    "partialRange": [1090.0, 1126.0],
    "totalMinX": 1126.0,
    "instMinX": 750.0,
    "defaultValveX": 834.0,
    "defaultLocX": 930.0,
    "defaultPidX": 1040.0,
    "defaultObsX": 1085.0,
    "footerY": 740.0,
    "defaultMatY": 60.0,
    "defaultInstY": 400.0,
    "defaultNotesY": 650.0,
    "bomHeaderKeyword": "ITEM",
    "instHeaderKeyword": "INSTRUMENT",
    "valveHeaderKeyword": "VALV",
    "locHeaderKeyword": "LOCA",
    "pidHeaderKeyword": "P&ID",
    "obsHeaderKeyword": "OBS",
    "notesHeaderKeyword": "NOTA",
    "skipFirstPage": True,
    "maxRowHeight": 45.0,
    "fallbackRowHeight": 21.5,
}

DEFAULT_ELECTRICAL_LAYOUT: Dict[str, Any] = {
    "defaultTblX0": 62.0,
    "defaultTblX1": 583.0,
    "minHlineWidth": 400.0,
    "hlineYRange": [380.0, 565.0],
    "bomHeaderKeyword": "ITEM",
    "bomHeaderMinY": 380.0,
    "defaultBomHeaderY": 534.0,
    "itemMaxX": 105.0,
    "dimRange": [100.0, 180.0],
    "descRange": [180.0, 405.0],
    "erpRange": [405.0, 485.0],
    "codeRange": [485.0, 540.0],
    "totalMinX": 540.0,
    "rightInstTable": {
        "xMin": 325.0,
        "xMax": 595.0,
        "xLoc": 400.0,
        "xPid": 535.0,
        "yMin": 98.0,
    },
    "leftInstTable": {
        "xMin": 65.0,
        "xMax": 325.0,
        "xLoc": 145.0,
        "xPid": 275.0,
        "yMin": 280.0,
        "detectMaxX": 150.0,
    },
    "skipTags": ["INSTRUMENTO", "INSTRUMENT", "PN OU JB"],
    "defaultTitle": "ELECTRICAL / INSTRUMENTATION TYPICAL",
    "skipFirstPage": True,
    "maxRowHeight": 36.0,
}

DEFAULT_QUOTE_LAYOUT: Dict[str, Any] = {
    "minHlineWidth": 300.0,
    "minRowHeight": 8.0,
    "itemMaxX": 80.0,
    "codeRange": [165.0, 238.0],
    "descRange": [238.0, 445.0],
    "qtyRange": [445.0, 520.0],
    "rowXRange": [46.0, 545.0],
}

_TAG_RE: Pattern[str] = re.compile(DEFAULT_TAG_REGEX, re.IGNORECASE)


def _merge_dict(base: Dict[str, Any], override: Optional[Dict[str, Any]]) -> Dict[str, Any]:
    out = copy.deepcopy(base)
    if not isinstance(override, dict):
        return out
    for k, v in override.items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = _merge_dict(out[k], v)
        else:
            out[k] = copy.deepcopy(v)
    return out


def validate_hookup_spec(raw: Dict[str, Any]) -> Dict[str, Any]:
    """Validate and normalize a declarative hook-up audit JSON spec."""
    if not isinstance(raw, dict):
        raise ValueError("Hook-up spec must be a JSON object.")

    spec: Dict[str, Any] = {
        "schemaVersion": str(raw.get("schemaVersion") or SCHEMA_VERSION),
        "name": str(raw.get("name") or "custom-hookup"),
        "description": str(raw.get("description") or ""),
        "tagRegex": str(raw.get("tagRegex") or DEFAULT_TAG_REGEX),
        "pidNoteRegex": str(raw.get("pidNoteRegex") or r"\bP&ID\b"),
        "barLength": float(raw.get("barLength") or 6.0),
        "defaultArea": str(raw.get("defaultArea") or "General"),
        "labels": _merge_dict(DEFAULT_LABELS, raw.get("labels")),
        "codeEquivalences": {
            str(k).upper().strip(): str(v).strip()
            for k, v in (raw.get("codeEquivalences") or {}).items()
            if str(k).strip()
        },
        "stripCodeSuffixes": [str(p) for p in (raw.get("stripCodeSuffixes") or []) if str(p)],
        "clientSuppliedMarkers": [
            str(m).upper().strip()
            for m in (raw.get("clientSuppliedMarkers") or DEFAULT_CLIENT_MARKERS)
            if str(m).strip()
        ],
        "specialService": {
            "enabled": bool((raw.get("specialService") or {}).get("enabled", False)),
            "label": str(
                (raw.get("specialService") or {}).get("label")
                or (raw.get("labels") or {}).get("serviceLabel")
                or DEFAULT_LABELS["serviceLabel"]
            ),
            "noteRegex": str((raw.get("specialService") or {}).get("noteRegex") or ""),
        },
        "tubingRules": list(raw.get("tubingRules") or []),
        "keyRules": list(raw.get("keyRules") or []),
        "docKeySuffixes": list(raw.get("docKeySuffixes") or []),
        "areaGroups": list(raw.get("areaGroups") or []),
        "areaMap": list(raw.get("areaMap") or []),
        "documents": list(raw.get("documents") or []),
        "quote": copy.deepcopy(raw.get("quote") or {}),
        "catalog": list(raw.get("catalog") or []),
        "layouts": {
            "process": _merge_dict(DEFAULT_PROCESS_LAYOUT, (raw.get("layouts") or {}).get("process")),
            "electrical": _merge_dict(DEFAULT_ELECTRICAL_LAYOUT, (raw.get("layouts") or {}).get("electrical")),
            "quote": _merge_dict(DEFAULT_QUOTE_LAYOUT, (raw.get("layouts") or {}).get("quote")),
        },
    }

    # Validate regex syntax early so invalid specs fail clearly.
    re.compile(spec["tagRegex"], re.IGNORECASE)
    if spec["pidNoteRegex"]:
        re.compile(spec["pidNoteRegex"], re.IGNORECASE)
    for pat in spec["stripCodeSuffixes"]:
        re.compile(pat, re.IGNORECASE)
    if spec["specialService"]["noteRegex"]:
        re.compile(spec["specialService"]["noteRegex"], re.IGNORECASE)
    if spec["quote"].get("contentMatchRegex"):
        re.compile(str(spec["quote"]["contentMatchRegex"]), re.IGNORECASE)

    for doc_cfg in spec["documents"]:
        if not isinstance(doc_cfg, dict):
            raise ValueError("Each entry in hookup spec 'documents' must be an object.")
        if not doc_cfg.get("id") or not doc_cfg.get("matchPatterns"):
            raise ValueError("Each hookup document spec requires 'id' and 'matchPatterns'.")
    for item in spec["catalog"]:
        if not isinstance(item, dict) or not item.get("key"):
            raise ValueError("Each entry in hookup spec 'catalog' must be an object with 'key'.")

    return spec


def load_hookup_spec(
    spec_or_path: Union[None, str, Path, Dict[str, Any]] = None,
    *,
    profile: Optional[Dict[str, Any]] = None,
) -> Optional[Dict[str, Any]]:
    """Load and validate a hook-up spec from dict, JSON path, or profile['hookup'].

    Returns None when no declarative spec is configured (engine never uses hardcoded project rules).
    """
    if isinstance(spec_or_path, dict):
        inner = spec_or_path.get("hookup")
        raw = inner if isinstance(inner, dict) else spec_or_path
        return validate_hookup_spec(raw)

    if isinstance(spec_or_path, (str, Path)) and str(spec_or_path).strip():
        path_str = str(spec_or_path).strip()
        with open(long_path(path_str), "r", encoding="utf-8") as fh:
            loaded = json.load(fh)
        if not isinstance(loaded, dict):
            raise ValueError(f"Hook-up spec JSON must be an object: {path_str}")
        inner = loaded.get("hookup")
        raw = inner if isinstance(inner, dict) else loaded
        return validate_hookup_spec(raw)

    if isinstance(profile, dict) and isinstance(profile.get("hookup"), dict):
        return validate_hookup_spec(profile["hookup"])

    return None


def compile_tag_re(spec: Optional[Dict[str, Any]] = None) -> Pattern[str]:
    if spec and spec.get("tagRegex"):
        return re.compile(str(spec["tagRegex"]), re.IGNORECASE)
    return _TAG_RE


def norm_tag_key(tag: str) -> str:
    return re.sub(r"[^A-Z0-9]", "", (tag or "").upper())


def expand_tag_keys(raw: str, tag_re: Optional[Pattern[str]] = None) -> List[str]:
    """Expand multi-tag strings like 'PT/FT-100' or '2 QY-200' into normalized lookup keys."""
    rx = tag_re or _TAG_RE
    s = (raw or "").upper().strip()
    if not s or s == "-":
        return []
    out: List[str] = []
    m_sl = re.search(r"\b([A-Z]{1,4})/([A-Z]{1,4})[-_ ]?(\d{3,5}[A-Z]?)\b", s)
    if m_sl:
        out.append(norm_tag_key(f"{m_sl.group(1)}-{m_sl.group(3)}"))
        out.append(norm_tag_key(f"{m_sl.group(2)}-{m_sl.group(3)}"))
    for m in rx.finditer(s):
        k = norm_tag_key(m.group(0))
        if k and k not in out:
            out.append(k)
    if not out:
        k = norm_tag_key(s)
        if k:
            out.append(k)
    return out


def norm_code(code: str, spec: Optional[Dict[str, Any]] = None) -> str:
    """Normalize a component code using optional declarative suffix-strip & alias rules."""
    c = (code or "").upper().strip()
    if spec:
        for pat in spec.get("stripCodeSuffixes") or []:
            c = re.sub(pat, "", c, flags=re.IGNORECASE)
        equiv = spec.get("codeEquivalences") or {}
        if c in equiv:
            return str(equiv[c])
    return c


def parse_num(s: str) -> float:
    m = re.search(r"(\d+(?:[.,]\d+)?)", s or "")
    return float(m.group(1).replace(",", ".")) if m else 0.0


def ceil_bar_length(meters: float, bar_length: float = 6.0) -> int:
    if meters <= 0 or bar_length <= 0:
        return 0
    return int(math.ceil(meters / bar_length) * bar_length)


def classify_inst_area(inst: Dict[str, str], spec: Optional[Dict[str, Any]] = None) -> str:
    """Classify an instrument into a logical area group via declarative spec rules."""
    default_area = str((spec or {}).get("defaultArea") or "General")
    groups = (spec or {}).get("areaGroups") or []
    if not groups:
        return default_area
    txt = f"{inst.get('tag', '')} {inst.get('loc', '')} {inst.get('pid', '')} {inst.get('obs', '')}".upper()
    for rule in groups:
        if not isinstance(rule, dict):
            continue
        label = str(rule.get("label") or "").strip()
        keywords = [str(k).upper() for k in (rule.get("keywords") or []) if str(k).strip()]
        if label and keywords and any(k in txt for k in keywords):
            return label
    return default_area


def infer_area_from_location(
    loc: str,
    tag: str = "",
    spec: Optional[Dict[str, Any]] = None,
) -> Tuple[str, str]:
    """Infer (areaCode, areaLabel) from location/tag using declarative spec rules."""
    rules = (spec or {}).get("areaMap") or []
    if not rules:
        return ("", "")
    txt = f"{loc or ''} {tag or ''}".upper()
    for rule in rules:
        if not isinstance(rule, dict):
            continue
        code = str(rule.get("code") or "").strip()
        label = str(rule.get("label") or "").strip()
        keywords = [str(k).upper() for k in (rule.get("keywords") or []) if str(k).strip()]
        if code and keywords and any(k in txt for k in keywords):
            return (code, label or code)
    return ("", "")


def _apply_doc_key_suffix(key: str, doc_code: str, doc_id: str, spec: Optional[Dict[str, Any]]) -> str:
    if not spec:
        return key
    dc_up = (doc_code or "").upper()
    id_up = (doc_id or "").upper()
    for rule in spec.get("docKeySuffixes") or []:
        if not isinstance(rule, dict):
            continue
        suffix = str(rule.get("suffix") or "")
        if not suffix:
            continue
        r_doc_id = str(rule.get("docId") or "").upper()
        r_pat = str(rule.get("docContains") or "").upper()
        doc_match = (r_doc_id and id_up == r_doc_id) or (r_pat and r_pat in dc_up)
        if not doc_match:
            continue
        keys = [str(k) for k in (rule.get("keys") or [])]
        if not keys or key in keys:
            return f"{key}{suffix}"
    return key


def _rule_matches(
    rule: Dict[str, Any],
    doc_code_up: str,
    doc_id_up: str,
    page: int,
    desc_up: str,
    dim_up: str,
    code_up: str,
) -> bool:
    if rule.get("docId") and str(rule["docId"]).upper() != doc_id_up:
        return False
    if rule.get("docContains") and str(rule["docContains"]).upper() not in doc_code_up:
        return False
    if rule.get("page") is not None and int(rule["page"]) != int(page):
        return False
    if rule.get("descContains") and not any(str(k).upper() in desc_up for k in rule["descContains"]):
        return False
    if rule.get("allDescContains") and not all(str(k).upper() in desc_up for k in rule["allDescContains"]):
        return False
    if rule.get("dimContains") and not any(str(k).upper() in dim_up for k in rule["dimContains"]):
        return False
    if rule.get("allDimContains") and not all(str(k).upper() in dim_up for k in rule["allDimContains"]):
        return False
    if rule.get("codeContains") and not any(str(k).upper() in code_up for k in rule["codeContains"]):
        return False
    return True


def canonical_bom_key(
    doc_code: str,
    page: int,
    desc: str,
    dim: str,
    code_raw: str,
    spec: Optional[Dict[str, Any]] = None,
    *,
    doc_id: str = "",
) -> str:
    """Resolve a canonical BOM reconciliation key using declarative spec rules."""
    c = (code_raw or "").strip()
    c_up = c.upper()
    d_up = (desc or "").upper()
    dim_up = (dim or "").upper()
    dc_up = (doc_code or "").upper()
    id_up = (doc_id or "").upper()

    markers = (spec or {}).get("clientSuppliedMarkers") or DEFAULT_CLIENT_MARKERS
    if c_up and (c_up in markers or re.match(r"^(?:P/(?:CLIENT|OWNER)|BY[_\s]+(?:CLIENT|OWNER))$", c_up)):
        return "BY_CLIENT"

    if spec:
        for rule in spec.get("tubingRules") or []:
            if not isinstance(rule, dict) or not rule.get("key"):
                continue
            if _rule_matches(rule, dc_up, id_up, page, d_up, dim_up, c_up):
                return _apply_doc_key_suffix(str(rule["key"]), doc_code, doc_id, spec)

    if c and c != "-" and "OBSERVA" not in c_up:
        nc = norm_code(c, spec)
        return _apply_doc_key_suffix(nc, doc_code, doc_id, spec)

    if spec:
        for rule in spec.get("keyRules") or []:
            if not isinstance(rule, dict) or not rule.get("key"):
                continue
            if _rule_matches(rule, dc_up, id_up, page, d_up, dim_up, c_up):
                return _apply_doc_key_suffix(str(rule["key"]), doc_code, doc_id, spec)

    return f"P{page}:{(desc or '').strip()[:28]}"


def match_document_spec(rel_path: str, spec: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    """Return the first matching document definition from spec['documents'], if any."""
    rp_up = (rel_path or "").upper()
    for doc_cfg in spec.get("documents") or []:
        pats = [str(p).upper() for p in (doc_cfg.get("matchPatterns") or []) if str(p).strip()]
        if any(p in rp_up for p in pats):
            return doc_cfg
    return None


# Backward-compatible aliases (generic names only)
_TAG_RE_DEFAULT = _TAG_RE
_norm_tag_key = norm_tag_key
_expand_tag_keys = expand_tag_keys
_norm_code = norm_code
_parse_num = parse_num
_ceil6 = ceil_bar_length
_classify_inst_area = classify_inst_area
_infer_area_from_locacao = infer_area_from_location
_canonical_bom_key = canonical_bom_key
