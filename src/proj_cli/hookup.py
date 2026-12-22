"""Instrumentation hook-up / tubing & mechanical quantity auditor facade.

Implementation is split across:
  - `hookup_spec.py`: declarative JSON spec schema, loader, and generic helpers
  - `hookup_extract.py`: PDF vector/annotation/table extractors
  - `hookup_audit.py`: cross-document reconciliation, 2D hotspots, and sensor dossiers
"""

from __future__ import annotations

from .hookup_audit import build_hookup_audit
from .hookup_extract import (
    _rect_to_norm,
    parse_electrical_typical_pdf,
    parse_quote_pdf,
    parse_typical_pdf,
    rect_to_norm,
)
from .hookup_spec import (
    DEFAULT_CLIENT_MARKERS,
    DEFAULT_ELECTRICAL_LAYOUT,
    DEFAULT_LABELS,
    DEFAULT_PROCESS_LAYOUT,
    DEFAULT_QUOTE_LAYOUT,
    DEFAULT_TAG_REGEX,
    SCHEMA_VERSION,
    _canonical_bom_key,
    _ceil6,
    _classify_inst_area,
    _expand_tag_keys,
    _infer_area_from_locacao,
    _norm_code,
    _norm_tag_key,
    _parse_num,
    canonical_bom_key,
    ceil_bar_length,
    classify_inst_area,
    compile_tag_re,
    expand_tag_keys,
    infer_area_from_location,
    load_hookup_spec,
    match_document_spec,
    norm_code,
    norm_tag_key,
    parse_num,
    validate_hookup_spec,
)

__all__ = [
    "DEFAULT_CLIENT_MARKERS",
    "DEFAULT_ELECTRICAL_LAYOUT",
    "DEFAULT_LABELS",
    "DEFAULT_PROCESS_LAYOUT",
    "DEFAULT_QUOTE_LAYOUT",
    "DEFAULT_TAG_REGEX",
    "SCHEMA_VERSION",
    "build_hookup_audit",
    "canonical_bom_key",
    "ceil_bar_length",
    "classify_inst_area",
    "compile_tag_re",
    "expand_tag_keys",
    "infer_area_from_location",
    "load_hookup_spec",
    "match_document_spec",
    "norm_code",
    "norm_tag_key",
    "parse_electrical_typical_pdf",
    "parse_num",
    "parse_quote_pdf",
    "parse_typical_pdf",
    "rect_to_norm",
    "validate_hookup_spec",
]
