# __navi__ · `src/proj_cli/` — 21 files → code symbols / text NAV ranges
<!-- navindex · 2026-12-23 · DO NOT EDIT BY HAND; regen via navindex skill · https://github.com/Codyte/navindex -->
↑ repo tree: [`../../__navi__.md`](../../__navi__.md)

- **__init__.py** (3 ln)
- **__main__.py** (8 ln)
- **archive.py** (411 ln)
  <sub>L16:MAX_ZIP_ENTRIES  L17:MAX_ZIP_ENTRY_UNCOMPRESSED_BYTES  L18:MAX_ZIP_TOTAL_UNCOMPRESSED_BYTES  L19:MAX_ZIP_COMPRESSION_RATIO  L20:_RATIO_MIN_UNCOMPRESSED_BYTES  L22:_WIN_DRIVE_RE  L25:validate_zip_entry_name  L45:check_zip_entry_limits  L68:read_zip_entry_bounded  L90:inspect_zip_transmittal  L176:find_rar_tool  L195:_parse_7z_slt_output  L238:read_rar_entry_bounded  L286:inspect_rar_transmittal</sub>
- **area.py** (219 ln)
  <sub>L10:_norm_doc_code  L14:_chunked  L18:trace_area</sub>
- **bom.py** (502 ln)
  <sub>L17:PDF_ITEM_RE  L23:parse_memorial  L142:SCOPE_LABEL_RE  L149:CONSOLIDATED_SHEET_RE  L168:classify_material_family  L179:_extract_lc_codes_from_xlsx  L260:_canon_doc_key  L266:audit_bom</sub>
- **cli.py** (692 ln) — 30K
  <sub>L36:_resolve_db  L44:cmd_index  L59:cmd_docs  L109:cmd_search  L157:cmd_tag  L223:cmd_area  L233:cmd_bom_parse  L245:cmd_bom_audit  L264:cmd_report  L288:cmd_open  L292:cmd_diff_rev  L321:cmd_io_audit  L361:cmd_io_manifest  L388:cmd_crop  L453:cmd_diag  L482:cmd_help  L503:build_parser  L670:_configure_utf8_stdio  L681:main</sub>
- **db.py** (695 ln) — 29K
  <sub>L19:OCR_ENABLE_HINT  L23:XLSB_HINT  L28:SCHEMA_SQL  L109:connect_db  L123:_recompute_latest  L173:index_project  L575:_enrich_zero_annot_pdfs_from_dwg  L667:_store_extracted</sub>
- **diff_rev.py** (940 ln) — 34K
  <sub>L24:VALID_SECTIONS  L25:DEFAULT_INLINE_CAP_BYTES  L27:_EXT_PRIORITY  L35:_REV_STRIP_RE  L38:_norm_rel  L42:_norm_code  L46:_drawing_key  L59:_chunked  L63:_merge_bom_item  L107:_finalize_bom_map  L123:_extract_bom_from_sqlite_chunks  L225:_extract_bom_from_sqlite  L320:extract_snapshot_from_sqlite  L452:load_snapshot_from_json  L617:load_revision_source  L666:_diff_drawings  L707:_diff_tags  L751:_diff_bom  L796:diff_revisions  L886:cap_diff_payload_for_inline</sub>
- **dwg_provider.py** (347 ln)
  <sub>L18:MTEXT_FMT_RE  L21:_clean_dxf_text  L26:_parse_dxf_texts  L126:extract_dwg_via_cad  L178:_iso_paper_for_pdf_rect  L195:find_accoreconsole  L212:_lisp_escape  L216:plot_dwg_shx_pdf</sub>
- **extractors.py** (599 ln)
  <sub>L39:TAG_STOP  L45:extract_entities_from_text  L61:_merge_adjacent_rects  L92:_find_ocr_engine  L106:_run_ocr_on_page  L138:_extract_pdf_doc  L259:extract_pdf  L269:extract_pdf_bytes  L278:_col_letters_to_idx  L288:_read_xlsx_sheets_from_zip  L356:read_xlsx_sheets  L365:_extract_xlsx_sheets  L397:extract_xlsx  L402:extract_xlsx_bytes  L408:_extract_docx_from_zip  L445:extract_docx  L451:extract_docx_bytes  L457:_decode_text_bytes  L466:extract_text_bytes  L501:extract_text  L506:extract_csv_bytes  L561:extract_csv  L566:extract_bytes  L582:extract_file_worker</sub>
- **hookup.py** (74 ln)
- **hookup_audit.py** (576 ln)
  <sub>L26:_discover_quote_pdf  L77:_synthesize_catalog  L110:build_hookup_audit</sub>
- **hookup_extract.py** (503 ln)
  <sub>L22:rect_to_norm  L37:_in_range  L41:_dedup_hlines  L49:parse_typical_pdf  L238:parse_electrical_typical_pdf  L441:parse_quote_pdf</sub>
- **hookup_spec.py** (445 ln)
  <sub>L14:SCHEMA_VERSION  L16:DEFAULT_TAG_REGEX  L126:_merge_dict  L138:validate_hookup_spec  L210:load_hookup_spec  L240:compile_tag_re  L246:norm_tag_key  L250:expand_tag_keys  L272:norm_code  L284:parse_num  L289:ceil_bar_length  L295:classify_inst_area  L312:infer_area_from_location  L333:_apply_doc_key_suffix  L355:_rule_matches  L383:canonical_bom_key  L426:match_document_spec  L437:_TAG_RE_DEFAULT</sub>
- **io_audit.py** (1025 ln) — 37K
  <sub>L13:SCHEMA_NAME  L14:DEFAULT_INLINE_CAP_BYTES  L16:VALID_DIRECTIONS  L68:_UNSTRUCTURED_ADDR_RE  L78:_UNSTRUCTURED_DIR_RE  L80:_TAG_HEADER_TOKENS  L98:_ADDR_HEADER_TOKENS  L121:_EXPLICIT_DIR_HEADER_TOKENS  L134:_AMBIGUOUS_TYPE_HEADER_TOKENS  L139:_DIR_HEADER_TOKENS  L140:_DATATYPE_HEADER_TOKENS  L152:_PLC_ELEMENTARY_TYPES  L194:_PLC_ARRAY_OR_LEN_RE  L198:_PLC_UDT_RE  L203:_SKIP_TAG_VALUES  L218:_norm_tag  L222:_tag_alias_key  L226:_norm_address  L231:_norm_direction  L239:_classify_plc_datatype  L249:_detect_io_table_columns  L281:_classify_header_cell  L296:_is_valid_doc_tag  L309:load_io_manifest …+5</sub>
- **io_manifest.py** (1497 ln) — 45K
  <sub>L21:SCHEMA_NAME  L22:MAX_INLINE_BYTES  L24:_SKIP_DIR_NAMES  L39:_SUPPORTED_SPEC_EXTS  L41:_SKIP_TAG_VALUES  L59:_HEADER_NOISE_TAGS  L80:_PRIMARY_TAG_HEADERS  L103:_SECONDARY_TAG_HEADERS  L111:_PRIMARY_ADDR_HEADERS  L139:_SECONDARY_ADDR_HEADERS  L150:_DIRECTION_HEADERS  L178:_DATATYPE_HEADERS  L191:_AMBIGUOUS_TYPE_HEADERS  L197:_DESCRIPTION_HEADERS  L220:_PANEL_HEADERS  L232:_RACK_HEADERS  L243:_SLOT_HEADERS  L252:_CHANNEL_META_HEADERS  L258:_UNIT_HEADERS  L271:_RANGE_HEADERS  L281:_TERMINAL_HEADERS  L290:_DEVICE_HEADERS  L435:_PLC_COMPLEX_TYPE_RE  L444:_IEC_ADDR_RE …+30</sub>
- **paths.py** (221 ln)
  <sub>L13:DOC_CODE_RE  L14:REV_RE  L15:EMISSAO_RE  L17:SUPPORTED_EXTS  L18:_GENERIC_REV_RE  L22:_GENERIC_REV_STRIP_RE  L26:DEFAULT_INLINE_LIMIT_BYTES  L29:long_path  L41:strip_long_path  L50:sha256_file  L61:parse_doc_metadata  L140:default_db_path  L144:output_limit_bytes  L154:emit_json</sub>
- **quantities.py** (1057 ln) — 41K
  <sub>L23:_HEADER_COL_ALIASES  L33:_to_file_uri  L41:_parse_number  L65:_normalize_unit  L83:_parse_qty_and_unit  L93:_clean_code_token  L121:extract_lc_quantities_from_xlsx  L268:_match_typical_header  L287:_cluster_coords  L302:extract_typical_quantities_from_annots  L416:SUMMARY_QUANT_SHEET_RE  L421:_SYNTH_STOP_WORDS  L424:_ascii_upper  L429:_clean_dim_token  L436:_synthesize_quant_code  L473:extract_quant_xlsx_quantities  L580:aggregate_quantities  L839:_CABLE_TAG_SKIP  L842:_INST_CABLE_CELL_RE  L848:_is_valid_cable_tag  L861:extract_cable_tag_catalog</sub>
- **report.py** (6125 ln) — 305K
  <sub>L31:SEVERITY_ORDER  L32:CRITICAL_DOC_PRIORITY_RE  L35:_norm_doc_code  L39:_chunked  L43:_to_file_uri  L51:_pick_display_tag  L55:_build_doc_title_maps  L114:_resolve_layout_annot_sha  L139:_discover_catalog_path  L173:build_report_model  L806:_compute_rel_prefix  L819:_compute_memorial_rel_path  L836:_strip_abs_paths_for_portable_html  L858:_match_code_strict  L873:_CAD_CONTRAST_LUT  L878:_enhance_cad_crop  L922:_render_evidence_crops  L1803:render_json  L1811:render_markdown  L1905:render_csv  L2050:render_html  L6065:generate_report</sub>
- **schema.py** (293 ln)
  <sub>L258:list_all_verbs  L262:build_help_catalog  L284:get_verb_schema</sub>
- **server.py** (289 ln)
  <sub>L18:is_path_allowed  L35:resolve_report_target  L71:open_native_file  L82:create_report_server  L256:serve_report</sub>
