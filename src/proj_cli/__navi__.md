# __navi__ · `src/proj_cli/` — 21 files → code symbols / text NAV ranges
<!-- navindex · 2026-12-25 · DO NOT EDIT BY HAND; regen via navindex skill · https://github.com/Codyte/navindex -->
↑ repo tree: [`../../__navi__.md`](../../__navi__.md)

- **__init__.py** (3 ln)
- **__main__.py** (8 ln)
- **archive.py** (429 ln)
  <sub>L34:MAX_ZIP_ENTRIES  L35:MAX_ZIP_ENTRY_UNCOMPRESSED_BYTES  L36:MAX_ZIP_TOTAL_UNCOMPRESSED_BYTES  L37:MAX_ZIP_COMPRESSION_RATIO  L38:_RATIO_MIN_UNCOMPRESSED_BYTES  L40:_WIN_DRIVE_RE  L43:validate_zip_entry_name  L63:check_zip_entry_limits  L86:read_zip_entry_bounded  L108:inspect_zip_transmittal  L194:find_rar_tool  L213:_parse_7z_slt_output  L256:read_rar_entry_bounded  L304:inspect_rar_transmittal</sub>
- **area.py** (219 ln)
  <sub>L10:_norm_doc_code  L14:_chunked  L18:trace_area</sub>
- **bom.py** (514 ln)
  <sub>L29:PDF_ITEM_RE  L35:parse_memorial  L154:SCOPE_LABEL_RE  L161:CONSOLIDATED_SHEET_RE  L180:classify_material_family  L191:_extract_lc_codes_from_xlsx  L272:_canon_doc_key  L278:audit_bom</sub>
- **cli.py** (801 ln) — 34K
  <sub>L67:_resolve_db  L75:cmd_index  L90:cmd_docs  L140:cmd_search  L188:cmd_tag  L254:cmd_area  L264:cmd_bom_parse  L276:cmd_bom_audit  L295:cmd_report  L320:cmd_open  L324:cmd_diff_rev  L353:cmd_io_audit  L393:cmd_io_manifest  L420:cmd_crop  L485:cmd_diag  L514:cmd_help  L535:cmd_version  L539:cmd_status  L573:_JsonArgumentParser  L576:.parse_args  L580:.error  L596:_VersionAction  L597:.__init__  L600:.__call__ …+3</sub>
- **db.py** (718 ln) — 30K
  <sub>L34:OCR_ENABLE_HINT  L38:XLSB_HINT  L43:SCHEMA_SQL  L124:_FTS_TRAIL_PUNCT_RE  L127:fts_normalize  L132:connect_db  L146:_recompute_latest  L196:index_project  L598:_enrich_zero_annot_pdfs_from_dwg  L690:_store_extracted</sub>
- **diff_rev.py** (964 ln) — 35K
  <sub>L48:VALID_SECTIONS  L49:DEFAULT_INLINE_CAP_BYTES  L51:_EXT_PRIORITY  L59:_REV_STRIP_RE  L62:_norm_rel  L66:_norm_code  L70:_drawing_key  L83:_chunked  L87:_merge_bom_item  L131:_finalize_bom_map  L147:_extract_bom_from_sqlite_chunks  L249:_extract_bom_from_sqlite  L344:extract_snapshot_from_sqlite  L476:load_snapshot_from_json  L641:load_revision_source  L690:_diff_drawings  L731:_diff_tags  L775:_diff_bom  L820:diff_revisions  L910:cap_diff_payload_for_inline</sub>
- **dwg_provider.py** (390 ln)
  <sub>L31:MTEXT_FMT_RE  L34:_clean_dxf_text  L39:_parse_dxf_texts  L139:resolve_cad_scratch_dir  L169:extract_dwg_via_cad  L221:_iso_paper_for_pdf_rect  L238:find_accoreconsole  L255:_lisp_escape  L259:plot_dwg_shx_pdf</sub>
- **extractors.py** (627 ln)
  <sub>L67:TAG_STOP  L73:extract_entities_from_text  L89:_merge_adjacent_rects  L120:_find_ocr_engine  L134:_run_ocr_on_page  L166:_extract_pdf_doc  L287:extract_pdf  L297:extract_pdf_bytes  L306:_col_letters_to_idx  L316:_read_xlsx_sheets_from_zip  L384:read_xlsx_sheets  L393:_extract_xlsx_sheets  L425:extract_xlsx  L430:extract_xlsx_bytes  L436:_extract_docx_from_zip  L473:extract_docx  L479:extract_docx_bytes  L485:_decode_text_bytes  L494:extract_text_bytes  L529:extract_text  L534:extract_csv_bytes  L589:extract_csv  L594:extract_bytes  L610:extract_file_worker</sub>
- **hookup.py** (74 ln)
- **hookup_audit.py** (583 ln)
  <sub>L33:_discover_quote_pdf  L84:_synthesize_catalog  L117:build_hookup_audit</sub>
- **hookup_extract.py** (513 ln)
  <sub>L32:rect_to_norm  L47:_in_range  L51:_dedup_hlines  L59:parse_typical_pdf  L248:parse_electrical_typical_pdf  L451:parse_quote_pdf</sub>
- **hookup_spec.py** (467 ln)
  <sub>L36:SCHEMA_VERSION  L38:DEFAULT_TAG_REGEX  L148:_merge_dict  L160:validate_hookup_spec  L232:load_hookup_spec  L262:compile_tag_re  L268:norm_tag_key  L272:expand_tag_keys  L294:norm_code  L306:parse_num  L311:ceil_bar_length  L317:classify_inst_area  L334:infer_area_from_location  L355:_apply_doc_key_suffix  L377:_rule_matches  L405:canonical_bom_key  L448:match_document_spec  L459:_TAG_RE_DEFAULT</sub>
- **io_audit.py** (1058 ln) — 38K
  <sub>L46:SCHEMA_NAME  L47:DEFAULT_INLINE_CAP_BYTES  L49:VALID_DIRECTIONS  L101:_UNSTRUCTURED_ADDR_RE  L111:_UNSTRUCTURED_DIR_RE  L113:_TAG_HEADER_TOKENS  L131:_ADDR_HEADER_TOKENS  L154:_EXPLICIT_DIR_HEADER_TOKENS  L167:_AMBIGUOUS_TYPE_HEADER_TOKENS  L172:_DIR_HEADER_TOKENS  L173:_DATATYPE_HEADER_TOKENS  L185:_PLC_ELEMENTARY_TYPES  L227:_PLC_ARRAY_OR_LEN_RE  L231:_PLC_UDT_RE  L236:_SKIP_TAG_VALUES  L251:_norm_tag  L255:_tag_alias_key  L259:_norm_address  L264:_norm_direction  L272:_classify_plc_datatype  L282:_detect_io_table_columns  L314:_classify_header_cell  L329:_is_valid_doc_tag  L342:load_io_manifest …+5</sub>
- **io_manifest.py** (1555 ln) — 47K
  <sub>L79:SCHEMA_NAME  L80:MAX_INLINE_BYTES  L82:_SKIP_DIR_NAMES  L97:_SUPPORTED_SPEC_EXTS  L99:_SKIP_TAG_VALUES  L117:_HEADER_NOISE_TAGS  L138:_PRIMARY_TAG_HEADERS  L161:_SECONDARY_TAG_HEADERS  L169:_PRIMARY_ADDR_HEADERS  L197:_SECONDARY_ADDR_HEADERS  L208:_DIRECTION_HEADERS  L236:_DATATYPE_HEADERS  L249:_AMBIGUOUS_TYPE_HEADERS  L255:_DESCRIPTION_HEADERS  L278:_PANEL_HEADERS  L290:_RACK_HEADERS  L301:_SLOT_HEADERS  L310:_CHANNEL_META_HEADERS  L316:_UNIT_HEADERS  L329:_RANGE_HEADERS  L339:_TERMINAL_HEADERS  L348:_DEVICE_HEADERS  L493:_PLC_COMPLEX_TYPE_RE  L502:_IEC_ADDR_RE …+30</sub>
- **paths.py** (223 ln)
  <sub>L13:DOC_CODE_RE  L14:REV_RE  L15:EMISSAO_RE  L17:SUPPORTED_EXTS  L18:_GENERIC_REV_RE  L22:_GENERIC_REV_STRIP_RE  L26:DEFAULT_INLINE_LIMIT_BYTES  L29:long_path  L41:strip_long_path  L50:sha256_file  L61:parse_doc_metadata  L140:default_db_path  L144:output_limit_bytes  L154:emit_json</sub>
- **quantities.py** (1082 ln) — 42K
  <sub>L48:_HEADER_COL_ALIASES  L58:_to_file_uri  L66:_parse_number  L90:_normalize_unit  L108:_parse_qty_and_unit  L118:_clean_code_token  L146:extract_lc_quantities_from_xlsx  L293:_match_typical_header  L312:_cluster_coords  L327:extract_typical_quantities_from_annots  L441:SUMMARY_QUANT_SHEET_RE  L446:_SYNTH_STOP_WORDS  L449:_ascii_upper  L454:_clean_dim_token  L461:_synthesize_quant_code  L498:extract_quant_xlsx_quantities  L605:aggregate_quantities  L864:_CABLE_TAG_SKIP  L867:_INST_CABLE_CELL_RE  L873:_is_valid_cable_tag  L886:extract_cable_tag_catalog</sub>
- **report.py** (6161 ln) — 306K
  <sub>L57:SEVERITY_ORDER  L58:CRITICAL_DOC_PRIORITY_RE  L61:_norm_doc_code  L65:_chunked  L69:_to_file_uri  L77:_pick_display_tag  L81:_build_doc_title_maps  L140:_resolve_layout_annot_sha  L165:_discover_catalog_path  L199:build_report_model  L832:_compute_rel_prefix  L845:_compute_memorial_rel_path  L862:_strip_abs_paths_for_portable_html  L884:_match_code_strict  L899:_CAD_CONTRAST_LUT  L904:_enhance_cad_crop  L948:_render_evidence_crops  L1834:render_json  L1842:render_markdown  L1936:render_csv  L2081:render_html  L6096:generate_report</sub>
- **schema.py** (319 ln)
  <sub>L284:list_all_verbs  L288:build_help_catalog  L310:get_verb_schema</sub>
- **server.py** (289 ln)
  <sub>L18:is_path_allowed  L35:resolve_report_target  L71:open_native_file  L82:create_report_server  L256:serve_report</sub>
