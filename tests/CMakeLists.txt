# tests/CMakeLists.txt
#
# Fetches Google Test and defines the formulon_unit_tests executable.

include(FetchGoogleTest)

include(GoogleTest)

# Shared test infrastructure (Arena holders, EvalSource wrappers,
# WorkbookBuilder, EXPECT_VALUE_* macros). Declared before the
# individual test executables so they can link against it.
add_subdirectory(util)

set(FORMULON_UNIT_TEST_SOURCES
  unit/expected_test.cpp
  unit/error_test.cpp
  unit/status_macros_test.cpp
  unit/structured_log_test.cpp
  unit/strings_test.cpp
  unit/sheet_name_test.cpp
  unit/sheet_name_comparison_test.cpp
  unit/defined_name_index_test.cpp
  unit/workbook_defined_name_body_test.cpp
  unit/workbook_defined_name_closure_test.cpp
  unit/sheet_name_mention_index_test.cpp
  unit/arena_test.cpp
  unit/value_test.cpp
  unit/value_array_test.cpp
  unit/value_ref_test.cpp
  unit/picture_table_test.cpp
  unit/workbook_picture_table_test.cpp
  unit/sheet_test.cpp
  unit/row_cells_style_runs_test.cpp
  unit/cell_run_fonts_test.cpp
  unit/sheet_clone_test.cpp
  unit/sheet_hyperlinks_test.cpp
  unit/hyperlink_address_test.cpp
  unit/hyperlink_relative_target_test.cpp
  unit/workbook_location_test.cpp
  unit/sheet_copy_names_test.cpp
  unit/sheet_spill_test.cpp
  unit/sheet_spill_cause_test.cpp
  unit/sheet_spill_validation_test.cpp
  unit/sheet_read_range_test.cpp
  unit/sheet_spill_lifetime_test.cpp
  unit/sheet_spill_anchor_query_test.cpp
  unit/sheet_spill_scale_test.cpp
  unit/sheet_cached_text_test.cpp
  unit/sheet_row_rotate_test.cpp
  unit/workbook_row_rotate_test.cpp
  unit/workbook_test.cpp
  unit/workbook_retained_pivot_origin_test.cpp
  unit/workbook_kept_tree_test.cpp
  unit/workbook_auto_calc_test.cpp
  unit/workbook_structural_edit_recalc_scope_test.cpp
  unit/workbook_tables_test.cpp
  unit/workbook_table_flow2b_test.cpp
  unit/workbook_table_header_test.cpp
  unit/workbook_collection_identity_test.cpp
  unit/name_identity_collation_test.cpp
  unit/name_identity_resolver_test.cpp
  unit/eval/collation_prolonged_mark_test.cpp
  unit/workbook_insert_delete_cells_test.cpp
  unit/workbook_cf_grid_end_test.cpp
  unit/workbook_range_move_test.cpp
  unit/picture_consumers_test.cpp
  unit/threaded_comment_ids_test.cpp
  unit/collection_name_formula_fold_test.cpp
  unit/workbook_table_column_rename_test.cpp
  unit/workbook_table_insert_test.cpp
  unit/table_calc_column_test.cpp
  unit/table_totals_sync_test.cpp
  unit/derived_guid_test.cpp
  unit/workbook_external_bind_test.cpp
  unit/auto_filter_eval_test.cpp
  unit/numeric_aggregate_kernels_test.cpp
  unit/auto_filter_model_test.cpp
  unit/validation_eval_test.cpp
  unit/theme_test.cpp
  unit/builtin_style_names_test.cpp
  unit/cell_style_save_plan_test.cpp
  unit/new_workbook_defaults_test.cpp
  unit/color_resolve_test.cpp
  unit/sheet_layout_edit_test.cpp
  unit/insert_format_inheritance_test.cpp
  unit/style_resolve_test.cpp
  unit/num_fmt_locale_test.cpp
  unit/utils/checked_mul_test.cpp
  unit/utils/a1_column_test.cpp
  unit/utils/xsd_bool_test.cpp
  unit/utils/name_syntax_test.cpp
  unit/utils/elementary_math_test.cpp
  unit/utils/budget_charge_test.cpp
  unit/utils/case_map_test.cpp
  unit/utils/date_time_test.cpp
  unit/utils/dense_key_index_test.cpp
  unit/utils/double_format_test.cpp
  unit/utils/double_parse_test.cpp
  unit/utils/heap_budget_test.cpp
  unit/utils/index_sort_test.cpp
  unit/utils/iso_date_test.cpp
  unit/utils/number_text_test.cpp
  unit/utils/rect_iterator_test.cpp
  unit/utils/resource_budget_test.cpp
  unit/utils/thread_launch_test.cpp
  unit/deps/miniz_smoke_test.cpp
  unit/deps/pugixml_smoke_test.cpp
  unit/io/a1_ref_test.cpp
  unit/io/a1_attribute_case_test.cpp
  unit/io/preset_geometry_test.cpp
  unit/io/drawing_guides_test.cpp
  unit/io/cell_parser_test.cpp
  unit/io/called_builtin_name_load_test.cpp
  unit/io/cf_layout_test.cpp
  unit/io/cf_merge_test.cpp
  unit/io/cf_overlay_test.cpp
  unit/io/cf_reader_test.cpp
  unit/io/cf_writer_test.cpp
  unit/io/sparkline_groups_test.cpp
  unit/io/comments_roundtrip_test.cpp
  unit/io/data_validation_roundtrip_test.cpp
  unit/io/defined_names_test.cpp
  unit/io/loaded_builtin_name_fold_test.cpp
  unit/io/load_out_of_memory_test.cpp
  unit/io/save_out_of_memory_test.cpp
  unit/io/xml_out_of_memory_test.cpp
  unit/io/loaded_name_reader_key_test.cpp
  unit/io/dxf_compaction_roundtrip_test.cpp
  unit/io/dxf_order_golden_test.cpp
  unit/io/dxf_border_presence_test.cpp
  unit/io/note_anchor_used_range_test.cpp
  unit/io/cell_style_save_golden_test.cpp
  unit/io/cellxfs_compaction_golden_test.cpp
  unit/io/cellxfs_apply_flags_golden_test.cpp
  unit/io/dxf_save_plan_test.cpp
  unit/io/font_explicit_none_test.cpp
  unit/io/future_functions_test.cpp
  unit/io/hyperlink_roundtrip_test.cpp
  unit/io/stale_roundtrip_test.cpp
  unit/io/cycle_roundtrip_test.cpp
  unit/io/volatile_save_marks_test.cpp
  unit/io/macrosheet_reference_test.cpp
  unit/io/external_link_span_xlsb_test.cpp
  unit/io/corpus_roundtrip_test.cpp
  unit/io/book_location_save_test.cpp
  unit/io/book_location_abspath_test.cpp
  unit/io/merge_roundtrip_test.cpp
  unit/io/num_fmt_astral_test.cpp
  unit/io/num_fmt_narrow_test.cpp
  unit/io/theme_package_test.cpp
  unit/io/scheme_font_names_test.cpp
  unit/io/cell_picture_test.cpp
  unit/io/cell_picture_formula_io_test.cpp
  unit/io/ooxml_feature_defaults_test.cpp
  unit/io/ooxml_reader_test.cpp
  unit/io/ooxml_unknown_kind_test.cpp
  unit/io/ooxml_writer_cell_test.cpp
  unit/io/row_merge_writer_test.cpp
  unit/io/ooxml_xlsm_test.cpp
  unit/io/package_diagnostics_test.cpp
  unit/io/pivot_cache_reader_test.cpp
  unit/io/pivot_cache_writer_test.cpp
  unit/io/pivot_cache_records_fingerprint_test.cpp
  unit/io/pivot_cache_write_plan_test.cpp
  unit/io/pivot_save_items_test.cpp
  unit/io/pivot_show_as_base_save_test.cpp
  unit/io/package_rels_reader_test.cpp
  unit/io/external_relationship_test.cpp
  unit/io/printer_settings_link_test.cpp
  unit/io/relationship_target_test.cpp
  unit/io/pivot_target_reader_test.cpp
  unit/io/pivot_table_reader_test.cpp
  unit/io/pivot_table_reader_corruption_test.cpp
  unit/io/pivot_table_reader_filters_test.cpp
  unit/io/pivot_table_filters_roundtrip_test.cpp
  unit/io/pivot_table_reader_attributes_test.cpp
  unit/io/pivot_table_writer_test.cpp
  unit/io/part_dom_test.cpp
  unit/io/part_graph_test.cpp
  unit/io/color_spec_xml_test.cpp
  unit/io/row_custom_height_test.cpp
  unit/io/threaded_comments_test.cpp
  unit/io/sax_shared_formula_test.cpp
  unit/io/xlsx_shared_formula_group_test.cpp
  unit/io/loaded_row_used_test.cpp
  unit/io/shared_formula_groups_test.cpp
  unit/io/sax_xml_reader_test.cpp
  unit/io/sheet_name_validation_test.cpp
  unit/io/sheet_reader_lexing_parity_test.cpp
  unit/io/phonetic_font_id_range_test.cpp
  unit/io/phonetic_pr_attributes_test.cpp
  unit/io/table_refused_content_load_test.cpp
  unit/io/sheet_reader_cell_metadata_parity_test.cpp
  unit/io/sheet_reader_test.cpp
  unit/io/column_span_normalize_test.cpp
  unit/io/sheet_rels_reuse_test.cpp
  unit/io/sst_reader_test.cpp
  unit/io/cell_text_runs_test.cpp
  unit/io/xlsb/cell_text_runs_xlsb_test.cpp
  unit/io/storage_prefix_container_test.cpp
  unit/io/function_value_trim_ref_storage_test.cpp
  unit/io/styles_reader_test.cpp
  unit/io/styles_writer_test.cpp
  unit/io/tables_reader_test.cpp
  unit/io/workbook_kind_test.cpp
  unit/io/x14_structural_edit_fixture_test.cpp
  unit/io/retained_children_edit_fixture_test.cpp
  unit/io/xml_escape_test.cpp
  unit/io/ooxml_external_link_writer_test.cpp
  unit/io/xml_utils_test.cpp
  unit/io/xsd_double_test.cpp
  unit/io/zip_reader_test.cpp
  unit/io/zip_entry_timestamp_test.cpp
  unit/io/zip_part_writer_limits_test.cpp
  unit/io/format_detect_test.cpp
  unit/io/roundtrip_symmetry_test.cpp
  unit/io/loaded_formula_tree_test.cpp
  unit/io/saved_package_wellformed_test.cpp
  unit/io/pivot_roundtrip_symmetry_test.cpp
  unit/io/sheet_roundtrip_symmetry_test.cpp
  unit/io/xlsb_roundtrip_symmetry_test.cpp
  unit/io/xlsb_roundtrip_defined_names_test.cpp
  unit/io/hidden_workbook_name_test.cpp
  unit/io/let_a1_names_fixture_test.cpp
  unit/io/rich_value_errors_test.cpp
  unit/io/rich_value_preserve_test.cpp
  unit/io/metadata_model_codec_test.cpp
  unit/io/verbatim_rich_vm_read_test.cpp
  unit/io/verbatim_rich_vm_test.cpp
  unit/io/xlsb_roundtrip_numeric_layout_test.cpp
  unit/io/xlsb/book_protection_fixture_test.cpp
  unit/io/xlsb/workbook_fidelity_test.cpp
  unit/io/xlsb/default_row_height_rows_test.cpp
  unit/io/xlsb/row_synced_height_test.cpp
  unit/io/xlsb/hidden_row_height_writer_test.cpp
  unit/io/xlsb/sheet_layout_phonetic_flag_test.cpp
  unit/io/xlsb/defined_name_scope_range_test.cpp
  unit/io/xlsb/defined_name_relative_body_test.cpp
  unit/io/xlsb/data_table_test.cpp
  unit/io/data_table_xml_test.cpp
  unit/workbook_data_table_test.cpp
  unit/workbook_data_table_input_restore_test.cpp
  unit/workbook_array_formula_test.cpp
  unit/io/xlsb/dxf_compaction_xlsb_test.cpp
  unit/io/xlsb/feature_records_test.cpp
  unit/io/xlsb/xlsb_retained_sheet_rename_test.cpp
  unit/io/xlsb/xlsb_deleted_sheet_slot_test.cpp
  unit/io/xlsb/xlsb_dv_ime_mode_test.cpp
  unit/io/xlsb/func_id_fixture_test.cpp
  unit/io/xlsb/func_id_test.cpp
  unit/io/xlsb/workbook_bin_reader_test.cpp
  unit/io/xlsb/ptg_test.cpp
  unit/io/xlsb/ptg_string_surrogate_test.cpp
  unit/io/xlsb/pivot_field_order_count_test.cpp
  unit/io/xlsb/extern_sheet_index_limit_test.cpp
  unit/io/xlsb/external_link_cached_error_test.cpp
  unit/io/xlsb/external_link_refresh_error_test.cpp
  unit/io/xlsb/external_link_unreferenced_test.cpp
  unit/io/xlsb/chartsheet_protection_test.cpp
  unit/io/xlsb/chartsheet_first_page_number_test.cpp
  unit/io/xlsb/extref_dead_sheet_fixture_test.cpp
  unit/io/xlsb/shared_formula_test.cpp
  unit/io/xlsb/path_missing_link_records_test.cpp
  unit/io/prefixed_package_rels_test.cpp
  unit/io/xlsb/writer_external_link_test.cpp
  unit/io/xlsb/reference_operation_wrap_test.cpp
  unit/io/xlsb/chart_link_number_test.cpp
  unit/io/xlsb/ptg_class_fixture_test.cpp
  unit/io/xlsb/ptg_list_flags_test.cpp
  unit/io/xlsb/custom_property_conversion_test.cpp
  unit/io/xlsb/web_publish_conversion_test.cpp
  unit/io/xlsb/xlsb_twin_compare.cpp
  unit/io/xlsb/xlsb_twin_compare_test.cpp
  unit/io/xlsb/cell_watch_conversion_test.cpp
  unit/io/xlsb/data_consolidate_conversion_test.cpp
  unit/io/xlsb/ignored_error_conversion_test.cpp
  unit/io/xlsb/builtin_num_fmt_save_test.cpp
  unit/io/xlsb/styles_field_limit_test.cpp
  unit/io/xlsb/comment_run_limit_test.cpp
  unit/io/xlsb/scenario_conversion_test.cpp
  unit/io/xlsb/xlsb_package_validator_test.cpp
  unit/io/xlsb/xlsb_flag_corpus_test.cpp
  unit/io/xlsb/xlsb_styles_passthrough_test.cpp
  unit/io/xlsb/xlsb_package_consistency_test.cpp
  unit/io/xlsb/xlsb_own_output_test.cpp
  unit/io/xlsb/xlsb_parity_win_corpus_test.cpp
  unit/io/xlsb/xlsb_parity_array_constant_test.cpp
  unit/io/xlsb/xlsb_parity_claims_test.cpp
  unit/io/xlsb/xlsb_placeholder_calc_exp_test.cpp
  unit/io/xlsb/xlsb_name_mem_func_test.cpp
  unit/io/xlsb/xlsb_parity_sheet_records_test.cpp
  unit/io/xlsb/xlsb_parity_font_plan_test.cpp
  unit/io/xlsb/xlsb_parity_print_test.cpp
  unit/io/xlsb/print_fit_values_test.cpp
  unit/io/xlsb/xlsb_parity_autofilter_test.cpp
  unit/io/xlsb/auto_filter_forms_test.cpp
  unit/io/xlsb/xlsb_parity_notes_test.cpp
  unit/io/xlsb/xlsb_parity_tablestyles_test.cpp
  unit/io/xlsb/xlsb_parity_pivot_table_test.cpp
  unit/io/xlsb/xlsb_parity_pivot_formats_test.cpp
  unit/io/xlsb/xlsb_parity_pivot_api_built_test.cpp
  unit/io/xlsb/xlsb_parity_protected_range_test.cpp
  unit/io/xlsb/xlsb_parity_sparkline_test.cpp
  unit/io/xlsb/xlsb_parity_format_test.cpp
  unit/io/xlsb/xlsb_parity_sheet_view_test.cpp
  unit/io/xlsb/ptg_codec_test.cpp
  unit/io/xlsb/ptg_codec_function_classes_test.cpp
  unit/io/xlsb/ptg_codec_scalar_array_test.cpp
  unit/io/xlsb/ptg_codec_udf_call_test.cpp
  unit/io/xlsb/ptg_codec_udf_always_calc_test.cpp
  unit/io/xlsb/ptg_codec_decoder_validation_test.cpp
  unit/io/xlsb/structural_ref_fixture_test.cpp
  unit/io/xlsb/ptg_codec_operator_chain_test.cpp
  unit/io/xlsb/range_chain_fixture_test.cpp
  unit/io/xlsb/formula_whitespace_test.cpp
  unit/io/xlsb/reader_test.cpp
  unit/io/xlsb/reader_formula_test.cpp
  unit/io/xlsb/reader_validation_test.cpp
  unit/io/xlsb/reader_passthrough_test.cpp
  unit/io/xlsb/record_test.cpp
  unit/io/xlsb/record_writer_test.cpp
  unit/io/xlsb/sheet_tail_test.cpp
  unit/io/xlsb/sst_writer_test.cpp
  unit/io/xlsb/writer_test.cpp
  unit/io/xlsb/writer_formula_test.cpp
  unit/io/xlsb/styles_fidelity_test.cpp
  unit/io/xlsb/cell_style_builtin_range_test.cpp
  unit/io/xlsb/writer_layout_test.cpp
  unit/io/xlsb/sheet_view_excel_fixture_test.cpp
  unit/io/xlsb/sheet_fidelity_test.cpp
  unit/io/xlsb/sheet_budget_test.cpp
  unit/io/xlsb/sheet_literal_load_test.cpp
  unit/io/sheet_format_pr_roundtrip_test.cpp
  unit/io/xlsb/writer_metadata_test.cpp
  unit/io/xlsb/rich_value_errors_test.cpp
  unit/io/xlsb/cf_icons_fidelity_test.cpp
  unit/io/xlsb/cf_x14_external_threshold_test.cpp
  unit/io/xlsb/cf_x14_visual_test.cpp
  unit/io/xlsb/sparkline_fidelity_test.cpp
  unit/io/xlsb/table_fidelity_test.cpp
  unit/io/xlsb/pivot_fidelity_test.cpp
  unit/io/xlsb/user_book_view_test.cpp
  unit/io/xlsb/custom_view_records_test.cpp
  unit/io/xlsb/pivot_cache_definition_records_test.cpp
  unit/io/xlsb/pivot_cache_group_records_test.cpp
  unit/io/xlsb/pivot_cache_records_test.cpp
  unit/io/xlsb/pivot_cache_bridge_test.cpp
  unit/io/xlsb/pivot_table_records_test.cpp
  unit/io/xlsb/pivot_table_bridge_test.cpp
  unit/io/xlsb/xlsb_pivot_wiring_test.cpp
  unit/io/xlsb/xlsb_passthrough_listing_test.cpp
  unit/io/xlsb/xlsb_retained_original_test.cpp
  unit/io/xlsb/model_derived_part_test.cpp
  unit/io/xlsb/pivot_sort_scope_test.cpp
  unit/io/xlsb/pivot_line_item_records_test.cpp
  unit/io/xlsb/slicer_fidelity_test.cpp
  unit/io/xlsb/drawing_record_test.cpp
  unit/io/xlsb/drawing_write_test.cpp
  unit/io/xlsb/drawing_roundtrip_test.cpp
  unit/io/xlsb_fidelity_test.cpp
  unit/io/xlsb_phonetic_test.cpp
  unit/io/external_link_fixture_test.cpp
  unit/io/external_link_fixture_targets_test.cpp
  unit/io/external_link_fixture_windows_test.cpp
  unit/io/cf_dv_external_link_test.cpp
  unit/io/xlsb/external_table_ptg_list_test.cpp
  unit/io/xlsb_pivot_fixture_test.cpp
  unit/io/xlsb_retained_part_staleness_test.cpp
  unit/io/xlsb_reader_contract_test.cpp
  unit/io/ooxml_output_contract_test.cpp
  unit/io/spill_phantom_fixture_test.cpp
  unit/parser/tokenizer_test.cpp
  unit/parser/tokenizer_malformed_utf8_test.cpp
  unit/parser/local_sheet_qualifier_test.cpp
  unit/parser/sheet_quoting_test.cpp
  unit/parser/external_ref_parse_test.cpp
  unit/parser/external_structured_ref_test.cpp
  unit/parser/external_book_spelling_test.cpp
  unit/parser/literal_spelling_test.cpp
  unit/parser/ast_test.cpp
  unit/parser/ast_dump_test.cpp
  unit/parser/ast_format_r1c1_test.cpp
  unit/parser/ast_format_test.cpp
  unit/parser/cell_shaped_names_test.cpp
  unit/parser/ast_shift_test.cpp
  unit/parser/parser_test.cpp
  unit/parser/parser_error_test.cpp
  unit/parser/parse_diagnostics_test.cpp
  unit/parser/parser_recovery_sync_test.cpp
  unit/parser/operator_chain_test.cpp
  unit/parser/range_chain_test.cpp
  unit/parser/let_test.cpp
  unit/parser/ref_transforms_test.cpp
  unit/parser/row_rotation_measured_test.cpp
  unit/parser/structured_ref_spelling_test.cpp
  unit/parser/sheet_copy_transform_test.cpp
  unit/eval/jp_kana_table_test.cpp
  unit/eval/tree_walker_test.cpp
  unit/eval/defined_name_relative_test.cpp
  unit/eval/defined_name_resolve_test.cpp
  unit/eval/external_ref_eval_test.cpp
  unit/eval/host_functions_test.cpp
  unit/eval/host_function_eval_test.cpp
  unit/eval/host_function_async_test.cpp
  unit/eval/local_sheet_qualifier_eval_test.cpp
  unit/eval/formula_entry_refusal_test.cpp
  unit/eval/formula_entry_invalid_utf8_test.cpp
  unit/eval/eval_sweep_batch_test.cpp
  unit/eval/scalar_ops_test.cpp
  unit/eval/x87_arith_test.cpp
  unit/eval/eval_context_test.cpp
  unit/eval/financial_date_array_lift_test.cpp
  unit/eval/security_dates_1904_test.cpp
  unit/eval/coupon_calendar_floor_test.cpp
  unit/eval/mode_blank_reference_test.cpp
  unit/eval/code_lenb_array_lift_test.cpp
  unit/eval/weeknum_array_lift_test.cpp
  unit/eval/formula_profile_test.cpp
  unit/eval/excel_locale_test.cpp
  unit/eval/locale_text_test.cpp
  unit/eval/text_number_range_test.cpp
  unit/eval/numbervalue_rules_test.cpp
  unit/eval/format_localize_test.cpp
  unit/eval/formula_localize_map_test.cpp
  unit/eval/formula_localize_test.cpp
  unit/eval/formula_localize_r1c1_test.cpp
  unit/eval/dbcs_table_test.cpp
  unit/eval/references_locale_test.cpp
  unit/eval/eval_profile_scope_test.cpp
  unit/eval/eval_recursion_depth_test.cpp
  unit/eval/eval_state_test.cpp
  unit/eval/dep_graph_test.cpp
  unit/eval/range_dep_index_test.cpp
  unit/eval/range_membership_test.cpp
  unit/eval/dep_extractor_test.cpp
  unit/eval/operator_chain_eval_test.cpp
  unit/eval/range_chain_eval_test.cpp
  unit/eval/dep_extractor_names_test.cpp
  unit/eval/dep_extractor_structured_refs_test.cpp
  unit/eval/dep_extractor_3d_dynamic_test.cpp
  unit/eval/dep_extractor_intersection_test.cpp
  unit/eval/dynamic_reference_deps_test.cpp
  unit/eval/lambda_resolver_recalc_test.cpp
  unit/eval/recalc_computed_reads_test.cpp
  unit/eval/recalc_edge_coverage_test.cpp
  unit/eval/dirty_set_test.cpp
  unit/eval/iterative_progress_test.cpp
  unit/eval/iterative_solver_test.cpp
  unit/eval/partial_recalc_lifted_lookup_test.cpp
  unit/eval/partial_recalc_test.cpp
  unit/eval/loaded_spill_recalc_test.cpp
  unit/eval/partial_recalc_spill_shrink_test.cpp
  unit/eval/recalc_engine_test.cpp
  unit/eval/recalc_out_of_memory_test.cpp
  unit/eval/recalc_volatile_reads_test.cpp
  unit/eval/structural_rekey_test.cpp
  unit/eval/structural_edit_shape_test.cpp
  unit/eval/cell_evaluator_test.cpp
  unit/eval/error_detail_test.cpp
  unit/eval/display_text_test.cpp
  unit/eval/builtins_subtotal_filter_hidden_test.cpp
  unit/eval/volatile_read_marks_test.cpp
  unit/eval/volatile_tracker_test.cpp
  unit/eval/cross_sheet_test.cpp
  unit/eval/referenced_formula_cell_test.cpp
  unit/eval/utf8_length_test.cpp
  unit/eval/function_registry_test.cpp
  unit/eval/builtin_names_test.cpp
  unit/eval/lazy_table_columns_test.cpp
  unit/eval/reference_deref_test.cpp
  unit/eval/builtins_test.cpp
  unit/eval/builtins_logical_test.cpp
  unit/eval/builtins_floor_ceiling_test.cpp
  unit/eval/builtins_math_test.cpp
  unit/eval/builtins_math2_test.cpp
  unit/eval/builtins_math3_test.cpp
  unit/eval/builtins_math4_test.cpp
  unit/eval/builtins_text_test.cpp
  unit/eval/builtins_text2_test.cpp
  unit/eval/builtins_bahttext_test.cpp
  unit/eval/builtins_numberstring_test.cpp
  unit/eval/builtins_textb_test.cpp
  unit/eval/compatibility_version_eval_test.cpp
  unit/io/compatibility_version_io_test.cpp
  unit/io/calc_properties_io_test.cpp
  unit/eval/builtins_text3_test.cpp
  unit/eval/builtins_width_test.cpp
  unit/eval/text_format_number_test.cpp
  unit/eval/stored_date_comma_test.cpp
  unit/eval/text_format_rounding_test.cpp
  unit/eval/text_format_date_test.cpp
  unit/eval/value_numbervalue_test.cpp
  unit/eval/builtins_info_test.cpp
  unit/eval/builtins_info_extra_test.cpp
  unit/eval/info_lazy_test.cpp
  unit/eval/formula_entry_r1c1_test.cpp
  unit/eval/phonetic_lazy_test.cpp
  unit/eval/getpivotdata_lazy_test.cpp
  unit/eval/pivot_formula_test.cpp
  unit/eval/picture_value_test.cpp
  unit/eval/builtins_count_test.cpp
  unit/eval/builtins_shape_test.cpp
  unit/eval/array_alloc_test.cpp
  unit/eval/aggregate_filter_storage_test.cpp
  unit/eval/array_producer_test.cpp
  unit/eval/builtins_row_column_array_test.cpp
  unit/eval/sumproduct_array_test.cpp
  unit/eval/eval_spill_dispatch_test.cpp
  unit/eval/eval_context_spill_read_test.cpp
  unit/eval/spill_committer_test.cpp
  unit/eval/whole_axis_spill_test.cpp
  unit/eval/bounded_range_spill_test.cpp
  unit/eval/tail_array_test.cpp
  unit/eval/broadcast_tail_test.cpp
  unit/eval/whole_axis_shape_test.cpp
  unit/eval/whole_axis_names_test.cpp
  unit/eval/whole_axis_reduce_test.cpp
  unit/eval/sumproduct_error_order_test.cpp
  unit/eval/array_error_order_test.cpp
  unit/eval/countblank_countif_tail_test.cpp
  unit/eval/external_range_cap_test.cpp
  unit/eval/position_only_intersection_test.cpp
  unit/eval/formula_read_intersection_test.cpp
  unit/eval/isref_intersection_test.cpp
  unit/eval/builtins_stats_test.cpp
  unit/eval/builtins_subtotal_test.cpp
  unit/eval/builtins_aggregate_fn_test.cpp
  unit/eval/builtins_stats_exc_test.cpp
  unit/eval/builtins_stats_a_test.cpp
  unit/eval/builtins_descriptive_stats_test.cpp
  unit/eval/builtins_distributions_test.cpp
  unit/eval/builtins_distributions_beta_gamma_test.cpp
  unit/eval/builtins_distributions_tail_test.cpp
  unit/eval/builtins_chisq_test.cpp
  unit/eval/builtins_t_test.cpp
  unit/eval/builtins_f_test.cpp
  unit/eval/stats/special_functions_test.cpp
  unit/eval/stats/incomplete_gamma_test.cpp
  unit/eval/stats/incomplete_beta_excel_test.cpp
  unit/eval/stats/inverse_distributions_test.cpp
  unit/eval/stats/hypothesis_tests_test.cpp
  unit/eval/coerce_test.cpp
  unit/eval/criteria_test.cpp
  unit/eval/error_argument_order_test.cpp
  unit/eval/criteria_error_text_test.cpp
  unit/eval/criteria_wildcard_collation_test.cpp
  unit/eval/dfunc_empty_criterion_test.cpp
  unit/eval/sumif_range_resize_test.cpp
  unit/eval/collation_test.cpp
  unit/eval/collation_classes_test.cpp
  unit/eval/wildcard_test.cpp
  unit/eval/jp_fold_test.cpp
  unit/eval/builtins_countif_test.cpp
  unit/eval/builtins_database_test.cpp
  unit/eval/builtins_groupby_test.cpp
  unit/eval/builtins_pivotby_test.cpp
  unit/eval/builtins_pivotby_multicol_test.cpp
  unit/eval/builtins_pivotby_aggregators_test.cpp
  unit/eval/builtins_pivotby_nested_totals_test.cpp
  unit/eval/builtins_ifs_test.cpp
  unit/eval/builtins_lookup_test.cpp
  unit/eval/builtins_lookup_index_test.cpp
  unit/eval/builtins_lookup_choose_test.cpp
  unit/eval/builtins_implicit_intersection_test.cpp
  unit/eval/atp_reference_args_test.cpp
  unit/eval/builtins_references_test.cpp
  unit/eval/builtins_references_indirect_test.cpp
  unit/eval/builtins_references_offset_test.cpp
  unit/eval/builtins_references_endpoints_test.cpp
  unit/eval/reference_lazy_test.cpp
  unit/eval/builtins_vlookup_test.cpp
  unit/eval/vlookup_array_index_test.cpp
  unit/eval/builtins_xlookup_test.cpp
  unit/eval/lookup_blank_value_test.cpp
  unit/eval/xmatch_mode_range_test.cpp
  unit/eval/address_sheet_quoting_test.cpp
  unit/eval/approximate_match_error_candidate_test.cpp
  unit/eval/this_row_table_reference_sheet_test.cpp
  unit/eval/bessel_order_cap_test.cpp
  unit/eval/builtins_time_parts_1904_test.cpp
  unit/eval/closed_form_values_test.cpp
  unit/eval/subnormal_flush_rules_test.cpp
  unit/eval/xirr_search_test.cpp
  unit/eval/builtins_datetime_test.cpp
  unit/eval/builtins_datetime_1904_test.cpp
  unit/eval/builtins_datetime_calendar_test.cpp
  unit/eval/builtins_datetime_clock_test.cpp
  unit/eval/builtins_datetime_months_test.cpp
  unit/eval/builtins_datevalue_timevalue_test.cpp
  unit/eval/date_time_1904_test.cpp
  unit/eval/builtins_financial_test.cpp
  unit/eval/builtins_financial_payments_test.cpp
  unit/eval/builtins_financial_depreciation_test.cpp
  unit/eval/builtins_financial2_test.cpp
  unit/eval/builtins_financial_rates_test.cpp
  unit/eval/builtins_financial_coupon_test.cpp
  unit/eval/builtins_financial_accrual_test.cpp
  unit/eval/builtins_financial_bond_simple_test.cpp
  unit/eval/builtins_financial_duration_test.cpp
  unit/eval/builtins_financial_oddf_test.cpp
  unit/eval/builtins_financial_oddl_test.cpp
  unit/eval/builtins_financial_price_test.cpp
  unit/eval/builtins_financial_yield_test.cpp
  unit/eval/builtins_forecast_ets_test.cpp
  unit/eval/builtins_regression_test.cpp
  unit/eval/builtins_hypothesis_test.cpp
  unit/eval/builtins_sumsq_test.cpp
  unit/eval/builtins_percentof_test.cpp
  unit/eval/builtins_sumx_test.cpp
  unit/eval/builtins_series_sum_test.cpp
  unit/eval/builtins_rank_test.cpp
  unit/eval/lazy_range_arg_shapes_test.cpp
  unit/eval/builtins_regex_test.cpp
  unit/eval/builtins_distributions_ext2_test.cpp
  unit/eval/binom_inv_trials_range_test.cpp
  unit/eval/builtins_math5_test.cpp
  unit/eval/text_ops_test.cpp
  unit/eval/let_test.cpp
  unit/eval/lambda_test.cpp
  unit/eval/function_value_trim_ref_eval_test.cpp
  unit/eval/lambda_format_test.cpp
  unit/eval/lambda_helpers_test.cpp
  unit/eval/lambda_helpers_calc_subtype_test.cpp
  unit/eval/builtins_misc_test.cpp
  unit/eval/builtins_rand_test.cpp
  unit/eval/builtins_engineering_test.cpp
  unit/eval/builtins_engineering_convert_test.cpp
  unit/eval/builtins_engineering_special_test.cpp
  unit/eval/builtins_complex_test.cpp
  unit/eval/builtins_cumulative_span_cap_test.cpp
  unit/eval/builtins_web_test.cpp
  unit/eval/builtins_cube_test.cpp
  unit/eval/builtins_xirr_xnpv_test.cpp
  unit/eval/builtins_service_stubs_test.cpp
  unit/eval/cell_eval_test.cpp
  unit/eval/cell_location_test.cpp
  unit/eval/builtins/dynamic_array_test.cpp
  unit/eval/spill_ref_eval_test.cpp
  unit/eval/filter_eval_test.cpp
  unit/eval/unique_eval_test.cpp
  unit/eval/sort_eval_test.cpp
  unit/eval/sortby_eval_test.cpp
  unit/eval/stack_eval_test.cpp
  unit/eval/choose_axis_eval_test.cpp
  unit/eval/take_drop_eval_test.cpp
  unit/eval/array_reshape_eval_test.cpp
  unit/eval/matrix_ops_eval_test.cpp
  unit/eval/frequency_eval_test.cpp
  unit/eval/linest_eval_test.cpp
  unit/eval/trend_eval_test.cpp
  unit/eval/logest_growth_eval_test.cpp
  unit/eval/textsplit_eval_test.cpp
  unit/eval/trimrange_eval_test.cpp
  unit/parser/spill_ref_test.cpp
  unit/parser/trim_ref_parse_test.cpp
  unit/parser/structured_ref_test.cpp
  unit/eval/structured_ref_eval_test.cpp
  unit/pivot/pivot_evaluator_aggregation_test.cpp
  unit/pivot/pivot_field_patch_test.cpp
  unit/pivot/pivot_evaluator_filter_test.cpp
  unit/pivot/pivot_evaluator_grouping_test.cpp
  unit/pivot/pivot_evaluator_ordering_test.cpp
  unit/pivot/pivot_evaluator_totals_test.cpp
  unit/pivot/pivot_sum_snap_test.cpp
  unit/pivot/pivot_aggregation_totals_test.cpp
  unit/pivot/pivot_locale_test.cpp
  unit/pivot/pivot_filter_date_test.cpp
  unit/pivot/pivot_filter_label_test.cpp
  unit/pivot/pivot_filter_page_test.cpp
  unit/pivot/pivot_filter_value_test.cpp
  unit/pivot/pivot_layout_axes_test.cpp
  unit/pivot/pivot_layout_page_test.cpp
  unit/pivot/pivot_layout_subtotals_test.cpp
  unit/pivot/field_grouping_test.cpp
  unit/pivot/item_value_order_test.cpp
  unit/pivot/numeric_group_test.cpp
  unit/pivot/pivot_layout_options_test.cpp
  unit/pivot/pivot_line_items_test.cpp
  unit/pivot/pivot_show_details_test.cpp
  unit/pivot/pivot_item_number_format_test.cpp
  unit/pivot/pivot_calculated_test.cpp
  unit/pivot/pivot_blocked_test.cpp
  unit/pivot/pivot_refresh_test.cpp
  unit/pivot/pivot_format_remap_test.cpp
  unit/pivot/pivot_show_values_as_test.cpp
  unit/pivot/pivot_empty_item_label_test.cpp
  unit/pivot/pivot_types_test.cpp
  unit/cf/cf_authoring_test.cpp
  unit/cf/cf_evaluator_test.cpp
  unit/cf/cf_theme_color_test.cpp
  unit/cf/cf_whole_axis_test.cpp
  unit/cf/cf_evaluator_context_test.cpp
  unit/cf/cf_evaluator_population_test.cpp
  unit/cf/cf_evaluator_range_test.cpp
  unit/cf/cf_types_test.cpp
  unit/cf/scale_evaluator_test.cpp
  unit/print/page_setup_test.cpp
  unit/print/print_area_test.cpp
  unit/print/pagination_detail_test.cpp
  unit/print/pagination_test.cpp
  unit/print/mac_print_breaks_test.cpp
  unit/print/sheet_geometry_test.cpp
  unit/font_metrics_test.cpp
  unit/drawing/drawing_color_test.cpp
  unit/drawing/drawing_xml_test.cpp
  unit/drawing/image_header_test.cpp
  unit/drawing/drawing_clone_test.cpp
  unit/drawing/connector_route_test.cpp
  unit/drawing/drawing_edit_test.cpp
  unit/drawing/drawing_edit_placement_test.cpp
  unit/drawing/drawing_edit_kinds_test.cpp
  unit/drawing/drawing_names_test.cpp
  unit/drawing/drawing_snapshot_test.cpp
  unit/drawing/shape_insert_defaults_test.cpp
  unit/drawing/shape_text_body_test.cpp
  unit/drawing/shape_effective_style_test.cpp
  unit/chart/chart_model_test.cpp
  unit/chart/chart_xml_test.cpp
  unit/chart/chart_ref_test.cpp
  unit/chart/chart_source_test.cpp
  unit/chart/chart_template_test.cpp
  unit/chart/chart_data_test.cpp
  unit/chart/chart_data_gather_test.cpp
  unit/chart/chart_structural_test.cpp
  unit/chart/chart_cache_test.cpp
  unit/chart/chart_edit_test.cpp
  unit/chart/chart_filter_budget_test.cpp
  unit/chart/chart_series_index_range_test.cpp
  unit/chart/chart_series_format_edit_test.cpp
  unit/chart/chart_source_edit_test.cpp
  unit/chart/chart_type_change_test.cpp
  unit/chart/chart_patch_keys_test.cpp
  unit/chart/chart_save_test.cpp
  unit/registry_catalog_test.cpp
)

add_executable(formulon_unit_tests ${FORMULON_UNIT_TEST_SOURCES})

target_link_libraries(formulon_unit_tests
  PRIVATE
    formulon_static
    formulon_test_util
    gtest_main
)

target_include_directories(formulon_unit_tests
  PRIVATE
    ${CMAKE_SOURCE_DIR}/src
    ${CMAKE_CURRENT_SOURCE_DIR}/unit/eval
)

formulon_apply_warnings(formulon_unit_tests)

# Drift-detection catalog path for tests/unit/registry_catalog_test.cpp.
# The test opens this file at runtime and asserts that every registered /
# lazy-dispatched function name appears in it.
target_compile_definitions(formulon_unit_tests
  PRIVATE
    FORMULON_CATALOG_PATH="${CMAKE_SOURCE_DIR}/tools/catalog/functions.txt"
    # Root of the test fixture tree; read at runtime by the read<->write
    # symmetry tests (tests/unit/io/roundtrip_symmetry_test.cpp) to load real
    # Excel-produced packages under tests/fixtures/.
    FORMULON_FIXTURES_DIR="${CMAKE_SOURCE_DIR}/tests/fixtures"
    # Excel collation tables and probe fixtures read by tests/unit/eval/collation_test.cpp.
    FORMULON_COLLATION_DATA_DIR="${CMAKE_SOURCE_DIR}/tools/collation/data"
)

# `gtest_discover_tests` runs after the build, so a single case cannot be
# labelled with `set_property(TEST ...)`; a case that belongs in SLOW is
# instead discovered by its own filtered call. A derived whole-axis array
# past the 10M-element ceiling streams every element, about 9 s in a Debug
# build.
# Listing the coverage-instrumented binary overran the 5 s default on CI.
set(_FORMULON_SLOW_UNIT_CASES "WholeAxisShape.ReducersStreamADerivedWholeAxisPastTheArrayCeiling")
gtest_discover_tests(formulon_unit_tests DISCOVERY_TIMEOUT 120 TEST_FILTER "-${_FORMULON_SLOW_UNIT_CASES}")
gtest_discover_tests(formulon_unit_tests
  DISCOVERY_TIMEOUT 120
  TEST_FILTER "${_FORMULON_SLOW_UNIT_CASES}"
  PROPERTIES LABELS "SLOW"
)

# The Python checks below and the oracle configure in tests/oracle run one
# interpreter: the oracle venv once `make oracle-setup` has created it, else
# the host's Python 3. They read the committed YAML registries, so a host
# without PyYAML stops here rather than registering fewer tests. A build that
# needs no tests configures with -DFM_BUILD_TESTING=OFF.
set(FORMULON_TEST_PYTHON "${CMAKE_SOURCE_DIR}/tools/oracle/.venv/bin/python3")
if(NOT EXISTS "${FORMULON_TEST_PYTHON}")
  find_package(Python3 COMPONENTS Interpreter)
  if(NOT Python3_Interpreter_FOUND)
    message(FATAL_ERROR "The tests need Python 3 with PyYAML; none was found. "
                        "Run `make oracle-setup`, or configure with -DFM_BUILD_TESTING=OFF.")
  endif()
  set(FORMULON_TEST_PYTHON "${Python3_EXECUTABLE}")
endif()
execute_process(
  COMMAND ${FORMULON_TEST_PYTHON} -c "import yaml"
  RESULT_VARIABLE _test_python_yaml_rc
  ERROR_VARIABLE _test_python_yaml_err
)
if(NOT _test_python_yaml_rc EQUAL 0)
  message(FATAL_ERROR "The tests need PyYAML in ${FORMULON_TEST_PYTHON}:\n${_test_python_yaml_err}"
                      "Run `make oracle-setup`, install python3-yaml, or configure with -DFM_BUILD_TESTING=OFF.")
endif()

# Behavior-vocabulary drift check. Parallel to RegistryCatalog.AllRegisteredInCatalog
# but for function sub-behaviors (format codes, era strings, locale separators).
add_test(
  NAME BehaviorDrift
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/catalog/behaviors.py --check
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
add_test(
  NAME FunctionAvailabilityDrift
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/catalog/status.py --check-c-api-availability
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# Snapshot test for the binding codegen. Keep the discovery pattern
# explicit: the JIS generator has its own CTest entry below, so a broad
# `*_test.py` pattern would register that check twice.
add_test(
  NAME BindingCodegenDrift
  COMMAND ${FORMULON_TEST_PYTHON} -m unittest discover -s
          ${CMAKE_SOURCE_DIR}/tests/codegen -p "binding_manifest_test.py"
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# The DBCS and Mac Thai code-page tables are generated by a deterministic
# Python renderer. Run the explicit unittest file so CTest covers both the
# tracked outputs and the temporary drift/missing-fixture negative checks;
# the standalone generator `--check` is intentionally not registered separately.
add_test(
  NAME DbcsTableDrift
  COMMAND ${FORMULON_TEST_PYTHON} -m unittest
          tests/codegen/dbcs_generated_test.py
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# Embedded numeric tables recomputed from their definitions in exact
# arithmetic (stdlib only).
add_test(
  NAME ConstantTableDrift
  COMMAND ${FORMULON_TEST_PYTHON} -m unittest
          tests/codegen/constant_tables_test.py
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
add_test(
  NAME CollationTableDrift
  COMMAND ${FORMULON_TEST_PYTHON} -m unittest
          tests/codegen/collation_generated_test.py
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# Regenerating every collation table takes ~12 s, over a third of the
# fast-tier timeout.
set_tests_properties(CollationTableDrift PROPERTIES LABELS "SLOW")
add_test(
  NAME LocaleFunctionNamesDrift
  COMMAND ${FORMULON_TEST_PYTHON} -m unittest
          tests/codegen/locale_function_names_generated_test.py
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# Marked SLOW because the YAML-vocabulary scan reads the whole behaviour
# corpus and is the single largest non-oracle test (~1 s in release).
# Behaviour drift is checked by `make test-slow` and CI's nightly tier
# rather than the fast-loop gate.
set_tests_properties(BehaviorDrift PROPERTIES LABELS "SLOW")

# Manual-sync file drift guards: cross-checks the C-ABI export list, the
# WASM/N-API `.d.ts` surfaces, and a README method-count blurb against
# what is actually registered in the source. Pure static regex analysis
# (no build artifacts, no network), so it stays in the fast-loop gate.
function(formulon_add_binding_drift_test name selector)
  add_test(
    NAME ${name}
    COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/dev/check_binding_drift.py ${selector}
    WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
  )
endfunction()

formulon_add_binding_drift_test(binding_drift_python_exports python-exports)
formulon_add_binding_drift_test(binding_drift_python_struct_layouts python-struct-layouts)
# The two checks that cross the ABI boundary for functions rather than for
# struct layouts: what the Python binding calls, against what the C header
# declares. Everything else here compares two hand-maintained descriptions.
formulon_add_binding_drift_test(binding_drift_python_call_signatures python-call-signatures)
formulon_add_binding_drift_test(binding_drift_python_inline_structs python-inline-structs)
formulon_add_binding_drift_test(binding_drift_dts_wasm dts-wasm)
formulon_add_binding_drift_test(binding_drift_dts_node dts-node)
# The two `dts-*` checks above compare method names only. These compare
# what the two surfaces say about shapes: the return type of every shared
# method, the field set of every shared record type, and the presence and
# source text of the helpers that have no native entry point behind them
# and so exist once per package.
formulon_add_binding_drift_test(binding_drift_dts_shared_shapes dts-shared-shapes)
formulon_add_binding_drift_test(binding_drift_pure_js_helpers pure-js-helpers)
formulon_add_binding_drift_test(binding_drift_readme_counts readme-counts)
formulon_add_binding_drift_test(binding_drift_readme_facts readme-facts)
formulon_add_binding_drift_test(binding_drift_readme_identifiers readme-identifiers)
formulon_add_binding_drift_test(binding_drift_dts_enums dts-enums)
formulon_add_binding_drift_test(binding_drift_py_enums py-enums)
formulon_add_binding_drift_test(binding_drift_style_record_fields style-record-fields)
formulon_add_binding_drift_test(binding_drift_engine_messages engine-messages)
formulon_add_binding_drift_test(binding_drift_tristate_reads tristate-reads)
# `staged-dist` is not registered here: it compares the gitignored
# npm-native `dist/` with its sources, which only means something right
# after staging, so `make node-package` and the bundling job run it there.
# The released C ABI surface is still declared, or its loss is on the
# ledger. This is the only artifact that notices a deleted or renamed base
# entry point: five of the eight base/`_ex` families have no in-repo caller,
# so the C API tests recompile against the new header and pass while a
# consumer built against the release loses the symbol at link time.
formulon_add_binding_drift_test(binding_drift_abi_baseline abi-baseline)
# The numeric status codes the C header's doc comments print beside an
# enumerator name, against src/utils/error.h. `fm_status_t` is a bare
# `int32_t`, so a binding author comparing against a stale number never
# matches, and mis-classifies whatever code holds that value instead.
formulon_add_binding_drift_test(binding_drift_header_error_codes header-error-codes)
# Public API naming and shape conventions against the per-surface baseline
# in tools/dev/api_convention_baseline/: a new violation fails, and so does
# a baseline line that no longer matches one, so the baseline only shrinks.
formulon_add_binding_drift_test(binding_drift_api_conventions api-conventions)
# Parse-error codes: every ParseErrorCode maps to one status code, and the
# tables each binding carries agree with src/parser/parse_status.h.
formulon_add_binding_drift_test(binding_drift_parse_error_codes parse-error-codes)
formulon_add_binding_drift_test(binding_drift_error_codes error-codes)
# The JS test modules import only names their support modules export; the
# npm suites run outside the per-commit gate, so this stands in for them.
formulon_add_binding_drift_test(binding_drift_test_imports test-imports)
# Every sheet-scope C entry refuses exactly the sheet kinds its `sheet_kinds` ledger value excludes.
formulon_add_binding_drift_test(binding_drift_sheet_kind_guard sheet-kind-guard)
# Every C entry taking `wb` refuses a NULL `wb` first among its NULL-pointer refusals, and by name.
formulon_add_binding_drift_test(binding_drift_wb_first wb-first)
formulon_add_binding_drift_test(binding_drift_refusal_paths refusal-paths)
# A positional argument that must be an array is registered with the array mask, not the object mask.
formulon_add_binding_drift_test(binding_drift_positional_kinds positional-kinds)
# A patch reader is used only on a `_patch_t`, and a `_patch_t` is read only through one.
formulon_add_binding_drift_test(binding_drift_patch_reads patch-reads)
# A required field of a whole input record refuses null in every binding; the case table is current.
formulon_add_binding_drift_test(binding_drift_required_fields required-fields)
# A WASM reader that takes its parent path names each field it reads under that path.
formulon_add_binding_drift_test(binding_drift_field_paths field-paths)
# Each key a facade patch table names for a method is a key of that method's patch type.
formulon_add_binding_drift_test(binding_drift_facade_patch_keys facade-patch-keys)
# The keys a patch type and its Python update keywords admit null on are the ledger's `clearable:` list.
formulon_add_binding_drift_test(binding_drift_patch_nullability patch-nullability)
# A native-addon spec reader outlives every record that points at the strings it owns.
formulon_add_binding_drift_test(binding_drift_reader_lifetime reader-lifetime)
# staged-dist has no ctest: a staged dist/ goes stale as the sources move, so it runs right after staging (make node-package).
add_test(
  NAME ApiRequiredFieldCases
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/api/gen_required_field_cases.py --check
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# Each hand-written facade null gate reads the same keys as the ledger's `clearable:` tables.
formulon_add_binding_drift_test(binding_drift_facade_null_gates facade-null-gates)
# The name ledger is well-formed: unique names, known surfaces, `was` chains.
add_test(
  NAME ApiNamesValidate
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/api/validate_names.py
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# The shared case tables under tools/api/ are well-formed, and the
# round-trip cases are current against the ledger.
add_test(
  NAME ApiCaseTables
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/api/check_case_tables.py
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# The upgrade guide's migration table is what the ledger generates.
add_test(
  NAME ApiMigrationTableDrift
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/api/gen_migration_table.py --check
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# Every renamed record keeps its field set against HEAD; loading the whole
# ledger also catches a rename entry the rewriter cannot apply.
add_test(
  NAME ApiRenamesCheckFields
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/api/apply_renames.py --check-fields
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# No released former name survives anywhere in the tree.
add_test(
  NAME ApiRenamesCheck
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/api/apply_renames.py --check
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
set_tests_properties(ApiRenamesCheck PROPERTIES LABELS "SLOW")
# The CHANGELOG and the upgrade guide name only current or previous-release
# identifiers; the unit tests include the check over the repository's files.
add_test(
  NAME ApiChangelogIdentifiers
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/api/check_changelog_identifiers_test.py
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# The Python binding builds every argument message through _argument_message and names
# every string argument it marshals; the unit tests include the check over the package.
add_test(
  NAME ApiPythonMessages
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/api/check_python_messages_test.py
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
set_tests_properties(ApiPythonMessages PROPERTIES LABELS "Api")
# Every `<Class>.<method>` label in the binding sources names the public class that
# owns the method; the unit tests include the check over the repository.
add_test(
  NAME ApiLabelClasses
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/api/check_label_classes_test.py
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
set_tests_properties(ApiLabelClasses PROPERTIES LABELS "Api")
# The upgrade guide names every C ABI break the last published release's
# consumers can meet; the unit tests include the check over the repository.
add_test(
  NAME ApiUpgradeGuideAbi
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/api/check_upgrade_guide_abi_test.py
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
set_tests_properties(ApiUpgradeGuideAbi PROPERTIES LABELS "Api")
# The released C ABI baseline is the newest published release.
add_test(
  NAME ApiAbiBaselineRelease
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/api/check_abi_baseline_release_test.py
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
set_tests_properties(ApiAbiBaselineRelease PROPERTIES LABELS "Api")
# The propagated rich-value table and its test rows are what the measured sweep generates.
add_test(
  NAME RichValueErrorIftabDrift
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/catalog/gen_rich_value_iftab.py --check
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# Every field of every public record carries its own doc comment on all
# three surfaces: the declaration files, the Python dataclasses and the C
# header's structs.
add_test(
  NAME ApiFieldDocs
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/api/check_field_docs.py
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
set_tests_properties(ApiFieldDocs PROPERTIES LABELS "Api")
add_test(
  NAME ApiRoundtripCasesDrift
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/api/gen_roundtrip_cases.py --check
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# The FM_STRUCT_INIT rewriter used to migrate C ABI record initialisers.
add_test(
  NAME StructInitRewriteTests
  COMMAND ${FORMULON_TEST_PYTHON} -m unittest tools.dev.struct_init_rewrite_test
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# The facade-table generator emits the ooxml namespace and record-range
# tables from the name ledger.
add_test(
  NAME FacadeTablesAdoptionTests
  COMMAND ${FORMULON_TEST_PYTHON} -m unittest tools.codegen.gen_facade_tables_adoption_test
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# An `ooxml` op is keyed under its WorkbookOoxml / SheetOoxml class in every
# generated table, with no fallback to Workbook / Sheet.
add_test(
  NAME FacadeTablesOwnerTests
  COMMAND ${FORMULON_TEST_PYTHON} -m unittest tools.codegen.gen_facade_tables_owner_test
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# The argument-message tables: parameter names, record parameters, read-only keys and the
# declared raw parameter names of the calls whose raw layout is not the signature.
add_test(
  NAME FacadeTablesMessagesTests
  COMMAND ${FORMULON_TEST_PYTHON} -m unittest tools.codegen.gen_facade_tables_messages_test
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# The status-code tables generated from src/utils/error.h are current:
# formulon_status.h, binding_status.h, the JS table and declarations, and
# the Python StatusCode module.
add_test(
  NAME BindingStatusCodegenDrift
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/codegen/gen_status_codes.py --check
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# src/wasm/formulon.d.ts and packages/npm-native/index.d.ts are untracked:
# assemble_dts.py writes them from src/wasm/dts/ and
# packages/npm-native/dts-delta.d.ts. Every test reading them requires the
# `dts` fixture (set below the last of them).
add_test(
  NAME DtsAssemble
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/codegen/assemble_dts.py
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
set_tests_properties(DtsAssemble PROPERTIES FIXTURES_SETUP dts)
# The Workbook / Sheet facade tables in packages/npm/common.mjs and
# packages/python/formulon/_sheet.py, and the addon's sheet-scope name list,
# are the output of gen_facade_tables.py over tools/api/names.yaml.
add_test(
  NAME FacadeTablesCodegenDrift
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/codegen/gen_facade_tables.py --check
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# The error display-name tables (formulon.d.ts, common.mjs, _workbook.py) are
# the output of gen_error_display_names.py over kErrorTable in src/value.h.
add_test(
  NAME ErrorDisplayNamesCodegenDrift
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/codegen/gen_error_display_names.py --check
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# The shape default-name table (src/drawing/shape_default_name_table.inc) is the
# output of gen_shape_default_names.py over tools/locale/data/shape_default_names.json.
add_test(
  NAME ShapeDefaultNamesCodegenDrift
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/codegen/gen_shape_default_names.py --check
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# Unit tests of the drift checks themselves, so a check that stops
# detecting anything fails here instead of reporting "no drift".
add_test(
  NAME BindingDriftUnitTests
  COMMAND ${FORMULON_TEST_PYTHON} -m tools.dev.binding_drift_test
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# Each case re-runs whole-tree scans of the C header, the declaration files and
# the Python package, which nears the fast-tier timeout on the build host.
set_tests_properties(BindingDriftUnitTests PROPERTIES LABELS "SLOW")
add_test(
  NAME BindingDriftLedgerRuleTests
  COMMAND ${FORMULON_TEST_PYTHON} -m tools.dev.binding_drift.api_conventions_bindings_test
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
add_test(
  NAME BindingDriftConsistencyRuleTests
  COMMAND ${FORMULON_TEST_PYTHON} -m tools.dev.binding_drift.api_conventions_consistency_test
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# The tests reading the assembled declaration files.
set_tests_properties(
  binding_drift_dts_wasm
  binding_drift_dts_node
  binding_drift_dts_shared_shapes
  binding_drift_pure_js_helpers
  binding_drift_dts_enums
  binding_drift_style_record_fields
  binding_drift_positional_kinds
  binding_drift_readme_identifiers
  binding_drift_api_conventions
  binding_drift_required_fields
  binding_drift_patch_nullability
  ApiRequiredFieldCases
  ApiNamesValidate
  ApiFieldDocs
  ApiMigrationTableDrift
  ApiRenamesCheckFields
  ApiChangelogIdentifiers
  FacadeTablesCodegenDrift
  FacadeTablesAdoptionTests
  FacadeTablesMessagesTests
  BindingDriftUnitTests
  BindingDriftConsistencyRuleTests
  PROPERTIES FIXTURES_REQUIRED dts
)
# Structural invariants enforced by "exactly one implementation exists":
# the bounds-checked array-allocation seam (what keeps a wasm32
# `rows * cols` from wrapping into a short buffer) and the raw-XML
# retention helpers (what keeps a consumed part's unmodelled content from
# vanishing on save), the include layering of src/, and the single owners
# of elementary math and of decimal / integer text parsing. Static regex
# analysis over src/.
add_test(
  NAME SeamIntegrityArrayAlloc
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/dev/check_source_seams.py array-alloc
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
add_test(
  NAME SeamIntegrityXmlPassthrough
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/dev/check_source_seams.py xml-passthrough
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
add_test(
  NAME SeamIntegrityTargetMode
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/dev/check_source_seams.py target-mode
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
add_test(
  NAME SeamIntegrityLayers
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/dev/check_source_seams.py layers
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
add_test(
  NAME SeamIntegrityLimitOrigin
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/dev/check_source_seams.py limit-origin
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
add_test(
  NAME SeamIntegrityElementaryMath
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/dev/check_source_seams.py elementary-math
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
add_test(
  NAME SeamIntegrityNumberParse
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/dev/check_source_seams.py number-parse
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
add_test(
  NAME SeamIntegrityIntegerParse
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/dev/check_source_seams.py integer-parse
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
add_test(
  NAME SeamIntegritySortOwner
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/dev/check_source_seams.py sort-owner
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
add_test(
  NAME SeamIntegrityReferenceEpoch
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/dev/check_source_seams.py reference-epoch
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
add_test(
  NAME SeamIntegrityLimitOriginTests
  COMMAND ${FORMULON_TEST_PYTHON} -m unittest tools.dev.check_source_seams_test
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# Tracked files must not cite the gitignored corpus or measurement notes.
add_test(
  NAME InternalRefsInTrackedFiles
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/dev/check_internal_refs.py
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# gtest name-generator lambdas must not shadow the macro's `info` (GCC -Wshadow).
add_test(
  NAME GtestParamNameShadowing
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/dev/check_gtest_param_names.py
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# Every tracked tests/**/*_test.cpp is in some target's source list; a dropped
# entry would otherwise just stop being compiled and run.
add_test(
  NAME TestSourcesListed
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/dev/check_test_sources_listed.py
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# Excel's alert switch is only flipped through the helper that restores it.
add_test(
  NAME DisplayAlertsRestored
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/dev/check_display_alerts.py
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
add_test(
  NAME OracleGeneratorDivergenceMetadata
  COMMAND ${FORMULON_TEST_PYTHON} -m tools.oracle.oracle_gen_metadata_test
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
add_test(
  NAME OracleGoldenCoverage
  COMMAND ${FORMULON_TEST_PYTHON} ${CMAKE_SOURCE_DIR}/tools/oracle/golden_coverage_check.py
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# The staged-capture landing step. Its refusals are the only thing
# standing between an externally captured golden and repository
# coverage, so they are exercised on every run rather than only when
# someone happens to have Excel.
add_test(
  NAME OracleCapturePromotion
  COMMAND ${FORMULON_TEST_PYTHON} -m tools.oracle.promote_capture_test
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)

# A skip-oracle entry withholds verification, not capture. Nothing on a
# host without Excel can notice if that separation regresses, and the
# symptom -- a pending reprobe that no capture ever resolves -- looks
# exactly like "we haven't got round to it yet".
add_test(
  NAME OracleSkipReprobe
  COMMAND ${FORMULON_TEST_PYTHON} -m tools.oracle.reprobe_test
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# The argument-shape ranking that picks which functions get edge cases next.
add_test(
  NAME OracleCoverageShapes
  COMMAND ${FORMULON_TEST_PYTHON} -m tools.oracle.coverage_gap_test
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)
# Case setup values Excel would not store as written: YAML 1.1 exponent strings, subnormals.
add_test(
  NAME OracleCaseSchema
  COMMAND ${FORMULON_TEST_PYTHON} -m tools.oracle.case_schema_test
  WORKING_DIRECTORY ${CMAKE_SOURCE_DIR}
)

add_subdirectory(integration)
add_subdirectory(concurrency)
add_subdirectory(oracle)
add_subdirectory(c_api)
add_subdirectory(bench)
add_subdirectory(parity)
if(FM_BUILD_FUZZ)
  add_subdirectory(fuzz)
endif()
if(FM_BUILD_CLI)
  add_subdirectory(cli)
endif()
