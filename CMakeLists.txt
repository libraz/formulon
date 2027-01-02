cmake_minimum_required(VERSION 3.20)
project(formulon VERSION 0.22.0 LANGUAGES CXX)

# ---------------------------------------------------------------------------
# Language standard and global settings
# ---------------------------------------------------------------------------
set(CMAKE_CXX_STANDARD 17)
set(CMAKE_CXX_STANDARD_REQUIRED ON)
set(CMAKE_CXX_EXTENSIONS OFF)
set(CMAKE_POSITION_INDEPENDENT_CODE ON)
set(CMAKE_EXPORT_COMPILE_COMMANDS ON)

# Default to Debug when not explicitly specified.
if(NOT CMAKE_BUILD_TYPE AND NOT CMAKE_CONFIGURATION_TYPES)
  set(CMAKE_BUILD_TYPE Debug CACHE STRING "Build type" FORCE)
endif()

list(APPEND CMAKE_MODULE_PATH "${CMAKE_CURRENT_SOURCE_DIR}/cmake")

# Threads are required by the parallel recalc scheduler. `Threads::Threads`
# is INTERFACE-linked into `formulon_core` below; under Emscripten the WASM
# wiring in `cmake/FormulonWasm.cmake` adds `-pthread` when FM_WASM_THREADS
# is on.
find_package(Threads REQUIRED)

# Reproducible build: honour SOURCE_DATE_EPOCH if present.
if(DEFINED ENV{SOURCE_DATE_EPOCH})
  set(FORMULON_SOURCE_DATE_EPOCH "$ENV{SOURCE_DATE_EPOCH}")
  message(STATUS "Formulon: SOURCE_DATE_EPOCH = ${FORMULON_SOURCE_DATE_EPOCH}")
endif()

# ---------------------------------------------------------------------------
# Build options
# ---------------------------------------------------------------------------
option(FM_BUILD_TESTING       "Build unit/property/oracle tests" ON)
option(FM_BUILD_WASM          "Build WASM target (requires emscripten)" OFF)
option(FM_BUILD_C_API_SHARED  "Build libformulon shared lib exporting the C ABI" OFF)
option(FM_BUILD_CLI           "Build formulon_cli binary" ON)
option(FM_BUILD_NODE_ADDON    "Build Node.js N-API addon (.node)" OFF)
option(FM_BUILD_FUZZ          "Build libFuzzer harnesses (clang only)" OFF)
option(FM_ENABLE_COVERAGE     "Enable gcov/lcov" OFF)
option(FM_USE_SYSTEM_DEPS     "Prefer system-installed third-party deps" OFF)

include(FormulonWarnings)
include(FormulonCommonDeps)

# ---------------------------------------------------------------------------
# Third-party dependencies
# ---------------------------------------------------------------------------
# miniz and pugixml are engine dependencies required by OOXML/XLSB I/O.
# pcre2 backs the REGEX* function family.
# double-conversion provides Grisu3 shortest-roundtrip dtoa for the OOXML
# cell writer (matches Excel's own numeric serialisation shape).
# When FM_USE_SYSTEM_DEPS=ON we expect system packages; otherwise we vendor
# via FetchContent (default).
if(FM_USE_SYSTEM_DEPS)
  find_package(miniz             CONFIG REQUIRED)
  find_package(pugixml           CONFIG REQUIRED)
  find_package(pcre2             CONFIG REQUIRED COMPONENTS 8BIT)
  find_package(double-conversion CONFIG REQUIRED)
  if(NOT TARGET formulon::miniz AND TARGET miniz::miniz)
    add_library(formulon::miniz ALIAS miniz::miniz)
  endif()
  if(NOT TARGET formulon::pugixml AND TARGET pugixml::pugixml)
    add_library(formulon::pugixml ALIAS pugixml::pugixml)
  endif()
  # PCRE2 system package exports `PCRE2::8BIT` (preferred) or the legacy
  # lowercase `pcre2-8` target name; alias whichever is present.
  if(NOT TARGET formulon::pcre2)
    if(TARGET PCRE2::8BIT)
      add_library(formulon::pcre2 ALIAS PCRE2::8BIT)
    elseif(TARGET pcre2-8-static)
      add_library(formulon::pcre2 ALIAS pcre2-8-static)
    elseif(TARGET pcre2-8)
      add_library(formulon::pcre2 ALIAS pcre2-8)
    else()
      message(FATAL_ERROR "FM_USE_SYSTEM_DEPS: pcre2 8-bit target not found")
    endif()
  endif()
  # double-conversion's installed CMake package exports
  # `double-conversion::double-conversion`. Older Debian packages drop the
  # namespace and just expose `double-conversion`. Alias whichever is
  # present.
  if(NOT TARGET formulon::double_conversion)
    if(TARGET double-conversion::double-conversion)
      add_library(formulon::double_conversion ALIAS double-conversion::double-conversion)
    elseif(TARGET double-conversion)
      add_library(formulon::double_conversion ALIAS double-conversion)
    else()
      message(FATAL_ERROR
        "FM_USE_SYSTEM_DEPS: double-conversion target not found")
    endif()
  endif()
else()
  include(cmake/FetchMiniz.cmake)
  include(cmake/FetchPugixml.cmake)
  include(cmake/FetchPcre2.cmake)
  include(cmake/FetchDoubleConversion.cmake)
endif()

# ---------------------------------------------------------------------------
# Core object library (formulon_core)
# ---------------------------------------------------------------------------
# Core source list. Currently limited to the utilities, value, workbook,
# OOXML writer, and parser sources that have landed so far; new modules are
# appended here as they are implemented.
set(FORMULON_CORE_SOURCES
  src/utils/a1_column.cpp
  src/utils/a1_ref.cpp
  src/utils/case_map.cpp
  src/utils/case_map_table.cpp
  src/utils/date_time.cpp
  src/utils/dense_key_index.cpp
  src/utils/derived_guid.cpp
  src/utils/double_format.cpp
  src/utils/double_parse.cpp
  src/utils/elementary_math.cpp
  src/utils/elementary_math_exp_log.cpp
  src/utils/error.cpp
  src/utils/formula_text.cpp
  src/utils/heap_budget.cpp
  src/utils/index_sort.cpp
  src/utils/iso_date.cpp
  src/utils/japanese_era.cpp
  src/utils/name_syntax.cpp
  src/utils/number_text.cpp
  src/utils/resource_budget.cpp
  src/utils/structured_log.cpp
  src/utils/strings.cpp
  src/utils/text_ops.cpp
  src/utils/thread_launch.cpp
  src/utils/utf8_length.cpp
  src/external_book.cpp
  src/excel_locale.cpp
  src/sbcs_codepage.cpp
  src/auto_filter.cpp
  src/styles.cpp
  src/num_fmt_locale.cpp
  src/threaded_comment.cpp
  src/style_region.cpp
  src/cell_run_fonts.cpp
  src/sheet_layout_edit.cpp
  src/style_resolve.cpp
  src/theme.cpp
  src/builtin_style_names.cpp
  src/cell_style_save_plan.cpp
  src/new_workbook_defaults.cpp
  src/color_resolve.cpp
  src/value.cpp
  src/picture_table.cpp
  src/sheet.cpp
  src/sheet_clone.cpp
  src/sheet_formula_index.cpp
  src/sheet_error_detail.cpp
  src/sheet_range_scan.cpp
  src/row_cells.cpp
  src/sheet_copy_names.cpp
  src/sheet_name.cpp
  src/defined_name_table.cpp
  src/sheet_row_col_edit.cpp
  src/sheet_sqref_edit.cpp
  src/sheet_style_runs.cpp
  src/sheet_spill.cpp
  src/sheet_name_casefold_data.cpp
  src/workbook.cpp
  src/workbook_calc.cpp
  src/workbook_auto_filter.cpp
  src/workbook_cell_edit.cpp
  src/workbook_cell_styles.cpp
  src/workbook_sheets.cpp
  src/workbook_copy_sheet.cpp
  src/workbook_error_detail.cpp
  src/workbook_pivot_blocked.cpp
  src/workbook_pivot_details.cpp
  src/workbook_pivot_projection.cpp
  src/workbook_pivot_refresh.cpp
  src/workbook_tables.cpp
  src/workbook_table_column_names.cpp
  src/workbook_table_totals.cpp
  src/workbook_table_styles.cpp
  src/workbook_theme_package.cpp
  src/workbook_cell_picture.cpp
  src/workbook_table_insert.cpp
  src/workbook_table_header.cpp
  src/table_calc_column.cpp
  src/table_totals_sync.cpp
  src/workbook_formula_index.cpp
  src/workbook_ref_rewrite.cpp
  src/workbook_data_table.cpp
  src/workbook_cf_priority.cpp
  src/workbook_row_col_cf_dv.cpp
  src/workbook_row_col_edit.cpp
  src/workbook_row_col_plan.cpp
  src/workbook_row_rotate.cpp
  src/workbook_range_move.cpp
  src/workbook_table_loss.cpp
  src/workbook_external_links.cpp
  src/workbook_location.cpp
  src/workbook_defined_names.cpp
  src/workbook_hyperlinks.cpp
  src/workbook_host_functions.cpp
  src/hyperlink_address.cpp
  src/workbook_merges_arrays.cpp
  src/io/auto_filter_xml.cpp
  src/io/cell_parser.cpp
  src/io/cf_overlay.cpp
  src/io/dv_overlay.cpp
  src/io/cf_layout.cpp
  src/io/cf_merge.cpp
  src/io/cf_reader.cpp
  src/io/color_spec_xml.cpp
  src/io/threaded_comments_io.cpp
  src/io/cf_writer.cpp
  src/io/comments_reader.cpp
  src/io/comments_writer.cpp
  src/io/defined_names.cpp
  src/io/dxf_save_plan.cpp
  src/io/dxf_uses_xlsx.cpp
  src/io/dxf_xml_ids.cpp
  src/io/data_table_xml.cpp
  src/io/dynamic_array_formula.cpp
  src/io/ext_lst_refs.cpp
  src/io/external_link_use.cpp
  src/io/sheet_formula_sites.cpp
  src/io/sparkline_groups.cpp
  src/io/sqref_text.cpp
  src/io/protection_xml.cpp
  src/io/sheet_phonetic.cpp
  src/io/worksheet_child_refs.cpp
  src/io/vml_anchor_edit.cpp
  src/io/future_functions.cpp
  src/io/ooxml_reader.cpp
  src/io/ooxml_reader_sheet.cpp
  src/io/ooxml/external_link_reader.cpp
  src/io/ooxml/package_rels_reader.cpp
  src/io/ooxml/package_validator.cpp
  src/io/ooxml/rels_walker.cpp
  src/io/ooxml/preset_geometry.cpp
  src/io/ooxml/drawing_guides.cpp
  src/io/ooxml/pivot_target_reader.cpp
  src/io/ooxml/pivot_parts_reader.cpp
  src/io/ooxml/part_dom.cpp
  src/io/ooxml/part_graph.cpp
  src/io/ooxml/slicer_cache_part.cpp
  src/io/ooxml/print_settings_parse.cpp
  src/io/ooxml/raw_child_sweep.cpp
  src/io/ooxml/sheet_aux_rels_reader.cpp
  src/io/ooxml/workbook_part_reader.cpp
  src/io/ooxml/workbook_rels_reader.cpp
  src/io/ooxml/worksheet_metadata_reader.cpp
  src/io/ooxml_writer.cpp
  src/io/ooxml_writer_cell.cpp
  src/io/shared_formula_roles.cpp
  src/io/saved_sheet_extent.cpp
  src/io/ooxml/cell_ref_writer.cpp
  src/io/ooxml/emission_plan.cpp
  src/io/ooxml/external_link_writer.cpp
  src/io/ooxml/relationship_writer.cpp
  src/io/ooxml/shared_strings_writer.cpp
  src/io/ooxml/sheet_xml_builder.cpp
  src/io/ooxml/workbook_xml_builder.cpp
  src/io/ooxml/zip_part_writer.cpp
  src/io/package_reader_common.cpp
  src/io/pivot_cache_reader.cpp
  src/io/pivot_cache_writer.cpp
  src/io/pivot_filter_reader.cpp
  src/io/pivot_table_reader.cpp
  src/io/pivot_table_writer.cpp
  src/io/pivot_field_writer.cpp
  src/io/pivot_filter_writer.cpp
  src/io/pivot_items_binding.cpp
  src/io/pivot_line_items_writer.cpp
  src/io/pivot_projection.cpp
  src/io/pivot_sort_scope.cpp
  src/io/rich_value_errors.cpp
  src/io/metadata_xml.cpp
  src/io/num_fmt_astral.cpp
  src/io/num_fmt_narrow.cpp
  src/io/num_fmt_save_plan.cpp
  src/io/rich_values.cpp
  src/io/format_detect.cpp
  src/io/sax_xml_reader.cpp
  src/io/shared_formula_groups.cpp
  src/io/sheet_layout_reader.cpp
  src/io/sheet_view_xml.cpp
  src/io/sheet_overlay_reader.cpp
  src/io/sheet_reader.cpp
  src/io/sst_reader.cpp
  src/io/text_runs.cpp
  src/io/styles_reader.cpp
  src/io/styles_writer.cpp
  src/io/tables_reader.cpp
  src/io/theme_part.cpp
  src/io/xml_escape.cpp
  src/io/xml_namespace_prefixes.cpp
  src/io/xml_passthrough.cpp
  src/io/xml_utils.cpp
  src/io/xsd_double.cpp
  src/io/zip_reader.cpp
  src/io/xlsb/auto_filter_records.cpp
  src/io/xlsb/cell_watch_records.cpp
  src/io/xlsb/cell_writer.cpp
  src/io/xlsb/cf_records.cpp
  src/io/xlsb/chartsheet_records.cpp
  src/io/xlsb/chartsheet_xml_part.cpp
  src/io/xlsb/comments_records.cpp
  src/io/xlsb/cf_x14_records.cpp
  src/io/xlsb/cf_x14_icon_set.cpp
  src/io/xlsb/cf_x14_visual_rules.cpp
  src/io/xlsb/dv_records.cpp
  src/io/xlsb/drawing_record.cpp
  src/io/xlsb/dxf_record_slots.cpp
  src/io/xlsb/dxf_uses_xlsb.cpp
  src/io/xlsb/external_link_reader.cpp
  src/io/xlsb/external_link_writer.cpp
  src/io/xlsb/feature_formula.cpp
  src/io/xlsb/frt_formula.cpp
  src/io/xlsb/frt_container.cpp
  src/io/xlsb/hyperlink_records.cpp
  src/io/xlsb/ignored_error_records.cpp
  src/io/xlsb/view_records.cpp
  src/io/xlsb/metadata_bin.cpp
  src/io/xlsb/ptg.cpp
  src/io/xlsb/ptg_declarations.cpp
  src/io/xlsb/ptg_encoder_calls.cpp
  src/io/xlsb/ptg_encoder_names.cpp
  src/io/xlsb/ptg_encoder_refs.cpp
  src/io/xlsb/ptg_formula_flags.cpp
  src/io/xlsb/ptg_list.cpp
  src/io/xlsb/ptg_operand_class.cpp
  src/io/xlsb/ptg_reader.cpp
  src/io/xlsb/ptg_writer.cpp
  src/io/xlsb/ptg_whitespace.cpp
  src/io/xlsb/pivot_area_records.cpp
  src/io/xlsb/pivot_cache_definition_records.cpp
  src/io/xlsb/pivot_cache_group_records.cpp
  src/io/xlsb/pivot_cache_ids.cpp
  src/io/xlsb/pivot_cache_records.cpp
  src/io/xlsb/pivot_cache_bridge.cpp
  src/io/xlsb/pivot_cache_field_bridge.cpp
  src/io/xlsb/pivot_cache_formula_bridge.cpp
  src/io/xlsb/pivot_cache_records_bridge.cpp
  src/io/xlsb/pivot_calc_item_records.cpp
  src/io/xlsb/pivot_line_item_records.cpp
  src/io/xlsb/pivot_part_plan.cpp
  src/io/xlsb/pivot_record_cursor.cpp
  src/io/xlsb/pivot_table_bridge.cpp
  src/io/xlsb/pivot_table_bridge_writer.cpp
  src/io/xlsb/pivot_table_records.cpp
  src/io/xlsb/print_records.cpp
  src/io/xlsb/protection_records.cpp
  src/io/xlsb/security_descriptor.cpp
  src/io/xlsb/package_loader.cpp
  src/io/xlsb/reader.cpp
  src/io/xlsb/reader_external_links.cpp
  src/io/xlsb/reader_pivot_parts.cpp
  src/io/xlsb/reader_sheet_parts.cpp
  src/io/xlsb/record.cpp
  src/io/xlsb/record_writer.cpp
  src/io/xlsb/retained_part_fingerprint.cpp
  src/io/xlsb/rgce_walk.cpp
  src/io/xlsb/rich_str.cpp
  src/io/xlsb/run_fonts.cpp
  src/io/xlsb/custom_property_records.cpp
  src/io/xlsb/raw_child_records.cpp
  src/io/xlsb/data_consolidate_records.cpp
  src/io/xlsb/scenario_records.cpp
  src/io/xlsb/sheet_properties_records.cpp
  src/io/xlsb/sheet_reader.cpp
  src/io/xlsb/sheet_cell_decode.cpp
  src/io/xlsb/sheet_tail_decode.cpp
  src/io/xlsb/sheet_tail_retention.cpp
  src/io/xlsb/sheet_writer.cpp
  src/io/xlsb/slicer_records.cpp
  src/io/xlsb/sparkline_records.cpp
  src/io/xlsb/sst_reader.cpp
  src/io/xlsb/sst_writer.cpp
  src/io/xlsb/styles_reader.cpp
  src/io/xlsb/styles_writer.cpp
  src/io/xlsb/table_parts.cpp
  src/io/xlsb/table_records.cpp
  src/io/xlsb/table_list_parts.cpp
  src/io/xlsb/tail_refs.cpp
  src/io/xlsb/custom_view_records.cpp
  src/io/xlsb/user_book_views.cpp
  src/io/xlsb/web_publish_records.cpp
  src/io/xlsb/workbook_bin_reader.cpp
  src/io/xlsb/workbook_bin_writer.cpp
  src/io/xlsb/name_xti_tables.cpp
  src/io/xlsb/workbook_props_records.cpp
  src/io/xlsb/writer.cpp
  src/io/xlsb/emission_plan.cpp
  src/cf/auto_filter_eval.cpp
  src/cf/cf_authoring.cpp
  src/cf/cf_evaluator.cpp
  src/cf/cf_helpers.cpp
  src/cf/cf_rule_traits.cpp
  src/cf/cf_x14_id.cpp
  src/cf/rule_match.cpp
  src/cf/scale_evaluator.cpp
  src/cf/validation_eval.cpp
  src/parser/tokenizer.cpp
  src/parser/tokenizer_scan.cpp
  src/parser/ast.cpp
  src/parser/ast_factory.cpp
  src/parser/ast_query.cpp
  src/parser/func_id_table.cpp
  src/parser/func_parameter_classes.cpp
  src/parser/reference.cpp
  src/parser/ast_dump.cpp
  src/parser/ast_format.cpp
  src/parser/ast_format_respell.cpp
  src/parser/ast_format_names.cpp
  src/parser/ast_format_parens.cpp
  src/parser/external_book_spelling.cpp
  src/parser/ast_format_r1c1.cpp
  src/parser/formula_prefix.cpp
  src/parser/literal_spelling.cpp
  src/parser/token_walk.cpp
  src/parser/ref_order_spelling.cpp
  src/parser/ast_shift.cpp
  src/parser/parse_error.cpp
  src/parser/parser.cpp
  src/parser/parser_entry.cpp
  src/parser/parser_atoms.cpp
  src/parser/parser_reference.cpp
  src/parser/parser_let_lambda.cpp
  src/parser/ref_transforms.cpp
  src/parser/structured_ref_payload.cpp
  src/parser/structured_ref_spelling.cpp
  src/pivot/aggregator.cpp
  src/pivot/field_patch.cpp
  src/pivot/item_value_order.cpp
  src/pivot/kept_sort_scope.cpp
  src/pivot/filter_engine.cpp
  src/pivot/hierarchy_builder.cpp
  src/pivot/pivot_table.cpp
  src/pivot/show_values_as.cpp
  src/pivot/value_filter_pass.cpp
  src/pivot/pivot_evaluator.cpp
  src/pivot/pivot_index.cpp
  src/pivot/field_grouping.cpp
  src/pivot/field_grouping_read.cpp
  src/pivot/date_group_edit.cpp
  src/pivot/calculated.cpp
  src/pivot/calculated_edit.cpp
  src/pivot/field_remap.cpp
  src/pivot/pivot_refresh.cpp
  src/pivot/pivot_source.cpp
  src/pivot/shared_items_hints.cpp
  src/pivot/pivot_layout.cpp
  src/pivot/pivot_layout_axis.cpp
  src/pivot/pivot_layout_emit.cpp
  src/pivot/pivot_line_items.cpp
  src/pivot/drawn_report.cpp
  src/pivot/pivot_locale.cpp
  src/print/page_setup.cpp
  src/print/print_area.cpp
  src/print/pagination.cpp
  src/column_width.cpp
  src/font_metrics.cpp
  src/print/sheet_geometry.cpp
  src/drawing/drawing_color.cpp
  src/drawing/drawing_xml.cpp
  src/drawing/image_header.cpp
  src/drawing/drawing_clone.cpp
  src/drawing/connector_route.cpp
  src/drawing/drawing_edit.cpp
  src/drawing/drawing_edit_internal.cpp
  src/drawing/drawing_patch.cpp
  src/drawing/drawing_snapshot.cpp
  src/drawing/shape_edit.cpp
  src/drawing/shape_text_body.cpp
  src/drawing/shape_effective_style.cpp
  src/drawing/shape_default_names.cpp
  src/drawing/slicer_edit.cpp
  src/chart/chart_xml.cpp
  src/chart/chart_xml_cx.cpp
  src/chart/chart_ref.cpp
  src/chart/chart_source.cpp
  src/chart/chart_data.cpp
  src/chart/chart_cache.cpp
  src/chart/chart_template.cpp
  src/chart/chart_edit.cpp
  src/chart/chart_edit_filter.cpp
  src/chart/chart_edit_style.cpp
  src/chart/chart_edit_type.cpp
  src/chart/chart_edit_xml.cpp
  src/eval/array_alloc.cpp
  src/eval/coerce.cpp
  src/eval/rng.cpp
  src/eval/dep_graph.cpp
  src/eval/dep_graph_scc.cpp
  src/eval/dynamic_read_log.cpp
  src/eval/dep_extractor.cpp
  src/eval/structural_edit_shape.cpp
  src/eval/defined_name_resolve.cpp
  src/eval/range_dep_index.cpp
  src/eval/reader_key_index.cpp
  src/eval/iterative_solver.cpp
  src/eval/host_call.cpp
  src/eval/host_functions.cpp
  src/eval/host_tokens.cpp
  src/eval/host_call_key.cpp
  src/eval/recalc_dynamic_reads.cpp
  src/eval/recalc_engine.cpp
  src/eval/recalc_engine_closure.cpp
  src/eval/recalc_engine_entry.cpp
  src/eval/recalc_engine_partial.cpp
  src/eval/recalc_engine_registration.cpp
  src/eval/recalc_engine_rekey.cpp
  src/eval/recalc_engine_room.cpp
  src/eval/recalc_engine_spill.cpp
  src/eval/cell_evaluator.cpp
  src/eval/error_origin.cpp
  src/eval/received_error_iftab.cpp
  src/eval/adhoc_eval.cpp
  src/eval/scheduler.cpp
  src/eval/layer_worker_pool.cpp
  src/eval/spill_anchor.cpp
  src/eval/structured_ref_project.cpp
  src/eval/implicit_intersection.cpp
  src/eval/lift_form.cpp
  src/eval/numeric_pairs.cpp
  src/eval/spill_release.cpp
  src/eval/spill_potential.cpp
  src/eval/spill_producer_index.cpp
  src/eval/volatile_tracker.cpp
  src/eval/function_registry.cpp
  src/eval/special_forms_catalog.cpp
  src/eval/builtin_names.cpp
  src/eval/entry_format.cpp
  src/eval/builtins.cpp
  src/eval/builtins/aggregate.cpp
  src/eval/builtins/complex_num.cpp
  src/eval/builtins/complex_num_text.cpp
  src/eval/builtins/complex_num_trig.cpp
  src/eval/builtins/cube.cpp
  src/eval/builtins/datetime.cpp
  src/eval/builtins/distributions.cpp
  src/eval/builtins/dynamic_array.cpp
  src/eval/builtins/engineering.cpp
  src/eval/builtins/engineering_convert.cpp
  src/eval/builtins/engineering_special.cpp
  src/eval/builtins/financial.cpp
  src/eval/builtins/financial_accrual.cpp
  src/eval/builtins/financial_bond_simple.cpp
  src/eval/builtins/financial_coupon.cpp
  src/eval/builtins/financial_depreciation.cpp
  src/eval/builtins/financial_duration.cpp
  src/eval/builtins/financial_misc.cpp
  src/eval/builtins/financial_oddfprice.cpp
  src/eval/builtins/financial_oddfyield.cpp
  src/eval/builtins/financial_oddlprice.cpp
  src/eval/builtins/financial_oddlyield.cpp
  src/eval/builtins/financial_price.cpp
  src/eval/builtins/financial_rates.cpp
  src/eval/builtins/financial_yield.cpp
  src/eval/builtins/info.cpp
  src/eval/builtins/logical.cpp
  src/eval/builtins/math.cpp
  src/eval/builtins/math_combinatorics.cpp
  src/eval/builtins/math_rng.cpp
  src/eval/builtins/math_trig.cpp
  src/eval/builtins/references.cpp
  src/eval/builtins/service_stubs.cpp
  src/eval/builtins/stats.cpp
  src/eval/builtins/stats/stats_distributions.cpp
  src/eval/builtins/stats/stats_distributions_misc.cpp
  src/eval/builtins/stats/stats_moments.cpp
  src/eval/builtins/stats/stats_order.cpp
  src/eval/builtins/subtotal.cpp
  src/eval/builtins/text.cpp
  src/eval/builtins/text_bahttext.cpp
  src/eval/builtins/text_numberstring.cpp
  src/eval/builtins/text_dbcs.cpp
  src/eval/builtins/text_detail.cpp
  src/eval/builtins/text_format.cpp
  src/eval/builtins/text_width.cpp
  src/eval/builtins/web.cpp
  src/eval/text_format/display_text.cpp
  src/eval/text_format/format_localize.cpp
  src/eval/text_format/number_format.cpp
  src/eval/text_format/number_format_scanner.cpp
  src/eval/text_format/number_format_section.cpp
  src/eval/text_format/number_format_tokenizer.cpp
  src/eval/text_format/number_format_render.cpp
  src/eval/text_format/render_numeric.cpp
  src/eval/text_format/render_date.cpp
  src/eval/text_format/render_fraction.cpp
  src/eval/stats/hypothesis_tests.cpp
  src/eval/stats/incomplete_beta.cpp
  src/eval/stats/incomplete_gamma.cpp
  src/eval/stats/inverse_distributions.cpp
  src/eval/stats/special_functions.cpp
  src/eval/tree_walker/binding_source.cpp
  src/eval/tree_walker/broadcast.cpp
  src/eval/tree_walker/dispatch.cpp
  src/eval/tree_walker/host_dispatch.cpp
  src/eval/tree_walker/evaluate_top.cpp
  src/eval/tree_walker/lambda_invoke.cpp
  src/eval/tree_walker/range_args_collect.cpp
  src/eval/tree_walker/spill_position.cpp
  src/eval/tree_walker/tail_fold.cpp
  src/eval/tree_walker/walker.cpp
  src/eval/tree_walker_lazy_table.cpp
  src/eval/eval_context.cpp
  src/eval/external_ref.cpp
  src/eval/eval_state.cpp
  src/eval/criteria.cpp
  src/eval/wildcard.cpp
  src/eval/collated_wildcard.cpp
  src/eval/collation.cpp
  src/eval/picture_compare.cpp
  src/eval/collation_kana.cpp
  src/eval/collation_table.cpp
  src/eval/jp_fold.cpp
  src/eval/jp_kana_table.cpp
  src/eval/dbcs_table.cpp
  src/eval/dbcs_jis0208_table.cpp
  src/eval/dbcs_gb2312_table.cpp
  src/eval/dbcs_ksx1001_table.cpp
  src/eval/dbcs_big5_table.cpp
  src/eval/dbcs_lenb_table.cpp
  src/eval/locale_text.cpp
  src/eval/locale_function_names.cpp
  src/eval/formula_entry.cpp
  src/eval/formula_entry_r1c1.cpp
  src/eval/formula_localize.cpp
  src/eval/coupon_schedule.cpp
  src/eval/date_text_parse.cpp
  src/eval/datetime_lazy.cpp
  src/eval/number_parse.cpp
  src/eval/range_args.cpp
  src/eval/scalar_args.cpp
  src/eval/scalar_ops.cpp
  src/eval/x87_arith.cpp
  src/eval/spill_committer.cpp
  src/eval/special_forms_lazy.cpp
  src/eval/structured_ref.cpp
  src/numeric_aggregate_kernels.cpp
src/eval/aggregate_lazy.cpp
  src/eval/areas_lazy.cpp
  src/eval/cell_lazy.cpp
  src/eval/conditional_aggregates.cpp
  src/eval/database_lazy.cpp
  src/eval/dynamic_array/anchor.cpp
  src/eval/dynamic_array/common.cpp
  src/eval/dynamic_array/filtering.cpp
  src/eval/dynamic_array/indexing.cpp
  src/eval/dynamic_array/layout.cpp
  src/eval/dynamic_array/reshape.cpp
  src/eval/groupby_pivotby/common.cpp
  src/eval/groupby_pivotby/groupby.cpp
  src/eval/groupby_pivotby/pivotby.cpp
  src/eval/lambda_format.cpp
  src/eval/lambda_helpers_lazy.cpp
  src/eval/matrix_ops_lazy.cpp
  src/eval/shape_ops_lazy.cpp
  src/eval/array_context.cpp
  src/eval/workdays_lazy.cpp
  src/eval/financial_lazy.cpp
  src/eval/forecast_ets_lazy.cpp
  src/eval/ets_calendar.cpp
  src/eval/ets_detect.cpp
  src/eval/ets_grid.cpp
  src/eval/ets_series.cpp
  src/eval/holt_winters.cpp
  src/eval/getpivotdata_lazy.cpp
  src/eval/pivot_formula.cpp
  src/eval/linest_lazy.cpp
  src/eval/text_before_after_lazy.cpp
  src/eval/textjoin_lazy.cpp
  src/eval/textsplit_lazy.cpp
  src/eval/trimrange_lazy.cpp
  src/eval/value_text_lazy.cpp
  src/eval/a1_parse.cpp
  src/eval/reference/common.cpp
  src/eval/reference/deref.cpp
  src/eval/reference/indirect.cpp
  src/eval/reference/intersection.cpp
  src/eval/reference/offset.cpp
  src/eval/reference/ops.cpp
  src/eval/reference/ref_value.cpp
  src/eval/reference_areas.cpp
  src/eval/regression_lazy.cpp
  src/eval/series_sum_lazy.cpp
  src/eval/rank_lazy.cpp
  src/eval/regex_lazy.cpp
  src/eval/regex_program.cpp
  src/eval/regex_replacement.cpp
  src/eval/hypothesis_lazy.cpp
  src/eval/info_lazy.cpp
  src/eval/phonetic_lazy.cpp
  src/eval/lookups/classic.cpp
  src/eval/lookups/common.cpp
  src/eval/lookups/choose.cpp
  src/eval/lookups/index.cpp
  src/eval/lookups/xlookup.cpp
  src/c_api/parts/auto_filter.cpp
  src/c_api/parts/cell_format_patch.cpp
  src/c_api/parts/cell_phonetic.cpp
  src/c_api/parts/cell_range_cursor.cpp
  src/c_api/parts/cells.cpp
  src/c_api/parts/cell_reads.cpp
  src/c_api/parts/cf_eval.cpp
  src/c_api/parts/eval_adhoc.cpp
  src/c_api/parts/cf_mutate.cpp
  src/c_api/parts/cf_rule_patch.cpp
  src/c_api/parts/cf_rule_record.cpp
  src/c_api/parts/chart.cpp
  src/c_api/parts/chart_mutate.cpp
  src/c_api/parts/common.cpp
  src/c_api/parts/num_fmt_registry.cpp
  src/c_api/parts/record_validators.cpp
  src/c_api/parts/date_serial.cpp
  src/c_api/parts/diagnostics.cpp
  src/c_api/parts/drawing.cpp
  src/c_api/parts/display.cpp
  src/c_api/parts/external_links.cpp
  src/c_api/parts/function_catalog.cpp
  src/c_api/parts/host_functions.cpp
  src/c_api/parts/collation.cpp
  src/c_api/parts/locale.cpp
  src/c_api/parts/pivot_cache.cpp
  src/c_api/parts/pivot_shared_items.cpp
  src/c_api/parts/pivot_calculated.cpp
  src/c_api/parts/pivot_field.cpp
  src/c_api/parts/pivot_group.cpp
  src/c_api/parts/pivot_filter.cpp
  src/c_api/parts/pivot_internal.cpp
  src/c_api/parts/pivot_layout.cpp
  src/c_api/parts/pivot_table.cpp
  src/c_api/parts/pivot_options.cpp
  src/c_api/parts/pivot_data_field.cpp
  src/c_api/parts/pagination.cpp
  src/c_api/parts/print_area_titles.cpp
  src/c_api/parts/print_breaks.cpp
  src/c_api/parts/sheet_tab_color.cpp
  src/c_api/parts/print_settings.cpp
  src/c_api/parts/protection.cpp
  src/c_api/parts/shapes.cpp
  src/c_api/parts/shape_effective_style.cpp
  src/c_api/parts/data_tables.cpp
  src/c_api/parts/slicers.cpp
  src/c_api/parts/sparklines.cpp
  src/c_api/parts/xml_fragment.cpp
  src/c_api/parts/sheet_geometry.cpp
  src/c_api/parts/sheet_layout.cpp
  src/c_api/parts/sheet_view.cpp
  src/c_api/parts/data_validations.cpp
  src/c_api/parts/hyperlinks.cpp
  src/c_api/parts/merges.cpp
  src/c_api/parts/notes.cpp
  src/c_api/parts/styles.cpp
  src/c_api/parts/styles_mutate.cpp
  src/c_api/parts/styles_records.cpp
  src/c_api/parts/struct_layout.cpp
  src/c_api/parts/table_styles.cpp
  src/c_api/parts/trace.cpp
  src/c_api/parts/version.cpp
  src/c_api/parts/workbook.cpp
  src/c_api/parts/recalc.cpp
  src/c_api/parts/reference.cpp
  src/c_api/parts/tables.cpp
  src/c_api/parts/table_update.cpp
  src/c_api/parts/theme.cpp
  src/c_api/parts/threaded_comments.cpp
  src/c_api/parts/validation.cpp
  src/c_api/generated/sheet_counts.cpp
  src/c_api/generated/styles_counts.cpp
  src/c_api/generated/workbook_counts.cpp
)

add_library(formulon_core OBJECT ${FORMULON_CORE_SOURCES})

# Engine core depends on miniz (zip/deflate), pugixml (XML), pcre2
# (REGEX* function family), and double-conversion (Grisu3 dtoa). The
# include + PUBLIC link set is shared with formulon_static and the
# optional shared formulon library; see cmake/FormulonCommonDeps.cmake.
formulon_apply_common_deps(formulon_core)

formulon_apply_warnings(formulon_core)

# The elementary kernels' bits assume no fused multiply-add contraction; pin it per file, not only target-wide.
if(CMAKE_CXX_COMPILER_ID MATCHES "Clang|GNU")
  set_source_files_properties(src/utils/elementary_math.cpp src/utils/elementary_math_exp_log.cpp
    PROPERTIES COMPILE_OPTIONS -ffp-contract=off)
endif()

# `FM_API` resolves to dllexport while the core objects are compiled, so the
# shared library built from them exports the C ABI on Windows.
if(WIN32)
  target_compile_definitions(formulon_core PRIVATE FORMULON_BUILDING_DLL)
endif()

# ---------------------------------------------------------------------------
# Static library aggregating the core objects
# ---------------------------------------------------------------------------
add_library(formulon_static STATIC $<TARGET_OBJECTS:formulon_core>)

# $<TARGET_OBJECTS:...> does not propagate usage requirements, so apply
# the canonical include + link set directly for downstream consumers.
formulon_apply_common_deps(formulon_static)

# No per-target warning flags: formulon_static only aggregates objects.

# ---------------------------------------------------------------------------
# Optional shared library exporting the C ABI (libformulon).
#
# Default OFF: in-tree consumers (CLI, WASM bindings, tests) link the static
# archive directly. The shared variant exists for out-of-process language
# bindings (Python ctypes, future REST host, etc.) that need to dlopen a
# single artifact and resolve only the `fm_*` symbols. The C API
# translation unit is built with default visibility for its `FM_API`
# entry points; everything else stays hidden because the rest of the
# core is compiled with `-fvisibility=hidden`.
# ---------------------------------------------------------------------------
if(FM_BUILD_C_API_SHARED)
  add_library(formulon SHARED $<TARGET_OBJECTS:formulon_core>)
  formulon_apply_shared_deps(formulon)
endif()
include(cmake/FormulonInstall.cmake)

# ---------------------------------------------------------------------------
# CLI target
#
# `formulon_cli` is a thin argv dispatcher around the stable C ABI
# declared in `src/c_api/formulon_c.h`. It links to `formulon_static`
# and routes each subcommand into its own TU under `src/cli/`. The
# binary is intentionally kept dependency-light: the only entry it
# touches outside the C ABI is `cli/render` (locale-independent value
# rendering), which lives next to the command sources.
# ---------------------------------------------------------------------------
if(FM_BUILD_CLI)
  set(FORMULON_CLI_SOURCES
    src/cli/main.cpp
    src/cli/eval_cmd.cpp
    src/cli/recalc_cmd.cpp
    src/cli/dump_cmd.cpp
    src/cli/paginate_cmd.cpp
    src/cli/diagnostics.cpp
    src/cli/file_io.cpp
    src/cli/render.cpp
    src/cli/workbook_load.cpp
  )
  add_executable(formulon_cli ${FORMULON_CLI_SOURCES})
  target_link_libraries(formulon_cli PRIVATE formulon_static)
  target_include_directories(formulon_cli PRIVATE ${CMAKE_CURRENT_SOURCE_DIR}/src)
  set_target_properties(formulon_cli PROPERTIES
    RUNTIME_OUTPUT_DIRECTORY "${CMAKE_BINARY_DIR}/bin"
  )
  formulon_apply_warnings(formulon_cli)
endif()

# ---------------------------------------------------------------------------
# WASM target (Emscripten / embind bindings)
# ---------------------------------------------------------------------------
# The actual target wiring lives in cmake/FormulonWasm.cmake so the top
# of the build remains untouched on native CI (where emscripten is not
# installed). The script is a no-op unless FM_BUILD_WASM=ON.
include(cmake/FormulonWasm.cmake)

# ---------------------------------------------------------------------------
# Node.js N-API addon target
# ---------------------------------------------------------------------------
# The actual target wiring lives in cmake/FormulonNodeAddon.cmake; the
# script is a no-op unless FM_BUILD_NODE_ADDON=ON. Linking happens
# against `formulon_static`, so multithreaded recalc is inherited
# automatically from the engine.
if(FM_BUILD_NODE_ADDON)
  include(cmake/FormulonNodeAddon.cmake)
endif()

# ---------------------------------------------------------------------------
# Tests
# ---------------------------------------------------------------------------
if(FM_BUILD_TESTING)
  enable_testing()
  add_subdirectory(tests)
endif()
