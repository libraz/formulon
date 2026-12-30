// A NULL workbook handle is the first NULL pointer an entry point refuses: the status is the null-pointer code and
// the message names `wb`, whatever else is NULL. A NULL other pointer keeps its general or named text.

#include <cstdint>
#include <string>

#include "formulon_c_pivot_test_helpers.h"

namespace {

constexpr fm_status_t kNullPointer = static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer);

void ExpectNullWorkbook(fm_status_t status, const char* entry) {
  EXPECT_EQ(status, kNullPointer) << entry;
  const char* message = fm_get_last_error_message();
  EXPECT_EQ(std::string(message != nullptr ? message : ""), "wb must not be NULL") << entry;
}

struct NullWorkbookCase {
  const char* entry;
  fm_status_t (*call)();
};

// Every entry point with a workbook argument that the wb-first drift check covers, called with every pointer NULL
// and every other argument zero (a capacity or count of 1).
const NullWorkbookCase kNullWorkbookCases[] = {
    {"sheet_add_cf_rule", [] { return fm_sheet_add_cf_rule(nullptr, 0U, nullptr, nullptr); }},
    {"sheet_add_chart", [] { return fm_sheet_add_chart(nullptr, 0U, nullptr, nullptr); }},
    {"sheet_add_chart_series", [] { return fm_sheet_add_chart_series(nullptr, 0U, 0U, 0U, nullptr, nullptr); }},
    {"sheet_add_data_table", [] { return fm_sheet_add_data_table(nullptr, 0U, nullptr, nullptr); }},
    {"sheet_add_merge", [] { return fm_sheet_add_merge(nullptr, 0U, nullptr, nullptr); }},
    {"sheet_add_picture", [] { return fm_sheet_add_picture(nullptr, 0U, nullptr, 0U, nullptr, nullptr); }},
    {"sheet_add_pivot", [] { return fm_sheet_add_pivot(nullptr, 0U, nullptr, nullptr); }},
    {"sheet_add_pivot_data_field", [] { return fm_sheet_add_pivot_data_field(nullptr, 0U, 0U, nullptr, nullptr); }},
    {"sheet_add_pivot_field_item",
     [] { return fm_sheet_add_pivot_field_item(nullptr, 0U, 0U, 0U, nullptr, {}, nullptr); }},
    {"sheet_add_pivot_field_item_by_cache_index",
     [] { return fm_sheet_add_pivot_field_item_by_cache_index(nullptr, 0U, 0U, 0U, 0U, {}, nullptr); }},
    {"sheet_add_pivot_filter", [] { return fm_sheet_add_pivot_filter(nullptr, 0U, 0U, nullptr, nullptr); }},
    {"sheet_add_protected_range", [] { return fm_sheet_add_protected_range(nullptr, 0U, nullptr, nullptr); }},
    {"sheet_add_shape", [] { return fm_sheet_add_shape(nullptr, 0U, nullptr, nullptr); }},
    {"sheet_add_slicer", [] { return fm_sheet_add_slicer(nullptr, 0U, 0U, 0U, 0U, nullptr, nullptr); }},
    {"sheet_add_sparkline_group",
     [] { return fm_sheet_add_sparkline_group(nullptr, 0U, nullptr, nullptr, 1U, nullptr); }},
    {"sheet_add_table", [] { return fm_sheet_add_table(nullptr, 0U, nullptr, nullptr); }},
    {"sheet_add_threaded_comment", [] { return fm_sheet_add_threaded_comment(nullptr, 0U, {}, nullptr, nullptr); }},
    {"sheet_add_validation", [] { return fm_sheet_add_validation(nullptr, 0U, nullptr, nullptr); }},
    {"sheet_apply_auto_filter", [] { return fm_sheet_apply_auto_filter(nullptr, 0U); }},
    {"sheet_apply_table_auto_filter", [] { return fm_sheet_apply_table_auto_filter(nullptr, 0U, 0U); }},
    {"sheet_clear_auto_filter_criteria", [] { return fm_sheet_clear_auto_filter_criteria(nullptr, 0U); }},
    {"sheet_clear_breaks", [] { return fm_sheet_clear_breaks(nullptr, 0U); }},
    {"sheet_clear_cf_rules", [] { return fm_sheet_clear_cf_rules(nullptr, 0U); }},
    {"sheet_clear_hyperlinks", [] { return fm_sheet_clear_hyperlinks(nullptr, 0U); }},
    {"sheet_clear_merges", [] { return fm_sheet_clear_merges(nullptr, 0U); }},
    {"sheet_clear_pivot_data_fields", [] { return fm_sheet_clear_pivot_data_fields(nullptr, 0U, 0U); }},
    {"sheet_clear_pivot_field_items", [] { return fm_sheet_clear_pivot_field_items(nullptr, 0U, 0U, 0U); }},
    {"sheet_clear_pivot_fields", [] { return fm_sheet_clear_pivot_fields(nullptr, 0U, 0U); }},
    {"sheet_clear_pivot_filters", [] { return fm_sheet_clear_pivot_filters(nullptr, 0U, 0U); }},
    {"sheet_clear_table_auto_filter_criteria",
     [] { return fm_sheet_clear_table_auto_filter_criteria(nullptr, 0U, 0U); }},
    {"sheet_clear_validations", [] { return fm_sheet_clear_validations(nullptr, 0U); }},
    {"sheet_convert_column_chars_to_pt",
     [] { return fm_sheet_convert_column_chars_to_pt(nullptr, 0U, 0.0, {}, nullptr); }},
    {"sheet_convert_column_pt_to_chars",
     [] { return fm_sheet_convert_column_pt_to_chars(nullptr, 0U, 0.0, {}, nullptr); }},
    {"sheet_delete_cells", [] { return fm_sheet_delete_cells(nullptr, 0U, nullptr, {}); }},
    {"sheet_delete_columns", [] { return fm_sheet_delete_columns(nullptr, 0U, 0U, 0U); }},
    {"sheet_delete_rows", [] { return fm_sheet_delete_rows(nullptr, 0U, 0U, 0U); }},
    {"sheet_evaluate_auto_filter",
     [] { return fm_sheet_evaluate_auto_filter(nullptr, 0U, nullptr, 1U, nullptr, nullptr); }},
    {"sheet_evaluate_cf_formula",
     [] { return fm_sheet_evaluate_cf_formula(nullptr, 0U, 0U, 0U, 0U, 0U, nullptr, nullptr); }},
    {"sheet_evaluate_cf_range", [] { return fm_sheet_evaluate_cf_range(nullptr, 0U, nullptr, nullptr, nullptr); }},
    {"sheet_evaluate_formula_array",
     [] { return fm_sheet_evaluate_formula_array(nullptr, 0U, 0U, 0U, nullptr, nullptr); }},
    {"sheet_evaluate_table_auto_filter",
     [] { return fm_sheet_evaluate_table_auto_filter(nullptr, 0U, 0U, nullptr, 1U, nullptr, nullptr); }},
    {"sheet_get_array_formula", [] { return fm_sheet_get_array_formula(nullptr, 0U, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_auto_filter", [] { return fm_sheet_get_auto_filter(nullptr, 0U, nullptr, nullptr); }},
    {"sheet_get_auto_filter_xml", [] { return fm_sheet_get_auto_filter_xml(nullptr, 0U, nullptr); }},
    {"sheet_get_cell_at", [] { return fm_sheet_get_cell_at(nullptr, 0U, 0U, nullptr, nullptr, nullptr, nullptr); }},
    {"sheet_get_cell_count", [] { return fm_sheet_get_cell_count(nullptr, 0U, nullptr); }},
    {"sheet_get_cell_phonetic", [] { return fm_sheet_get_cell_phonetic(nullptr, 0U, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_cell_phonetic_properties",
     [] { return fm_sheet_get_cell_phonetic_properties(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_get_cell_phonetic_run_at",
     [] { return fm_sheet_get_cell_phonetic_run_at(nullptr, 0U, 0U, 0U, 0U, nullptr); }},
    {"sheet_get_cell_phonetic_run_count",
     [] { return fm_sheet_get_cell_phonetic_run_count(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_get_cell_picture", [] { return fm_sheet_get_cell_picture(nullptr, 0U, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_cell_rect_pt", [] { return fm_sheet_get_cell_rect_pt(nullptr, 0U, nullptr, {}, nullptr); }},
    {"sheet_get_cell_show_phonetic", [] { return fm_sheet_get_cell_show_phonetic(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_get_cell_xf_index", [] { return fm_sheet_get_cell_xf_index(nullptr, 0U, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_cell_xf_indices",
     [] { return fm_sheet_get_cell_xf_indices(nullptr, 0U, nullptr, nullptr, 1U, nullptr); }},
    {"sheet_get_cells_in_range", [] { return fm_sheet_get_cells_in_range(nullptr, 0U, nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_cf_rule", [] { return fm_sheet_get_cf_rule(nullptr, 0U, nullptr, nullptr, nullptr); }},
    {"sheet_get_cf_rule_at", [] { return fm_sheet_get_cf_rule_at(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_cf_rule_count", [] { return fm_sheet_get_cf_rule_count(nullptr, 0U, nullptr); }},
    {"sheet_get_chart", [] { return fm_sheet_get_chart(nullptr, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_chart_data", [] { return fm_sheet_get_chart_data(nullptr, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_chart_preview", [] { return fm_sheet_get_chart_preview(nullptr, 0U, 0U, nullptr, nullptr, nullptr); }},
    {"sheet_get_chartsheet_chart", [] { return fm_sheet_get_chartsheet_chart(nullptr, 0U, nullptr, nullptr); }},
    {"sheet_get_chartsheet_protection",
     [] { return fm_sheet_get_chartsheet_protection(nullptr, 0U, nullptr, nullptr); }},
    {"sheet_get_circular_reference_at", [] { return fm_sheet_get_circular_reference_at(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_circular_reference_count", [] { return fm_sheet_get_circular_reference_count(nullptr, 0U, nullptr); }},
    {"sheet_get_column_break_at", [] { return fm_sheet_get_column_break_at(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_column_break_count", [] { return fm_sheet_get_column_break_count(nullptr, 0U, nullptr); }},
    {"sheet_get_column_layout_at", [] { return fm_sheet_get_column_layout_at(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_column_layout_count", [] { return fm_sheet_get_column_layout_count(nullptr, 0U, nullptr); }},
    {"sheet_get_column_width_pt", [] { return fm_sheet_get_column_width_pt(nullptr, 0U, 0U, {}, nullptr); }},
    {"sheet_get_comment", [] { return fm_sheet_get_comment(nullptr, 0U, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_comment_at", [] { return fm_sheet_get_comment_at(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_comment_count", [] { return fm_sheet_get_comment_count(nullptr, 0U, nullptr); }},
    {"sheet_get_comment_visible", [] { return fm_sheet_get_comment_visible(nullptr, 0U, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_data_table", [] { return fm_sheet_get_data_table(nullptr, 0U, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_dependents", [] { return fm_sheet_get_dependents(nullptr, 0U, 0U, 0U, 0U, nullptr); }},
    {"sheet_get_display_text", [] { return fm_sheet_get_display_text(nullptr, 0U, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_drawing_object", [] { return fm_sheet_get_drawing_object(nullptr, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_drawing_object_at", [] { return fm_sheet_get_drawing_object_at(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_drawing_object_count", [] { return fm_sheet_get_drawing_object_count(nullptr, 0U, nullptr); }},
    {"sheet_get_effective_style", [] { return fm_sheet_get_effective_style(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_get_format_defaults", [] { return fm_sheet_get_format_defaults(nullptr, 0U, nullptr); }},
    {"sheet_get_formula", [] { return fm_sheet_get_formula(nullptr, 0U, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_formula_r1c1", [] { return fm_sheet_get_formula_r1c1(nullptr, 0U, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_header_footer", [] { return fm_sheet_get_header_footer(nullptr, 0U, nullptr); }},
    {"sheet_get_header_footer_xml", [] { return fm_sheet_get_header_footer_xml(nullptr, 0U, nullptr); }},
    {"sheet_get_hyperlink", [] { return fm_sheet_get_hyperlink(nullptr, 0U, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_hyperlink_at", [] { return fm_sheet_get_hyperlink_at(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_hyperlink_count", [] { return fm_sheet_get_hyperlink_count(nullptr, 0U, nullptr); }},
    {"sheet_get_invalid_cells", [] { return fm_sheet_get_invalid_cells(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_get_kind", [] { return fm_sheet_get_kind(nullptr, 0U, nullptr); }},
    {"sheet_get_lambda_text", [] { return fm_sheet_get_lambda_text(nullptr, 0U, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_merge_at", [] { return fm_sheet_get_merge_at(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_merge_count", [] { return fm_sheet_get_merge_count(nullptr, 0U, nullptr); }},
    {"sheet_get_merges_in_range",
     [] { return fm_sheet_get_merges_in_range(nullptr, 0U, nullptr, nullptr, 1U, nullptr); }},
    {"sheet_get_page_margins", [] { return fm_sheet_get_page_margins(nullptr, 0U, nullptr); }},
    {"sheet_get_page_margins_xml", [] { return fm_sheet_get_page_margins_xml(nullptr, 0U, nullptr); }},
    {"sheet_get_page_setup", [] { return fm_sheet_get_page_setup(nullptr, 0U, nullptr); }},
    {"sheet_get_page_setup_xml", [] { return fm_sheet_get_page_setup_xml(nullptr, 0U, nullptr); }},
    {"sheet_get_picture", [] { return fm_sheet_get_picture(nullptr, 0U, 0U, nullptr, nullptr, nullptr, nullptr); }},
    {"sheet_get_picture_info", [] { return fm_sheet_get_picture_info(nullptr, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_pivot_cache_id", [] { return fm_sheet_get_pivot_cache_id(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_column_field_order",
     [] { return fm_sheet_get_pivot_column_field_order(nullptr, 0U, 0U, nullptr, 1U, nullptr); }},
    {"sheet_get_pivot_count", [] { return fm_sheet_get_pivot_count(nullptr, 0U, nullptr); }},
    {"sheet_get_pivot_data_field_at", [] { return fm_sheet_get_pivot_data_field_at(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_data_field_count", [] { return fm_sheet_get_pivot_data_field_count(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_data_field_default_name",
     [] { return fm_sheet_get_pivot_data_field_default_name(nullptr, 0U, 0U, 0U, {}, 0U, nullptr); }},
    {"sheet_get_pivot_field_at", [] { return fm_sheet_get_pivot_field_at(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_field_count", [] { return fm_sheet_get_pivot_field_count(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_field_date_group",
     [] { return fm_sheet_get_pivot_field_date_group(nullptr, 0U, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_pivot_field_item_at",
     [] { return fm_sheet_get_pivot_field_item_at(nullptr, 0U, 0U, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_field_item_count",
     [] { return fm_sheet_get_pivot_field_item_count(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_field_numeric_group",
     [] { return fm_sheet_get_pivot_field_numeric_group(nullptr, 0U, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_pivot_filter_at", [] { return fm_sheet_get_pivot_filter_at(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_filter_count", [] { return fm_sheet_get_pivot_filter_count(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_grand_totals", [] { return fm_sheet_get_pivot_grand_totals(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_index", [] { return fm_sheet_get_pivot_index(nullptr, 0U, nullptr, nullptr, nullptr); }},
    {"sheet_get_pivot_layout", [] { return fm_sheet_get_pivot_layout(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_name", [] { return fm_sheet_get_pivot_name(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_options", [] { return fm_sheet_get_pivot_options(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_page_field_order",
     [] { return fm_sheet_get_pivot_page_field_order(nullptr, 0U, 0U, nullptr, 1U, nullptr); }},
    {"sheet_get_pivot_report_layout", [] { return fm_sheet_get_pivot_report_layout(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_row_field_order",
     [] { return fm_sheet_get_pivot_row_field_order(nullptr, 0U, 0U, nullptr, 1U, nullptr); }},
    {"sheet_get_pivot_runtime_id", [] { return fm_sheet_get_pivot_runtime_id(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_pivot_spill", [] { return fm_sheet_get_pivot_spill(nullptr, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_pivot_style_options",
     [] { return fm_sheet_get_pivot_style_options(nullptr, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_precedents", [] { return fm_sheet_get_precedents(nullptr, 0U, 0U, 0U, 0U, nullptr); }},
    {"sheet_get_print_area", [] { return fm_sheet_get_print_area(nullptr, 0U, nullptr, 1U, nullptr); }},
    {"sheet_get_print_options", [] { return fm_sheet_get_print_options(nullptr, 0U, nullptr); }},
    {"sheet_get_print_options_xml", [] { return fm_sheet_get_print_options_xml(nullptr, 0U, nullptr); }},
    {"sheet_get_print_titles", [] { return fm_sheet_get_print_titles(nullptr, 0U, nullptr); }},
    {"sheet_get_protected_range", [] { return fm_sheet_get_protected_range(nullptr, 0U, nullptr, nullptr, nullptr); }},
    {"sheet_get_protected_range_at", [] { return fm_sheet_get_protected_range_at(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_protected_range_count", [] { return fm_sheet_get_protected_range_count(nullptr, 0U, nullptr); }},
    {"sheet_get_range_xf_bases",
     [] { return fm_sheet_get_range_xf_bases(nullptr, 0U, nullptr, nullptr, 1U, nullptr); }},
    {"sheet_get_range_xf_bases_excluding",
     [] { return fm_sheet_get_range_xf_bases_excluding(nullptr, 0U, nullptr, nullptr, 0U, nullptr, 1U, nullptr); }},
    {"sheet_get_row_break_at", [] { return fm_sheet_get_row_break_at(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_row_break_count", [] { return fm_sheet_get_row_break_count(nullptr, 0U, nullptr); }},
    {"sheet_get_row_height_pt", [] { return fm_sheet_get_row_height_pt(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_row_layout_at", [] { return fm_sheet_get_row_layout_at(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_row_layout_count", [] { return fm_sheet_get_row_layout_count(nullptr, 0U, nullptr); }},
    {"sheet_get_selection", [] { return fm_sheet_get_selection(nullptr, 0U, nullptr, nullptr, nullptr, 1U, nullptr); }},
    {"sheet_get_shape", [] { return fm_sheet_get_shape(nullptr, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_shape_effective_style",
     [] { return fm_sheet_get_shape_effective_style(nullptr, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_sheet_pr_xml", [] { return fm_sheet_get_sheet_pr_xml(nullptr, 0U, nullptr); }},
    {"sheet_get_sheet_protection", [] { return fm_sheet_get_sheet_protection(nullptr, 0U, nullptr, nullptr); }},
    {"sheet_get_show_phonetic_cells",
     [] { return fm_sheet_get_show_phonetic_cells(nullptr, 0U, nullptr, nullptr, 1U, nullptr); }},
    {"sheet_get_slicer", [] { return fm_sheet_get_slicer(nullptr, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_sparkline_at", [] { return fm_sheet_get_sparkline_at(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_get_sparkline_group", [] { return fm_sheet_get_sparkline_group(nullptr, 0U, nullptr, nullptr, nullptr); }},
    {"sheet_get_sparkline_group_at", [] { return fm_sheet_get_sparkline_group_at(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_sparkline_group_count", [] { return fm_sheet_get_sparkline_group_count(nullptr, 0U, nullptr); }},
    {"sheet_get_spill", [] { return fm_sheet_get_spill(nullptr, 0U, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_tab_color", [] { return fm_sheet_get_tab_color(nullptr, 0U, nullptr); }},
    {"sheet_get_table_at", [] { return fm_sheet_get_table_at(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_table_auto_filter", [] { return fm_sheet_get_table_auto_filter(nullptr, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_table_column_at", [] { return fm_sheet_get_table_column_at(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_get_table_column_index",
     [] { return fm_sheet_get_table_column_index(nullptr, 0U, 0U, nullptr, nullptr, nullptr); }},
    {"sheet_get_table_count", [] { return fm_sheet_get_table_count(nullptr, 0U, nullptr); }},
    {"sheet_get_table_runtime_id", [] { return fm_sheet_get_table_runtime_id(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_table_style_options",
     [] { return fm_sheet_get_table_style_options(nullptr, 0U, 0U, nullptr, nullptr); }},
    {"sheet_get_threaded_comment",
     [] { return fm_sheet_get_threaded_comment(nullptr, 0U, nullptr, nullptr, nullptr); }},
    {"sheet_get_threaded_comment_at", [] { return fm_sheet_get_threaded_comment_at(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_threaded_comment_count", [] { return fm_sheet_get_threaded_comment_count(nullptr, 0U, nullptr); }},
    {"sheet_get_validation", [] { return fm_sheet_get_validation(nullptr, 0U, nullptr, nullptr, nullptr); }},
    {"sheet_get_validation_at", [] { return fm_sheet_get_validation_at(nullptr, 0U, 0U, nullptr); }},
    {"sheet_get_validation_count", [] { return fm_sheet_get_validation_count(nullptr, 0U, nullptr); }},
    {"sheet_get_value", [] { return fm_sheet_get_value(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_get_view", [] { return fm_sheet_get_view(nullptr, 0U, nullptr); }},
    {"sheet_get_visibility", [] { return fm_sheet_get_visibility(nullptr, 0U, nullptr); }},
    {"sheet_get_width_model", [] { return fm_sheet_get_width_model(nullptr, 0U, {}, nullptr); }},
    {"sheet_insert_cells", [] { return fm_sheet_insert_cells(nullptr, 0U, nullptr, {}); }},
    {"sheet_insert_columns", [] { return fm_sheet_insert_columns(nullptr, 0U, 0U, 0U); }},
    {"sheet_insert_hyperlink_at", [] { return fm_sheet_insert_hyperlink_at(nullptr, 0U, 0U, nullptr); }},
    {"sheet_insert_rows", [] { return fm_sheet_insert_rows(nullptr, 0U, 0U, 0U); }},
    {"sheet_insert_table_columns", [] { return fm_sheet_insert_table_columns(nullptr, 0U, 0U, 0U, 0U); }},
    {"sheet_insert_table_rows", [] { return fm_sheet_insert_table_rows(nullptr, 0U, 0U, 0U, 0U); }},
    {"sheet_is_cell_stale", [] { return fm_sheet_is_cell_stale(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_is_pivot_projection_pending",
     [] { return fm_sheet_is_pivot_projection_pending(nullptr, 0U, 0U, nullptr); }},
    {"sheet_paginate", [] { return fm_sheet_paginate(nullptr, 0U, nullptr); }},
    {"sheet_project_pivot", [] { return fm_sheet_project_pivot(nullptr, 0U, 0U); }},
    {"sheet_recalc_viewport", [] { return fm_sheet_recalc_viewport(nullptr, 0U, nullptr, nullptr); }},
    {"sheet_remap_range_xfs", [] { return fm_sheet_remap_range_xfs(nullptr, 0U, nullptr, nullptr, 1U); }},
    {"sheet_remove_cf_rule", [] { return fm_sheet_remove_cf_rule(nullptr, 0U, nullptr); }},
    {"sheet_remove_cf_rule_at", [] { return fm_sheet_remove_cf_rule_at(nullptr, 0U, 0U); }},
    {"sheet_remove_chart_series", [] { return fm_sheet_remove_chart_series(nullptr, 0U, 0U, 0U, 0U); }},
    {"sheet_remove_data_table", [] { return fm_sheet_remove_data_table(nullptr, 0U, 0U, 0U); }},
    {"sheet_remove_drawing", [] { return fm_sheet_remove_drawing(nullptr, 0U, 0U); }},
    {"sheet_remove_hyperlink", [] { return fm_sheet_remove_hyperlink(nullptr, 0U, nullptr); }},
    {"sheet_remove_hyperlink_at", [] { return fm_sheet_remove_hyperlink_at(nullptr, 0U, 0U); }},
    {"sheet_remove_merge", [] { return fm_sheet_remove_merge(nullptr, 0U, nullptr); }},
    {"sheet_remove_merge_at", [] { return fm_sheet_remove_merge_at(nullptr, 0U, 0U); }},
    {"sheet_remove_pivot", [] { return fm_sheet_remove_pivot(nullptr, 0U, 0U); }},
    {"sheet_remove_pivot_filter", [] { return fm_sheet_remove_pivot_filter(nullptr, 0U, 0U, 0U); }},
    {"sheet_remove_protected_range", [] { return fm_sheet_remove_protected_range(nullptr, 0U, nullptr); }},
    {"sheet_remove_protected_range_at", [] { return fm_sheet_remove_protected_range_at(nullptr, 0U, 0U); }},
    {"sheet_remove_sparkline_group", [] { return fm_sheet_remove_sparkline_group(nullptr, 0U, nullptr); }},
    {"sheet_remove_table", [] { return fm_sheet_remove_table(nullptr, 0U, 0U); }},
    {"sheet_remove_threaded_comment", [] { return fm_sheet_remove_threaded_comment(nullptr, 0U, nullptr); }},
    {"sheet_remove_validation", [] { return fm_sheet_remove_validation(nullptr, 0U, nullptr); }},
    {"sheet_rename_pivot", [] { return fm_sheet_rename_pivot(nullptr, 0U, 0U, nullptr); }},
    {"sheet_rename_table", [] { return fm_sheet_rename_table(nullptr, 0U, 0U, nullptr); }},
    {"sheet_rename_table_column", [] { return fm_sheet_rename_table_column(nullptr, 0U, 0U, 0U, nullptr, nullptr); }},
    {"sheet_reset_cell_xf_index", [] { return fm_sheet_reset_cell_xf_index(nullptr, 0U, 0U, 0U); }},
    {"sheet_reset_column_width", [] { return fm_sheet_reset_column_width(nullptr, 0U, 0U, 0U); }},
    {"sheet_reset_column_xf_index", [] { return fm_sheet_reset_column_xf_index(nullptr, 0U, 0U, 0U); }},
    {"sheet_reset_row_height", [] { return fm_sheet_reset_row_height(nullptr, 0U, 0U, 0U); }},
    {"sheet_reset_row_xf_index", [] { return fm_sheet_reset_row_xf_index(nullptr, 0U, 0U, 0U); }},
    {"sheet_resolve_pivot_runtime_id", [] { return fm_sheet_resolve_pivot_runtime_id(nullptr, 0U, 0U, nullptr); }},
    {"sheet_restore_drawing", [] { return fm_sheet_restore_drawing(nullptr, 0U, nullptr, 0U, 0U, nullptr); }},
    {"sheet_restore_range_xfs", [] { return fm_sheet_restore_range_xfs(nullptr, 0U, nullptr, 0U); }},
    {"sheet_set_array_formula", [] { return fm_sheet_set_array_formula(nullptr, 0U, nullptr, nullptr); }},
    {"sheet_set_auto_filter", [] { return fm_sheet_set_auto_filter(nullptr, 0U, nullptr); }},
    {"sheet_set_auto_filter_xml", [] { return fm_sheet_set_auto_filter_xml(nullptr, 0U, nullptr); }},
    {"sheet_set_blank", [] { return fm_sheet_set_blank(nullptr, 0U, 0U, 0U); }},
    {"sheet_set_bool", [] { return fm_sheet_set_bool(nullptr, 0U, 0U, 0U, {}); }},
    {"sheet_set_cell_block", [] { return fm_sheet_set_cell_block(nullptr, 0U, nullptr, nullptr, 0U); }},
    {"sheet_set_cell_phonetic", [] { return fm_sheet_set_cell_phonetic(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_set_cell_phonetic_properties",
     [] { return fm_sheet_set_cell_phonetic_properties(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_set_cell_phonetic_runs",
     [] { return fm_sheet_set_cell_phonetic_runs(nullptr, 0U, 0U, 0U, {}, nullptr, 1U); }},
    {"sheet_set_cell_picture", [] { return fm_sheet_set_cell_picture(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_set_cell_show_phonetic", [] { return fm_sheet_set_cell_show_phonetic(nullptr, 0U, 0U, 0U, {}); }},
    {"sheet_set_cell_xf_index", [] { return fm_sheet_set_cell_xf_index(nullptr, 0U, 0U, 0U, 0U); }},
    {"sheet_set_cf_rule_priority_at", [] { return fm_sheet_set_cf_rule_priority_at(nullptr, 0U, 0U, {}); }},
    {"sheet_set_chart_filter", [] { return fm_sheet_set_chart_filter(nullptr, 0U, 0U, nullptr, 0U, nullptr, 0U); }},
    {"sheet_set_chart_legend", [] { return fm_sheet_set_chart_legend(nullptr, 0U, 0U, nullptr); }},
    {"sheet_set_chart_source", [] { return fm_sheet_set_chart_source(nullptr, 0U, 0U, nullptr, {}, {}, {}); }},
    {"sheet_set_chart_title", [] { return fm_sheet_set_chart_title(nullptr, 0U, 0U, nullptr); }},
    {"sheet_set_chart_type", [] { return fm_sheet_set_chart_type(nullptr, 0U, 0U, 0U, {}, {}, {}); }},
    {"sheet_set_chartsheet_protection", [] { return fm_sheet_set_chartsheet_protection(nullptr, 0U, nullptr); }},
    {"sheet_set_column_break", [] { return fm_sheet_set_column_break(nullptr, 0U, 0U, nullptr); }},
    {"sheet_set_column_collapsed", [] { return fm_sheet_set_column_collapsed(nullptr, 0U, 0U, 0U, {}); }},
    {"sheet_set_column_hidden", [] { return fm_sheet_set_column_hidden(nullptr, 0U, 0U, 0U, {}); }},
    {"sheet_set_column_outline", [] { return fm_sheet_set_column_outline(nullptr, 0U, 0U, 0U, {}); }},
    {"sheet_set_column_width", [] { return fm_sheet_set_column_width(nullptr, 0U, 0U, 0U, 0.0); }},
    {"sheet_set_column_xf_index", [] { return fm_sheet_set_column_xf_index(nullptr, 0U, 0U, 0U, 0U); }},
    {"sheet_set_comment", [] { return fm_sheet_set_comment(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_set_comment_visible", [] { return fm_sheet_set_comment_visible(nullptr, 0U, 0U, 0U, {}); }},
    {"sheet_set_drawing_z_order", [] { return fm_sheet_set_drawing_z_order(nullptr, 0U, 0U, 0U); }},
    {"sheet_set_error", [] { return fm_sheet_set_error(nullptr, 0U, 0U, 0U, {}); }},
    {"sheet_set_formula", [] { return fm_sheet_set_formula(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_set_header_footer_xml", [] { return fm_sheet_set_header_footer_xml(nullptr, 0U, nullptr); }},
    {"sheet_set_hyperlink", [] { return fm_sheet_set_hyperlink(nullptr, 0U, nullptr); }},
    {"sheet_set_number", [] { return fm_sheet_set_number(nullptr, 0U, 0U, 0U, 0.0); }},
    {"sheet_set_page_margins_xml", [] { return fm_sheet_set_page_margins_xml(nullptr, 0U, nullptr); }},
    {"sheet_set_page_setup_xml", [] { return fm_sheet_set_page_setup_xml(nullptr, 0U, nullptr); }},
    {"sheet_set_pivot_anchor", [] { return fm_sheet_set_pivot_anchor(nullptr, 0U, 0U, 0U, 0U); }},
    {"sheet_set_pivot_column_field_order",
     [] { return fm_sheet_set_pivot_column_field_order(nullptr, 0U, 0U, nullptr, 1U); }},
    {"sheet_set_pivot_data_field", [] { return fm_sheet_set_pivot_data_field(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_set_pivot_field_axis", [] { return fm_sheet_set_pivot_field_axis(nullptr, 0U, 0U, 0U, {}); }},
    {"sheet_set_pivot_field_date_group",
     [] { return fm_sheet_set_pivot_field_date_group(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_set_pivot_field_numeric_group",
     [] { return fm_sheet_set_pivot_field_numeric_group(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_set_pivot_field_subtotal_functions",
     [] { return fm_sheet_set_pivot_field_subtotal_functions(nullptr, 0U, 0U, 0U, nullptr, 1U); }},
    {"sheet_set_pivot_page_field_order",
     [] { return fm_sheet_set_pivot_page_field_order(nullptr, 0U, 0U, nullptr, 1U); }},
    {"sheet_set_pivot_report_layout", [] { return fm_sheet_set_pivot_report_layout(nullptr, 0U, 0U, {}); }},
    {"sheet_set_pivot_row_field_order",
     [] { return fm_sheet_set_pivot_row_field_order(nullptr, 0U, 0U, nullptr, 1U); }},
    {"sheet_set_print_area", [] { return fm_sheet_set_print_area(nullptr, 0U, nullptr, 0U); }},
    {"sheet_set_print_options_xml", [] { return fm_sheet_set_print_options_xml(nullptr, 0U, nullptr); }},
    {"sheet_set_print_titles", [] { return fm_sheet_set_print_titles(nullptr, 0U, nullptr); }},
    {"sheet_set_range_xf_index", [] { return fm_sheet_set_range_xf_index(nullptr, 0U, nullptr, 0U); }},
    {"sheet_set_row_auto_height", [] { return fm_sheet_set_row_auto_height(nullptr, 0U, 0U, 0U, 0.0); }},
    {"sheet_set_row_break", [] { return fm_sheet_set_row_break(nullptr, 0U, 0U, nullptr); }},
    {"sheet_set_row_collapsed", [] { return fm_sheet_set_row_collapsed(nullptr, 0U, 0U, 0U, {}); }},
    {"sheet_set_row_height", [] { return fm_sheet_set_row_height(nullptr, 0U, 0U, 0U, 0.0); }},
    {"sheet_set_row_hidden", [] { return fm_sheet_set_row_hidden(nullptr, 0U, 0U, 0U, {}); }},
    {"sheet_set_row_outline", [] { return fm_sheet_set_row_outline(nullptr, 0U, 0U, 0U, {}); }},
    {"sheet_set_row_xf_index", [] { return fm_sheet_set_row_xf_index(nullptr, 0U, 0U, 0U, 0U); }},
    {"sheet_set_selection", [] { return fm_sheet_set_selection(nullptr, 0U, 0U, 0U, nullptr, 0U); }},
    {"sheet_set_sheet_pr_xml", [] { return fm_sheet_set_sheet_pr_xml(nullptr, 0U, nullptr); }},
    {"sheet_set_sheet_protection", [] { return fm_sheet_set_sheet_protection(nullptr, 0U, nullptr); }},
    {"sheet_set_tab_color", [] { return fm_sheet_set_tab_color(nullptr, 0U, nullptr); }},
    {"sheet_set_table_auto_filter", [] { return fm_sheet_set_table_auto_filter(nullptr, 0U, 0U, nullptr); }},
    {"sheet_set_text", [] { return fm_sheet_set_text(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_set_value", [] { return fm_sheet_set_value(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_set_visibility", [] { return fm_sheet_set_visibility(nullptr, 0U, {}); }},
    {"sheet_show_pivot_details", [] { return fm_sheet_show_pivot_details(nullptr, 0U, 0U, 0U, 0U, nullptr); }},
    {"sheet_snapshot_drawing", [] { return fm_sheet_snapshot_drawing(nullptr, 0U, 0U, nullptr, nullptr); }},
    {"sheet_snapshot_range_xfs", [] { return fm_sheet_snapshot_range_xfs(nullptr, 0U, nullptr, nullptr, nullptr); }},
    {"sheet_update_cell_format", [] { return fm_sheet_update_cell_format(nullptr, 0U, nullptr, nullptr); }},
    {"sheet_update_cf_rule", [] { return fm_sheet_update_cf_rule(nullptr, 0U, nullptr, nullptr); }},
    {"sheet_update_cf_rule_at", [] { return fm_sheet_update_cf_rule_at(nullptr, 0U, 0U, nullptr); }},
    {"sheet_update_chart_axis", [] { return fm_sheet_update_chart_axis(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_update_chart_display", [] { return fm_sheet_update_chart_display(nullptr, 0U, 0U, nullptr); }},
    {"sheet_update_chart_legend", [] { return fm_sheet_update_chart_legend(nullptr, 0U, 0U, nullptr); }},
    {"sheet_update_chart_plot", [] { return fm_sheet_update_chart_plot(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_update_chart_point", [] { return fm_sheet_update_chart_point(nullptr, 0U, 0U, 0U, 0U, 0U, nullptr); }},
    {"sheet_update_chart_series", [] { return fm_sheet_update_chart_series(nullptr, 0U, 0U, 0U, 0U, nullptr); }},
    {"sheet_update_drawing", [] { return fm_sheet_update_drawing(nullptr, 0U, 0U, nullptr); }},
    {"sheet_update_format_defaults", [] { return fm_sheet_update_format_defaults(nullptr, 0U, nullptr); }},
    {"sheet_update_header_footer", [] { return fm_sheet_update_header_footer(nullptr, 0U, nullptr); }},
    {"sheet_update_page_margins", [] { return fm_sheet_update_page_margins(nullptr, 0U, nullptr); }},
    {"sheet_update_page_setup", [] { return fm_sheet_update_page_setup(nullptr, 0U, nullptr); }},
    {"sheet_update_picture", [] { return fm_sheet_update_picture(nullptr, 0U, 0U, nullptr, nullptr); }},
    {"sheet_update_pivot_field", [] { return fm_sheet_update_pivot_field(nullptr, 0U, 0U, 0U, nullptr); }},
    {"sheet_update_pivot_field_item",
     [] { return fm_sheet_update_pivot_field_item(nullptr, 0U, 0U, 0U, 0U, nullptr); }},
    {"sheet_update_pivot_grand_totals", [] { return fm_sheet_update_pivot_grand_totals(nullptr, 0U, 0U, nullptr); }},
    {"sheet_update_pivot_options", [] { return fm_sheet_update_pivot_options(nullptr, 0U, 0U, nullptr); }},
    {"sheet_update_pivot_style_options", [] { return fm_sheet_update_pivot_style_options(nullptr, 0U, 0U, nullptr); }},
    {"sheet_update_print_options", [] { return fm_sheet_update_print_options(nullptr, 0U, nullptr); }},
    {"sheet_update_protected_range", [] { return fm_sheet_update_protected_range(nullptr, 0U, nullptr, nullptr); }},
    {"sheet_update_protected_range_at", [] { return fm_sheet_update_protected_range_at(nullptr, 0U, 0U, nullptr); }},
    {"sheet_update_shape", [] { return fm_sheet_update_shape(nullptr, 0U, 0U, nullptr, nullptr); }},
    {"sheet_update_sheet_protection", [] { return fm_sheet_update_sheet_protection(nullptr, 0U, nullptr); }},
    {"sheet_update_slicer", [] { return fm_sheet_update_slicer(nullptr, 0U, 0U, nullptr, nullptr); }},
    {"sheet_update_sparkline_group", [] { return fm_sheet_update_sparkline_group(nullptr, 0U, nullptr, nullptr); }},
    {"sheet_update_table", [] { return fm_sheet_update_table(nullptr, 0U, 0U, nullptr); }},
    {"sheet_update_table_style_options", [] { return fm_sheet_update_table_style_options(nullptr, 0U, 0U, nullptr); }},
    {"sheet_update_threaded_comment",
     [] { return fm_sheet_update_threaded_comment(nullptr, 0U, nullptr, {}, nullptr); }},
    {"sheet_update_validation", [] { return fm_sheet_update_validation(nullptr, 0U, nullptr, nullptr); }},
    {"sheet_update_view", [] { return fm_sheet_update_view(nullptr, 0U, nullptr); }},
    {"sheet_validate_value", [] { return fm_sheet_validate_value(nullptr, 0U, 0U, 0U, nullptr, nullptr); }},
    {"workbook_add_batch", [] { return fm_workbook_add_batch(nullptr, nullptr); }},
    {"workbook_add_border", [] { return fm_workbook_add_border(nullptr, nullptr, nullptr); }},
    {"workbook_add_cell_style_xf", [] { return fm_workbook_add_cell_style_xf(nullptr, nullptr, nullptr); }},
    {"workbook_add_cell_xf", [] { return fm_workbook_add_cell_xf(nullptr, nullptr, nullptr); }},
    {"workbook_add_dxf", [] { return fm_workbook_add_dxf(nullptr, nullptr, nullptr); }},
    {"workbook_add_fill", [] { return fm_workbook_add_fill(nullptr, nullptr, nullptr); }},
    {"workbook_add_font", [] { return fm_workbook_add_font(nullptr, nullptr, nullptr); }},
    {"workbook_add_host_function", [] { return fm_workbook_add_host_function(nullptr, nullptr, nullptr); }},
    {"workbook_add_number_format", [] { return fm_workbook_add_number_format(nullptr, nullptr, nullptr); }},
    {"workbook_add_person", [] { return fm_workbook_add_person(nullptr, nullptr, nullptr); }},
    {"workbook_add_pivot_cache", [] { return fm_workbook_add_pivot_cache(nullptr, 0U, nullptr); }},
    {"workbook_add_pivot_cache_calculated_field",
     [] { return fm_workbook_add_pivot_cache_calculated_field(nullptr, 0U, nullptr, nullptr, nullptr); }},
    {"workbook_add_pivot_cache_calculated_item",
     [] { return fm_workbook_add_pivot_cache_calculated_item(nullptr, 0U, 0U, nullptr, nullptr, nullptr); }},
    {"workbook_add_pivot_cache_field", [] { return fm_workbook_add_pivot_cache_field(nullptr, 0U, nullptr, nullptr); }},
    {"workbook_add_pivot_cache_field_shared_item_blank",
     [] { return fm_workbook_add_pivot_cache_field_shared_item_blank(nullptr, 0U, 0U, nullptr); }},
    {"workbook_add_pivot_cache_field_shared_item_bool",
     [] { return fm_workbook_add_pivot_cache_field_shared_item_bool(nullptr, 0U, 0U, {}, nullptr); }},
    {"workbook_add_pivot_cache_field_shared_item_date",
     [] { return fm_workbook_add_pivot_cache_field_shared_item_date(nullptr, 0U, 0U, 0.0, nullptr); }},
    {"workbook_add_pivot_cache_field_shared_item_error",
     [] { return fm_workbook_add_pivot_cache_field_shared_item_error(nullptr, 0U, 0U, {}, nullptr); }},
    {"workbook_add_pivot_cache_field_shared_item_number",
     [] { return fm_workbook_add_pivot_cache_field_shared_item_number(nullptr, 0U, 0U, 0.0, nullptr); }},
    {"workbook_add_pivot_cache_field_shared_item_text",
     [] { return fm_workbook_add_pivot_cache_field_shared_item_text(nullptr, 0U, 0U, nullptr, nullptr); }},
    {"workbook_add_pivot_cache_record", [] { return fm_workbook_add_pivot_cache_record(nullptr, 0U, nullptr); }},
    {"workbook_add_sheet", [] { return fm_workbook_add_sheet(nullptr, nullptr, 0U, nullptr); }},
    {"workbook_apply_theme", [] { return fm_workbook_apply_theme(nullptr, nullptr, 0U); }},
    {"workbook_begin_edit_batch", [] { return fm_workbook_begin_edit_batch(nullptr); }},
    {"workbook_clear_host_functions", [] { return fm_workbook_clear_host_functions(nullptr); }},
    {"workbook_clear_pivot_cache_field_shared_items",
     [] { return fm_workbook_clear_pivot_cache_field_shared_items(nullptr, 0U, 0U); }},
    {"workbook_clear_pivot_cache_fields", [] { return fm_workbook_clear_pivot_cache_fields(nullptr, 0U); }},
    {"workbook_clear_pivot_cache_records", [] { return fm_workbook_clear_pivot_cache_records(nullptr, 0U); }},
    {"workbook_copy_sheet", [] { return fm_workbook_copy_sheet(nullptr, 0U, 0U, nullptr, nullptr); }},
    {"workbook_end_edit_batch", [] { return fm_workbook_end_edit_batch(nullptr); }},
    {"workbook_format_reference", [] { return fm_workbook_format_reference(nullptr, nullptr, nullptr, {}, nullptr); }},
    {"workbook_format_value", [] { return fm_workbook_format_value(nullptr, nullptr, nullptr, nullptr, nullptr); }},
    {"workbook_get_active_sheet", [] { return fm_workbook_get_active_sheet(nullptr, nullptr); }},
    {"workbook_get_border_at", [] { return fm_workbook_get_border_at(nullptr, 0U, nullptr); }},
    {"workbook_get_border_count", [] { return fm_workbook_get_border_count(nullptr, nullptr); }},
    {"workbook_get_calc_mode", [] { return fm_workbook_get_calc_mode(nullptr, nullptr); }},
    {"workbook_get_calc_on_save", [] { return fm_workbook_get_calc_on_save(nullptr, nullptr); }},
    {"workbook_get_cell_picture", [] { return fm_workbook_get_cell_picture(nullptr, 0U, nullptr, nullptr); }},
    {"workbook_get_cell_style", [] { return fm_workbook_get_cell_style(nullptr, nullptr, nullptr, nullptr); }},
    {"workbook_get_cell_style_at", [] { return fm_workbook_get_cell_style_at(nullptr, 0U, nullptr); }},
    {"workbook_get_cell_style_count", [] { return fm_workbook_get_cell_style_count(nullptr, nullptr); }},
    {"workbook_get_cell_style_xf_at", [] { return fm_workbook_get_cell_style_xf_at(nullptr, 0U, nullptr); }},
    {"workbook_get_cell_style_xf_count", [] { return fm_workbook_get_cell_style_xf_count(nullptr, nullptr); }},
    {"workbook_get_cell_xf_at", [] { return fm_workbook_get_cell_xf_at(nullptr, 0U, nullptr); }},
    {"workbook_get_cell_xf_count", [] { return fm_workbook_get_cell_xf_count(nullptr, nullptr); }},
    {"workbook_get_compatibility_version", [] { return fm_workbook_get_compatibility_version(nullptr, nullptr); }},
    {"workbook_get_date1904", [] { return fm_workbook_get_date1904(nullptr, nullptr); }},
    {"workbook_get_defined_name", [] { return fm_workbook_get_defined_name(nullptr, nullptr, {}, nullptr, nullptr); }},
    {"workbook_get_defined_name_at", [] { return fm_workbook_get_defined_name_at(nullptr, 0U, nullptr); }},
    {"workbook_get_defined_name_count", [] { return fm_workbook_get_defined_name_count(nullptr, nullptr); }},
    {"workbook_get_diagnostics", [] { return fm_workbook_get_diagnostics(nullptr, nullptr); }},
    {"workbook_get_dxf_at", [] { return fm_workbook_get_dxf_at(nullptr, 0U, nullptr); }},
    {"workbook_get_dxf_count", [] { return fm_workbook_get_dxf_count(nullptr, nullptr); }},
    {"workbook_get_external_link_at", [] { return fm_workbook_get_external_link_at(nullptr, 0U, nullptr); }},
    {"workbook_get_external_link_count", [] { return fm_workbook_get_external_link_count(nullptr, nullptr); }},
    {"workbook_get_fill_at", [] { return fm_workbook_get_fill_at(nullptr, 0U, nullptr); }},
    {"workbook_get_fill_count", [] { return fm_workbook_get_fill_count(nullptr, nullptr); }},
    {"workbook_get_font_at", [] { return fm_workbook_get_font_at(nullptr, 0U, nullptr); }},
    {"workbook_get_font_count", [] { return fm_workbook_get_font_count(nullptr, nullptr); }},
    {"workbook_get_full_precision", [] { return fm_workbook_get_full_precision(nullptr, nullptr); }},
    {"workbook_get_host_function", [] { return fm_workbook_get_host_function(nullptr, nullptr, nullptr, nullptr); }},
    {"workbook_get_host_function_at", [] { return fm_workbook_get_host_function_at(nullptr, 0U, nullptr); }},
    {"workbook_get_host_function_count", [] { return fm_workbook_get_host_function_count(nullptr, nullptr); }},
    {"workbook_get_iterative", [] { return fm_workbook_get_iterative(nullptr, nullptr); }},
    {"workbook_get_location", [] { return fm_workbook_get_location(nullptr, nullptr, nullptr); }},
    {"workbook_get_memory_usage", [] { return fm_workbook_get_memory_usage(nullptr, nullptr); }},
    {"workbook_get_number_format", [] { return fm_workbook_get_number_format(nullptr, 0U, nullptr, nullptr); }},
    {"workbook_get_number_format_at", [] { return fm_workbook_get_number_format_at(nullptr, 0U, nullptr); }},
    {"workbook_get_number_format_count", [] { return fm_workbook_get_number_format_count(nullptr, nullptr); }},
    {"workbook_get_passthrough_at", [] { return fm_workbook_get_passthrough_at(nullptr, 0U, nullptr); }},
    {"workbook_get_passthrough_count", [] { return fm_workbook_get_passthrough_count(nullptr, nullptr); }},
    {"workbook_get_person", [] { return fm_workbook_get_person(nullptr, nullptr, nullptr, nullptr); }},
    {"workbook_get_person_at", [] { return fm_workbook_get_person_at(nullptr, 0U, nullptr); }},
    {"workbook_get_person_count", [] { return fm_workbook_get_person_count(nullptr, nullptr); }},
    {"workbook_get_pinned_now", [] { return fm_workbook_get_pinned_now(nullptr, nullptr, nullptr); }},
    {"workbook_get_pivot_cache_calculated_item_at",
     [] { return fm_workbook_get_pivot_cache_calculated_item_at(nullptr, 0U, 0U, nullptr); }},
    {"workbook_get_pivot_cache_calculated_item_count",
     [] { return fm_workbook_get_pivot_cache_calculated_item_count(nullptr, 0U, nullptr); }},
    {"workbook_get_pivot_cache_count", [] { return fm_workbook_get_pivot_cache_count(nullptr, nullptr); }},
    {"workbook_get_pivot_cache_field_count",
     [] { return fm_workbook_get_pivot_cache_field_count(nullptr, 0U, nullptr); }},
    {"workbook_get_pivot_cache_field_formula",
     [] { return fm_workbook_get_pivot_cache_field_formula(nullptr, 0U, 0U, nullptr, nullptr); }},
    {"workbook_get_pivot_cache_field_index",
     [] { return fm_workbook_get_pivot_cache_field_index(nullptr, 0U, nullptr, nullptr, nullptr); }},
    {"workbook_get_pivot_cache_field_name",
     [] { return fm_workbook_get_pivot_cache_field_name(nullptr, 0U, 0U, nullptr); }},
    {"workbook_get_pivot_cache_field_shared_item_count",
     [] { return fm_workbook_get_pivot_cache_field_shared_item_count(nullptr, 0U, 0U, nullptr); }},
    {"workbook_get_pivot_cache_field_shared_item_value",
     [] { return fm_workbook_get_pivot_cache_field_shared_item_value(nullptr, 0U, 0U, 0U, nullptr); }},
    {"workbook_get_pivot_cache_field_types",
     [] { return fm_workbook_get_pivot_cache_field_types(nullptr, 0U, 0U, nullptr); }},
    {"workbook_get_pivot_cache_id_at", [] { return fm_workbook_get_pivot_cache_id_at(nullptr, 0U, nullptr); }},
    {"workbook_get_pivot_cache_options", [] { return fm_workbook_get_pivot_cache_options(nullptr, 0U, nullptr); }},
    {"workbook_get_pivot_cache_record_count",
     [] { return fm_workbook_get_pivot_cache_record_count(nullptr, 0U, nullptr); }},
    {"workbook_get_pivot_cache_record_value",
     [] { return fm_workbook_get_pivot_cache_record_value(nullptr, 0U, 0U, 0U, nullptr); }},
    {"workbook_get_pivot_cache_worksheet_source",
     [] { return fm_workbook_get_pivot_cache_worksheet_source(nullptr, 0U, nullptr, nullptr); }},
    {"workbook_get_pivot_cache_worksheet_source_range",
     [] { return fm_workbook_get_pivot_cache_worksheet_source_range(nullptr, 0U, nullptr, nullptr); }},
    {"workbook_get_profile_id", [] { return fm_workbook_get_profile_id(nullptr, nullptr); }},
    {"workbook_get_ref_mode", [] { return fm_workbook_get_ref_mode(nullptr, nullptr); }},
    {"workbook_get_sheet_count", [] { return fm_workbook_get_sheet_count(nullptr, nullptr); }},
    {"workbook_get_sheet_index", [] { return fm_workbook_get_sheet_index(nullptr, nullptr, nullptr, nullptr); }},
    {"workbook_get_sheet_name", [] { return fm_workbook_get_sheet_name(nullptr, 0U, nullptr); }},
    {"workbook_get_table_index",
     [] { return fm_workbook_get_table_index(nullptr, nullptr, nullptr, nullptr, nullptr); }},
    {"workbook_get_table_style", [] { return fm_workbook_get_table_style(nullptr, nullptr, nullptr, nullptr); }},
    {"workbook_get_table_style_at", [] { return fm_workbook_get_table_style_at(nullptr, 0U, nullptr); }},
    {"workbook_get_table_style_count", [] { return fm_workbook_get_table_style_count(nullptr, nullptr); }},
    {"workbook_get_table_style_defaults", [] { return fm_workbook_get_table_style_defaults(nullptr, nullptr); }},
    {"workbook_get_theme_colors", [] { return fm_workbook_get_theme_colors(nullptr, nullptr, nullptr); }},
    {"workbook_get_theme_fonts", [] { return fm_workbook_get_theme_fonts(nullptr, nullptr); }},
    {"workbook_get_theme_script_font",
     [] { return fm_workbook_get_theme_script_font(nullptr, {}, nullptr, nullptr, nullptr); }},
    {"workbook_get_theme_script_font_at",
     [] { return fm_workbook_get_theme_script_font_at(nullptr, {}, 0U, nullptr, nullptr); }},
    {"workbook_get_theme_script_font_count",
     [] { return fm_workbook_get_theme_script_font_count(nullptr, {}, nullptr); }},
    {"workbook_get_workbook_protection", [] { return fm_workbook_get_workbook_protection(nullptr, nullptr, nullptr); }},
    {"workbook_has_dirty_cells", [] { return fm_workbook_has_dirty_cells(nullptr, nullptr); }},
    {"workbook_has_passthrough", [] { return fm_workbook_has_passthrough(nullptr, nullptr, nullptr); }},
    {"workbook_has_pending_host_calls", [] { return fm_workbook_has_pending_host_calls(nullptr, nullptr); }},
    {"workbook_is_pivot_cache_field_shared_item_date",
     [] { return fm_workbook_is_pivot_cache_field_shared_item_date(nullptr, 0U, 0U, 0U, nullptr); }},
    {"workbook_is_pivot_cache_record_value_date",
     [] { return fm_workbook_is_pivot_cache_record_value_date(nullptr, 0U, 0U, 0U, nullptr); }},
    {"workbook_move_pivot_cache_calculated_item",
     [] { return fm_workbook_move_pivot_cache_calculated_item(nullptr, 0U, 0U, 0U); }},
    {"workbook_move_sheet", [] { return fm_workbook_move_sheet(nullptr, 0U, 0U); }},
    {"workbook_parse_reference", [] { return fm_workbook_parse_reference(nullptr, nullptr, nullptr, nullptr); }},
    {"workbook_post_host_failure", [] { return fm_workbook_post_host_failure(nullptr, 0U, nullptr); }},
    {"workbook_post_host_result_array",
     [] { return fm_workbook_post_host_result_array(nullptr, 0U, 0U, 0U, nullptr, {}); }},
    {"workbook_post_host_result_value", [] { return fm_workbook_post_host_result_value(nullptr, 0U, nullptr, {}); }},
    {"workbook_recalc", [] { return fm_workbook_recalc(nullptr); }},
    {"workbook_recalc_data_tables", [] { return fm_workbook_recalc_data_tables(nullptr); }},
    {"workbook_recalc_full", [] { return fm_workbook_recalc_full(nullptr); }},
    {"workbook_recalc_full_parallel", [] { return fm_workbook_recalc_full_parallel(nullptr, 0U, nullptr); }},
    {"workbook_recalc_parallel", [] { return fm_workbook_recalc_parallel(nullptr, 0U, nullptr); }},
    {"workbook_refresh_pivot_cache", [] { return fm_workbook_refresh_pivot_cache(nullptr, 0U); }},
    {"workbook_remove_cell_style", [] { return fm_workbook_remove_cell_style(nullptr, nullptr); }},
    {"workbook_remove_defined_name", [] { return fm_workbook_remove_defined_name(nullptr, nullptr, {}); }},
    {"workbook_remove_host_function", [] { return fm_workbook_remove_host_function(nullptr, nullptr); }},
    {"workbook_remove_person", [] { return fm_workbook_remove_person(nullptr, nullptr); }},
    {"workbook_remove_pivot_cache", [] { return fm_workbook_remove_pivot_cache(nullptr, 0U); }},
    {"workbook_remove_pivot_cache_calculated_field",
     [] { return fm_workbook_remove_pivot_cache_calculated_field(nullptr, 0U, 0U); }},
    {"workbook_remove_pivot_cache_calculated_item",
     [] { return fm_workbook_remove_pivot_cache_calculated_item(nullptr, 0U, 0U); }},
    {"workbook_remove_sheet", [] { return fm_workbook_remove_sheet(nullptr, 0U); }},
    {"workbook_remove_table_style", [] { return fm_workbook_remove_table_style(nullptr, nullptr); }},
    {"workbook_rename_sheet", [] { return fm_workbook_rename_sheet(nullptr, 0U, nullptr); }},
    {"workbook_reset_theme", [] { return fm_workbook_reset_theme(nullptr); }},
    {"workbook_resolve_color", [] { return fm_workbook_resolve_color(nullptr, nullptr, {}, nullptr, nullptr); }},
    {"workbook_resolve_defined_name_key",
     [] { return fm_workbook_resolve_defined_name_key(nullptr, nullptr, nullptr, nullptr); }},
    {"workbook_resolve_table_runtime_id",
     [] { return fm_workbook_resolve_table_runtime_id(nullptr, 0U, nullptr, nullptr); }},
    {"workbook_save", [] { return fm_workbook_save(nullptr, {}, nullptr, nullptr); }},
    {"workbook_save_theme", [] { return fm_workbook_save_theme(nullptr, nullptr, nullptr); }},
    {"workbook_save_with_diagnostics",
     [] { return fm_workbook_save_with_diagnostics(nullptr, {}, nullptr, nullptr, nullptr); }},
    {"workbook_set_active_sheet", [] { return fm_workbook_set_active_sheet(nullptr, 0U); }},
    {"workbook_set_border", [] { return fm_workbook_set_border(nullptr, 0U, nullptr); }},
    {"workbook_set_calc_mode", [] { return fm_workbook_set_calc_mode(nullptr, {}); }},
    {"workbook_set_calc_on_save", [] { return fm_workbook_set_calc_on_save(nullptr, {}); }},
    {"workbook_set_cell_style", [] { return fm_workbook_set_cell_style(nullptr, nullptr); }},
    {"workbook_set_cell_style_xf", [] { return fm_workbook_set_cell_style_xf(nullptr, 0U, nullptr); }},
    {"workbook_set_cell_xf", [] { return fm_workbook_set_cell_xf(nullptr, 0U, nullptr); }},
    {"workbook_set_compatibility_version", [] { return fm_workbook_set_compatibility_version(nullptr, {}); }},
    {"workbook_set_date1904", [] { return fm_workbook_set_date1904(nullptr, {}); }},
    {"workbook_set_default_font", [] { return fm_workbook_set_default_font(nullptr, nullptr); }},
    {"workbook_set_defined_name", [] { return fm_workbook_set_defined_name(nullptr, nullptr); }},
    {"workbook_set_dxf", [] { return fm_workbook_set_dxf(nullptr, 0U, nullptr); }},
    {"workbook_set_fill", [] { return fm_workbook_set_fill(nullptr, 0U, nullptr); }},
    {"workbook_set_font", [] { return fm_workbook_set_font(nullptr, 0U, nullptr); }},
    {"workbook_set_full_precision", [] { return fm_workbook_set_full_precision(nullptr, {}); }},
    {"workbook_set_host_result_listener", [] { return fm_workbook_set_host_result_listener(nullptr, {}, nullptr); }},
    {"workbook_set_iterative_progress", [] { return fm_workbook_set_iterative_progress(nullptr, {}, nullptr); }},
    {"workbook_set_location", [] { return fm_workbook_set_location(nullptr, nullptr); }},
    {"workbook_set_pinned_now", [] { return fm_workbook_set_pinned_now(nullptr, nullptr); }},
    {"workbook_set_pivot_cache_calculated_field_formula",
     [] { return fm_workbook_set_pivot_cache_calculated_field_formula(nullptr, 0U, 0U, nullptr); }},
    {"workbook_set_pivot_cache_calculated_item_formula",
     [] { return fm_workbook_set_pivot_cache_calculated_item_formula(nullptr, 0U, 0U, nullptr); }},
    {"workbook_set_pivot_cache_record_blank",
     [] { return fm_workbook_set_pivot_cache_record_blank(nullptr, 0U, 0U, 0U); }},
    {"workbook_set_pivot_cache_record_bool",
     [] { return fm_workbook_set_pivot_cache_record_bool(nullptr, 0U, 0U, 0U, {}); }},
    {"workbook_set_pivot_cache_record_date",
     [] { return fm_workbook_set_pivot_cache_record_date(nullptr, 0U, 0U, 0U, 0.0); }},
    {"workbook_set_pivot_cache_record_error",
     [] { return fm_workbook_set_pivot_cache_record_error(nullptr, 0U, 0U, 0U, {}); }},
    {"workbook_set_pivot_cache_record_number",
     [] { return fm_workbook_set_pivot_cache_record_number(nullptr, 0U, 0U, 0U, 0.0); }},
    {"workbook_set_pivot_cache_record_text",
     [] { return fm_workbook_set_pivot_cache_record_text(nullptr, 0U, 0U, 0U, nullptr); }},
    {"workbook_set_pivot_cache_worksheet_source",
     [] { return fm_workbook_set_pivot_cache_worksheet_source(nullptr, 0U, nullptr); }},
    {"workbook_set_profile_id", [] { return fm_workbook_set_profile_id(nullptr, nullptr); }},
    {"workbook_set_ref_mode", [] { return fm_workbook_set_ref_mode(nullptr, {}); }},
    {"workbook_set_table_style", [] { return fm_workbook_set_table_style(nullptr, nullptr); }},
    {"workbook_set_theme_colors", [] { return fm_workbook_set_theme_colors(nullptr, nullptr); }},
    {"workbook_set_theme_fonts", [] { return fm_workbook_set_theme_fonts(nullptr, nullptr); }},
    {"workbook_set_theme_script_font", [] { return fm_workbook_set_theme_script_font(nullptr, {}, nullptr, nullptr); }},
    {"workbook_set_workbook_protection", [] { return fm_workbook_set_workbook_protection(nullptr, nullptr); }},
    {"workbook_update_iterative", [] { return fm_workbook_update_iterative(nullptr, nullptr); }},
    {"workbook_update_pivot_cache_options",
     [] { return fm_workbook_update_pivot_cache_options(nullptr, 0U, nullptr); }},
    {"workbook_update_table_style_defaults", [] { return fm_workbook_update_table_style_defaults(nullptr, nullptr); }},
};

}  // namespace

TEST(FormulonCApiNullWorkbook, SheetScopedEntriesReportTheWorkbookArgument) {
  ExpectNullWorkbook(fm_sheet_set_cell_phonetic(nullptr, 0U, 0U, 0U, "x"), "set_cell_phonetic");
  ExpectNullWorkbook(fm_sheet_update_picture(nullptr, 0U, 1U, nullptr, nullptr), "update_picture");
  ExpectNullWorkbook(fm_sheet_set_cell_picture(nullptr, 0U, 0U, 0U, nullptr), "set_cell_picture");
  ExpectNullWorkbook(fm_sheet_set_pivot_field_axis(nullptr, 0U, 0U, 0U, FM_PIVOT_AXIS_ABSENT), "set_pivot_field_axis");
  ExpectNullWorkbook(fm_sheet_remove_pivot_filter(nullptr, 0U, 0U, 0U), "remove_pivot_filter");
  ExpectNullWorkbook(fm_sheet_set_pivot_field_date_group(nullptr, 0U, 0U, 0U, nullptr), "set_pivot_field_date_group");
  ExpectNullWorkbook(fm_sheet_set_pivot_field_numeric_group(nullptr, 0U, 0U, 0U, nullptr),
                     "set_pivot_field_numeric_group");
  ExpectNullWorkbook(fm_sheet_set_pivot_report_layout(nullptr, 0U, 0U, FM_PIVOT_REPORT_LAYOUT_COMPACT),
                     "set_pivot_report_layout");
  ExpectNullWorkbook(fm_sheet_update_shape(nullptr, 0U, 1U, nullptr, nullptr), "update_shape");
  ExpectNullWorkbook(fm_sheet_update_slicer(nullptr, 0U, 1U, nullptr, nullptr), "update_slicer");
  ExpectNullWorkbook(fm_sheet_set_cell_xf_index(nullptr, 0U, 0U, 0U, 0U), "set_cell_xf_index");
  ExpectNullWorkbook(fm_sheet_reset_cell_xf_index(nullptr, 0U, 0U, 0U), "reset_cell_xf_index");
  ExpectNullWorkbook(fm_workbook_set_active_sheet(nullptr, 0U), "workbook_set_active_sheet");
}

TEST(FormulonCApiNullWorkbook, EntriesNameTheWorkbookBeforeAnyOtherPointer) {
  // Every other pointer is NULL too: the workbook is checked first, so its name is the answer.
  for (const NullWorkbookCase& c : kNullWorkbookCases) {
    ExpectNullWorkbook(c.call(), c.entry);
  }
}

TEST(FormulonCApiNullWorkbook, PivotEntriesKeepTheGeneralTextForOtherPointers) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const auto expect_general = [](fm_status_t status, const char* entry) {
    EXPECT_EQ(status, kNullPointer) << entry;
    const char* message = fm_get_last_error_message();
    EXPECT_EQ(std::string(message != nullptr ? message : ""), "a required argument must not be NULL") << entry;
  };
  expect_general(fm_sheet_add_pivot(wb.handle, 0U, nullptr, nullptr), "add_pivot");
  expect_general(fm_sheet_rename_pivot(wb.handle, 0U, 0U, nullptr), "rename_pivot");
  expect_general(fm_sheet_show_pivot_details(wb.handle, 0U, 0U, 0U, 0U, nullptr), "show_pivot_details");
  int32_t present = 0;
  expect_general(fm_sheet_get_pivot_index(wb.handle, 0U, "p", &present, nullptr), "get_pivot_index");
  expect_general(fm_sheet_get_pivot_cache_id(wb.handle, 0U, 0U, nullptr), "get_pivot_cache_id");
  expect_general(fm_sheet_get_pivot_row_field_order(wb.handle, 0U, 0U, nullptr, 0U, nullptr),
                 "get_pivot_row_field_order");
  expect_general(fm_sheet_get_pivot_page_field_order(wb.handle, 0U, 0U, nullptr, 0U, nullptr),
                 "get_pivot_page_field_order");
  expect_general(fm_sheet_get_pivot_field_count(wb.handle, 0U, 0U, nullptr), "get_pivot_field_count");
  expect_general(fm_sheet_get_pivot_layout(wb.handle, 0U, 0U, nullptr), "get_pivot_layout");
  expect_general(fm_sheet_add_pivot_filter(wb.handle, 0U, 0U, nullptr, nullptr), "add_pivot_filter");
  expect_general(fm_sheet_get_pivot_style_options(wb.handle, 0U, 0U, &present, nullptr), "get_pivot_style_options");
  // An out array with a capacity and a NULL count are both NULL: the general text answers either way.
  expect_general(fm_sheet_get_pivot_page_field_order(wb.handle, 0U, 0U, nullptr, 1U, nullptr),
                 "get_pivot_page_field_order with capacity");
  expect_general(fm_sheet_get_pivot_row_field_order(wb.handle, 0U, 0U, nullptr, 1U, nullptr),
                 "get_pivot_row_field_order with capacity");
  std::size_t count = 0U;
  expect_general(fm_sheet_get_pivot_column_field_order(wb.handle, 0U, 0U, nullptr, 1U, &count),
                 "get_pivot_column_field_order with capacity");
  expect_general(fm_sheet_set_pivot_field_subtotal_functions(wb.handle, 0U, 0U, 0U, nullptr, 1U),
                 "set_pivot_field_subtotal_functions");
  expect_general(fm_sheet_update_pivot_field(wb.handle, 0U, 0U, 0U, nullptr), "update_pivot_field");
}

TEST(FormulonCApiNullWorkbook, GeneratedCountGettersNameTheWorkbookBeforeTheCount) {
  ExpectNullWorkbook(fm_sheet_get_cell_count(nullptr, 0U, nullptr), "sheet_get_cell_count");
  ExpectNullWorkbook(fm_sheet_get_pivot_count(nullptr, 0U, nullptr), "sheet_get_pivot_count");
  ExpectNullWorkbook(fm_workbook_get_sheet_count(nullptr, nullptr), "workbook_get_sheet_count");
  ExpectNullWorkbook(fm_workbook_get_border_count(nullptr, nullptr), "workbook_get_border_count");
  ExpectNullWorkbook(fm_workbook_get_cell_xf_count(nullptr, nullptr), "workbook_get_cell_xf_count");
  ExpectNullWorkbook(fm_workbook_get_fill_count(nullptr, nullptr), "workbook_get_fill_count");
  ExpectNullWorkbook(fm_workbook_get_font_count(nullptr, nullptr), "workbook_get_font_count");

  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const auto expect_general = [](fm_status_t status, const char* entry) {
    EXPECT_EQ(status, kNullPointer) << entry;
    const char* message = fm_get_last_error_message();
    EXPECT_EQ(std::string(message != nullptr ? message : ""), "a required argument must not be NULL") << entry;
  };
  expect_general(fm_sheet_get_cell_count(wb.handle, 0U, nullptr), "sheet_get_cell_count");
  expect_general(fm_sheet_get_pivot_count(wb.handle, 0U, nullptr), "sheet_get_pivot_count");
  expect_general(fm_workbook_get_sheet_count(wb.handle, nullptr), "workbook_get_sheet_count");
  expect_general(fm_workbook_get_border_count(wb.handle, nullptr), "workbook_get_border_count");
  expect_general(fm_workbook_get_cell_xf_count(wb.handle, nullptr), "workbook_get_cell_xf_count");
  expect_general(fm_workbook_get_fill_count(wb.handle, nullptr), "workbook_get_fill_count");
  expect_general(fm_workbook_get_font_count(wb.handle, nullptr), "workbook_get_font_count");
}

// A non-NULL placeholder for an opaque handle an entry point must clear.
template <typename T>
T* Sentinel() {
  return reinterpret_cast<T*>(static_cast<std::uintptr_t>(1));
}

TEST(FormulonCApiNullWorkbook, OutResetsStillRunBeforeTheWorkbookCheck) {
  fm_cell_rect_t range{0U, 0U, 0U, 0U};
  std::size_t count = 7U;
  ExpectNullWorkbook(fm_sheet_get_show_phonetic_cells(nullptr, 0U, &range, nullptr, 0U, &count),
                     "get_show_phonetic_cells");
  EXPECT_EQ(count, 0U);
  count = 7U;
  ExpectNullWorkbook(fm_sheet_get_cell_xf_indices(nullptr, 0U, &range, nullptr, 0U, &count), "get_cell_xf_indices");
  EXPECT_EQ(count, 0U);
  uint8_t* bytes = reinterpret_cast<uint8_t*>(&range);
  std::size_t len = 7U;
  ExpectNullWorkbook(fm_sheet_snapshot_range_xfs(nullptr, 0U, &range, &bytes, &len), "snapshot_range_xfs");
  EXPECT_EQ(bytes, nullptr);
  EXPECT_EQ(len, 0U);

  fm_cell_range_t* cells = Sentinel<fm_cell_range_t>();
  ExpectNullWorkbook(fm_sheet_get_cells_in_range(nullptr, 0U, &range, 0U, 0U, &cells), "get_cells_in_range");
  EXPECT_EQ(cells, nullptr);
  cells = Sentinel<fm_cell_range_t>();
  ExpectNullWorkbook(fm_sheet_get_invalid_cells(nullptr, 0U, 0U, 0U, &cells), "get_invalid_cells");
  EXPECT_EQ(cells, nullptr);
  fm_pagination_t* pages = Sentinel<fm_pagination_t>();
  ExpectNullWorkbook(fm_sheet_paginate(nullptr, 0U, &pages), "paginate");
  EXPECT_EQ(pages, nullptr);
  fm_cf_results_t* cf = Sentinel<fm_cf_results_t>();
  ExpectNullWorkbook(fm_sheet_evaluate_cf_range(nullptr, 0U, &range, nullptr, &cf), "evaluate_cf_range");
  EXPECT_EQ(cf, nullptr);
  fm_cell_nodes_t* nodes = Sentinel<fm_cell_nodes_t>();
  ExpectNullWorkbook(fm_sheet_get_precedents(nullptr, 0U, 0U, 0U, 1U, &nodes), "get_precedents");
  EXPECT_EQ(nodes, nullptr);
  nodes = Sentinel<fm_cell_nodes_t>();
  ExpectNullWorkbook(fm_sheet_get_dependents(nullptr, 0U, 0U, 0U, 1U, &nodes), "get_dependents");
  EXPECT_EQ(nodes, nullptr);
  int32_t present = 7;
  const char* text = "x";
  ExpectNullWorkbook(fm_sheet_get_lambda_text(nullptr, 0U, 0U, 0U, &present, &text), "get_lambda_text");
  EXPECT_EQ(present, 0);
  EXPECT_EQ(text, nullptr);
  present = 7;
  uint32_t object_id = 7U;
  ExpectNullWorkbook(fm_sheet_get_chartsheet_chart(nullptr, 0U, &present, &object_id), "get_chartsheet_chart");
  EXPECT_EQ(present, 0);
  EXPECT_EQ(object_id, 0U);
  present = 7;
  fm_chart_t* chart = Sentinel<fm_chart_t>();
  ExpectNullWorkbook(fm_sheet_get_chart(nullptr, 0U, 1U, &present, &chart), "get_chart");
  EXPECT_EQ(present, 0);
  EXPECT_EQ(chart, nullptr);
  present = 7;
  fm_chart_data_t* data = Sentinel<fm_chart_data_t>();
  ExpectNullWorkbook(fm_sheet_get_chart_data(nullptr, 0U, 1U, &present, &data), "get_chart_data");
  EXPECT_EQ(present, 0);
  EXPECT_EQ(data, nullptr);
  present = 7;
  data = Sentinel<fm_chart_data_t>();
  fm_chart_preview_overrides_spec_t overrides = FM_STRUCT_INIT(fm_chart_preview_overrides_spec_t);
  ExpectNullWorkbook(fm_sheet_get_chart_preview(nullptr, 0U, 1U, &overrides, &present, &data), "get_chart_preview");
  EXPECT_EQ(present, 0);
  EXPECT_EQ(data, nullptr);
  fm_read_diagnostics_info_t diagnostics = FM_STRUCT_INIT(fm_read_diagnostics_info_t);
  diagnostics.skipped_feature_count = 7U;
  ExpectNullWorkbook(fm_workbook_get_diagnostics(nullptr, &diagnostics), "get_diagnostics");
  EXPECT_EQ(diagnostics.skipped_feature_count, 0U);
}

TEST(FormulonCApiNullWorkbook, EntriesKeepTheirTextForOtherPointers) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  const auto expect_text = [](fm_status_t status, const char* text, const char* entry) {
    EXPECT_EQ(status, kNullPointer) << entry;
    const char* message = fm_get_last_error_message();
    EXPECT_EQ(std::string(message != nullptr ? message : ""), text) << entry;
  };
  constexpr const char* kGeneral = "a required argument must not be NULL";
  expect_text(fm_workbook_get_calc_mode(wb.handle, nullptr), kGeneral, "get_calc_mode");
  expect_text(fm_workbook_get_date1904(wb.handle, nullptr), kGeneral, "get_date1904");
  expect_text(fm_sheet_get_value(wb.handle, 0U, 0U, 0U, nullptr), kGeneral, "get_value");
  expect_text(fm_sheet_get_precedents(wb.handle, 0U, 0U, 0U, 0U, nullptr), "out must not be NULL", "get_precedents");
  expect_text(fm_workbook_set_theme_fonts(wb.handle, nullptr), kGeneral, "set_theme_fonts");
  fm_theme_fonts_t fonts{};
  fonts.struct_size = sizeof(fonts);
  expect_text(fm_workbook_set_theme_fonts(wb.handle, &fonts), kGeneral, "set_theme_fonts with a NULL face");
  int32_t present = 0;
  expect_text(fm_workbook_get_cell_picture(wb.handle, 1U, &present, nullptr), "out must not be NULL",
              "workbook_get_cell_picture");
  expect_text(fm_sheet_remove_validation(wb.handle, 0U, nullptr), "id must not be NULL", "remove_validation");
  expect_text(fm_sheet_update_validation(wb.handle, 0U, "v", nullptr), "patch must not be NULL", "update_validation");
  expect_text(fm_sheet_add_data_table(wb.handle, 0U, nullptr, nullptr), "spec must not be NULL", "add_data_table");
  expect_text(fm_workbook_get_font_at(wb.handle, 0U, nullptr), kGeneral, "get_font_at");
  expect_text(fm_workbook_get_memory_usage(wb.handle, nullptr), kGeneral, "get_memory_usage");
  fm_table_style_t style = FM_STRUCT_INIT(fm_table_style_t);
  expect_text(fm_workbook_set_table_style(wb.handle, &style), kGeneral, "set_table_style with a NULL name");
  expect_text(fm_sheet_set_range_xf_index(wb.handle, 0U, nullptr, 0U), "range must not be NULL", "set_range_xf_index");
}
