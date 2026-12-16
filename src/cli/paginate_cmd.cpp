#include <cstddef>
#include <cstdint>
#include <optional>
#include <ostream>
#include <string>
#include <string_view>
#include <vector>

#include "c_api/formulon_c.h"
#include "cli/c_api_raii.h"
#include "cli/cli.h"
#include "cli/diagnostics.h"
#include "cli/file_io.h"
#include "cli/render.h"
#include "cli/workbook_load.h"

namespace formulon::cli {
namespace {

void print_paginate_usage(std::ostream& out) {
  out << "Usage: formulon paginate [--sheet <name | index>] [--json] [--] <in | ->\n"
      << "\n"
      << "Resolve a worksheet's print area, automatic page breaks, and physical page count.\n"
      << "--sheet takes a sheet name or a zero-based index and defaults to the first sheet. printArea lists A1 ranges "
         "(e.g. B2:D5);\n"
      << "break positions are zero-based. <in> is an xlsx or xlsb file; '-' reads stdin.\n"
      << "  --json       print the same keys as one JSON object {\"format\":1,\"sheets\":[...]}; \"format\" is the "
         "schema version\n"
      << "  --           end options; the next token is the input path\n";
  print_shared_options(out);
}

}  // namespace

int run_paginate(const ArgList& args, std::ostream& out, std::ostream& err) {
  std::optional<std::string> input_path;
  std::optional<std::string> sheet_spec;
  bool want_json = false;
  SharedOptions shared;
  const std::optional<int> early_exit = parse_arguments(
      args, shared, print_paginate_usage, "paginate", out, err,
      [&](std::string_view arg, std::size_t& i, bool options_ended) {
        if (!options_ended && arg == "--json") {
          want_json = true;
          return true;
        }
        if (!options_ended && arg == "--sheet") {
          const auto value = take_option_value(args, i, "paginate", arg, "a sheet name or index", err);
          if (!value.has_value()) {
            return false;
          }
          sheet_spec.emplace(*value);
          return true;
        }
        return take_positional(input_path, arg, options_ended, "paginate", "input path", err, /*allow_dash=*/true);
      });
  if (early_exit.has_value()) {
    return *early_exit;
  }
  if (!input_path.has_value()) {
    return missing_positional("paginate", "input path", print_paginate_usage, err);
  }

  WorkbookGuard workbook;
  if (const auto status = load_workbook_file(*input_path, shared, workbook, err, "paginate"); status != 0) {
    return status;
  }
  if (auto rc = set_calc_mode(workbook.handle, FM_CALC_MODE_MANUAL, err, "paginate"); rc != 0) {
    return rc;
  }
  std::size_t sheet_index = 0;
  if (sheet_spec.has_value()) {
    if (auto rc = resolve_sheet(workbook.handle, *sheet_spec, &sheet_index, err, "paginate"); rc != 0) {
      return rc;
    }
  }
  PaginationGuard pagination;
  if (const auto status = fm_sheet_paginate(workbook.handle, sheet_index, &pagination.handle); status != 0) {
    return fail_with_last_error(err, "paginate", status);
  }

  std::size_t page_count = 0;
  if (const auto status = fm_pagination_get_page_count(pagination.handle, &page_count); status != 0) {
    return fail_with_last_error(err, "paginate", status);
  }
  const char* sheet_name = nullptr;
  if (const auto status = fm_workbook_get_sheet_name(workbook.handle, sheet_index, &sheet_name); status != 0) {
    return fail_with_last_error(err, "paginate", status);
  }
  // Collects `count_fn` / `at_fn` records of one kind as the strings `format` makes of them.
  const auto collect = [&](std::vector<std::string>& items, auto record, auto format, auto count_fn,
                           auto at_fn) -> int {
    std::size_t count = 0;
    if (const auto status = count_fn(pagination.handle, &count); status != 0) {
      return fail_with_last_error(err, "paginate", status);
    }
    for (std::size_t i = 0; i < count; ++i) {
      auto entry = record;
      if (const auto status = at_fn(pagination.handle, i, &entry); status != 0) {
        return fail_with_last_error(err, "paginate", status);
      }
      items.push_back(format(entry));
    }
    return 0;
  };
  const auto rect_text = [](const fm_cell_rect_t& rect) { return format_range_a1(rect); };
  std::vector<std::string> print_areas;
  std::vector<std::string> row_breaks;
  std::vector<std::string> column_breaks;
  std::vector<std::string> pages;
  if (const auto rc = collect(print_areas, fm_cell_rect_t{}, rect_text, fm_pagination_get_print_area_count,
                              fm_pagination_get_print_area_at);
      rc != 0) {
    return rc;
  }
  if (const auto rc = collect(
          row_breaks, FM_STRUCT_INIT(fm_row_break_t), [](const fm_row_break_t& b) { return std::to_string(b.row); },
          fm_pagination_get_row_break_count, fm_pagination_get_row_break_at);
      rc != 0) {
    return rc;
  }
  if (const auto rc = collect(
          column_breaks, FM_STRUCT_INIT(fm_column_break_t),
          [](const fm_column_break_t& b) { return std::to_string(b.col); }, fm_pagination_get_column_break_count,
          fm_pagination_get_column_break_at);
      rc != 0) {
    return rc;
  }
  for (std::size_t i = 0; i < page_count; ++i) {
    fm_page_layout_info_t page = FM_STRUCT_INIT(fm_page_layout_info_t);
    if (const auto status = fm_pagination_get_page_at(pagination.handle, i, &page); status != 0) {
      return fail_with_last_error(err, "paginate", status);
    }
    pages.push_back(format_range_a1(page.rect));
  }

  const auto join = [](const std::vector<std::string>& items, bool quote) {
    std::string joined;
    for (std::size_t i = 0; i < items.size(); ++i) {
      if (i != 0) {
        joined.push_back(',');
      }
      joined += quote ? '"' + items[i] + '"' : items[i];
    }
    return joined;
  };
  if (want_json) {
    std::string page_objects;
    for (std::size_t i = 0; i < pages.size(); ++i) {
      page_objects += (i != 0 ? ",{\"range\":\"" : "{\"range\":\"") + pages[i] + "\"}";
    }
    out << "{\"format\":1,\"sheets\":[{\"name\":" << render_json_string(view_or_empty(sheet_name))
        << ",\"pageCount\":" << page_count << ",\"printArea\":[" << join(print_areas, true) << "],\"rowBreaks\":["
        << join(row_breaks, false) << "],\"columnBreaks\":[" << join(column_breaks, false) << "],\"pages\":["
        << page_objects << "]}]}\n";
    return flush_output(out, err, "paginate");
  }
  out << "name=" << view_or_empty(sheet_name) << '\n'
      << "pageCount=" << page_count << '\n'
      << "printArea=" << join(print_areas, false) << '\n'
      << "rowBreaks=" << join(row_breaks, false) << '\n'
      << "columnBreaks=" << join(column_breaks, false) << '\n'
      << "pages=" << join(pages, false) << '\n';
  return flush_output(out, err, "paginate");
}

}  // namespace formulon::cli
