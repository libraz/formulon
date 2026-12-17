//
// Row / column / cell insert and delete through the C ABI on a large book:
// a block of numbers, `--rows` x 25 formulas over it, a second sheet whose
// formulas read the first, and optional defined names, conditional formats,
// data validations, tables and hyperlinks spread over the block.
//
// Each step inserts a band and deletes it again, so the book returns to its
// shape; the output is one line of per-step milliseconds per repetition, then
// the per-step minimum. `--step <name>` builds the book once and repeats only
// that step `--reps` times, for a sampling profiler.
//
// `--shifted-names <n>` adds a third sheet Data and n names over it, each read
// by one formula on Sheet2: even names span rows the edit band moves, odd
// names lie above it. The extra `names` step edits rows of Data, so the names
// change while the block reads none of them.
//
// Flags: --rows <n> (default 4000), --names <n>, --shifted-names <n>,
// --cf <n>, --dv <n>, --tables <n>, --links <n>, --reps <n> (default 5),
// --manual (manual calculation, so the edit is timed without the recalc it
// schedules).
//
// Not part of the regression gate: a profiling and A/B tool.

#include <chrono>
#include <cstdint>
#include <cstdio>
#include <cstdlib>
#include <cstring>
#include <map>
#include <string>
#include <vector>

#include "c_api/formulon_c.h"

namespace {

constexpr std::uint32_t kCols = 25U;
// Rows of the cross-sheet formulas on the second sheet.
constexpr std::uint32_t kSecondSheetRows = 1000U;
// First column right of the formula block, for tables.
constexpr std::uint32_t kSideCol = 2U * kCols + 2U;
// Each edit moves this many rows / columns starting at row / column 10.
constexpr std::uint32_t kBandFirst = 10U;
constexpr std::uint32_t kBandSize = 14U;
// The sheet `--shifted-names` adds, after Sheet1 and Sheet2.
constexpr std::size_t kDataSheet = 2U;
// Column of Sheet2 that holds the readers of the shifted names.
constexpr std::uint32_t kNameReaderCol = 2U;

struct Options {
  std::uint32_t rows = 4000U;
  std::uint32_t names = 0U;
  std::uint32_t shifted_names = 0U;
  std::uint32_t cf = 0U;
  std::uint32_t dv = 0U;
  std::uint32_t tables = 0U;
  std::uint32_t links = 0U;
  bool manual = false;
};

void check(fm_status_t rc, const char* what) {
  if (rc != 0) {
    std::fprintf(stderr, "bench_structural_edit: %s failed with status %d\n", what, static_cast<int>(rc));
    std::exit(1);
  }
}

std::string a1(std::uint32_t row, std::uint32_t col) {
  std::string letters;
  for (std::uint32_t c = col + 1U; c > 0U; c = (c - 1U) / 26U) {
    letters.insert(letters.begin(), static_cast<char>('A' + (c - 1U) % 26U));
  }
  return letters + std::to_string(row + 1U);
}

void add_names(fm_workbook_t* wb, const Options& o) {
  for (std::uint32_t i = 0; i < o.names; ++i) {
    const std::string name = "Rate" + std::to_string(i);
    const std::string body = "=Sheet1!$A$" + std::to_string(i % o.rows + 1U);
    fm_defined_name_t def = FM_STRUCT_INIT(fm_defined_name_t);
    def.name = name.c_str();
    def.formula = body.c_str();
    def.local_sheet_id = FM_DEFINED_NAME_SCOPE_WORKBOOK;
    check(fm_workbook_set_defined_name(wb, &def), "set_defined_name");
  }
}

void fill_block(fm_workbook_t* wb, const Options& o) {
  for (std::uint32_t r = 0; r < o.rows; ++r) {
    for (std::uint32_t c = 0; c < kCols; ++c) {
      check(fm_sheet_set_number(wb, 0, r, c, static_cast<double>(r * kCols + c) + 0.5), "set_number");
    }
  }
  std::string f;
  for (std::uint32_t r = 0; r < o.rows; ++r) {
    const std::string n = std::to_string(r + 1U);
    for (std::uint32_t c = 0; c < kCols; ++c) {
      f = "=" + a1(r, c) + "*2+SUM($A" + n + ":$E" + n + ")";
      if (o.names != 0U) {
        f += "+Rate" + std::to_string((r * kCols + c) % o.names);
      }
      check(fm_sheet_set_formula(wb, 0, r, c + kCols, f.c_str()), "set_formula");
    }
  }
  std::size_t second = 0;
  check(fm_workbook_add_sheet(wb, "Sheet2", 1U, &second), "add_sheet");
  for (std::uint32_t r = 0; r < kSecondSheetRows; ++r) {
    const std::uint32_t src = r * (o.rows / kSecondSheetRows + 1U) % o.rows;
    f = "=Sheet1!" + a1(src, 0) + "+SUM(Sheet1!$B$1:$B$" + std::to_string(o.rows) + ")";
    check(fm_sheet_set_formula(wb, second, r, 0, f.c_str()), "set_formula");
  }
}

void add_shifted_names(fm_workbook_t* wb, const Options& o) {
  if (o.shifted_names == 0U) {
    return;
  }
  std::size_t data = 0;
  check(fm_workbook_add_sheet(wb, "Data", kDataSheet, &data), "add_sheet");
  for (std::uint32_t r = 0; r < kBandFirst + 2U * kBandSize; ++r) {
    check(fm_sheet_set_number(wb, data, r, 0, static_cast<double>(r) + 1.0), "set_number");
  }
  for (std::uint32_t i = 0; i < o.shifted_names; ++i) {
    const std::string name = "Shift" + std::to_string(i);
    // Even: from the row above the band into it, so an insert at the band grows the range.
    const std::string body = i % 2U == 0U ? "=Data!$A$" + std::to_string(kBandFirst) + ":$A$" +
                                                std::to_string(kBandFirst + 1U + i / 2U % kBandSize)
                                          : "=Data!$A$" + std::to_string(1U + i % (kBandFirst - 1U));
    fm_defined_name_t def = FM_STRUCT_INIT(fm_defined_name_t);
    def.name = name.c_str();
    def.formula = body.c_str();
    def.local_sheet_id = FM_DEFINED_NAME_SCOPE_WORKBOOK;
    check(fm_workbook_set_defined_name(wb, &def), "set_defined_name");
    const std::string reader = "=SUM(" + name + ")";
    check(fm_sheet_set_formula(wb, 1, i, kNameReaderCol, reader.c_str()), "set_formula");
  }
}

void add_cf(fm_workbook_t* wb, const Options& o) {
  for (std::uint32_t i = 0; i < o.cf; ++i) {
    const std::uint32_t row = i * 7U % o.rows;
    const std::uint32_t col = i % kCols;
    const fm_cell_rect_t range{row, col, row + 5U, col + 3U};
    const std::string formula = "=" + a1(row, col) + ">" + std::to_string(i);
    fm_cf_rule_t rule = FM_STRUCT_INIT(fm_cf_rule_t);
    rule.type = FM_CF_RULE_TYPE_EXPRESSION;
    rule.ranges = &range;
    rule.range_count = 1U;
    rule.formula1 = formula.c_str();
    const char* id = nullptr;
    check(fm_sheet_add_cf_rule(wb, 0, &rule, &id), "add_cf_rule");
  }
}

void add_dv(fm_workbook_t* wb, const Options& o) {
  for (std::uint32_t i = 0; i < o.dv; ++i) {
    const std::uint32_t row = i * 11U % o.rows;
    const std::uint32_t col = i % kCols;
    const fm_cell_rect_t range{row, col, row + 3U, col};
    const std::string limit = "=$A$" + std::to_string(i % o.rows + 1U);
    fm_data_validation_t v = FM_STRUCT_INIT(fm_data_validation_t);
    v.ranges = &range;
    v.range_count = 1U;
    v.type = FM_VALIDATION_TYPE_WHOLE;
    v.op = FM_COMPARISON_OPERATOR_BETWEEN;
    v.formula1 = "0";
    v.formula2 = limit.c_str();
    const char* id = nullptr;
    check(fm_sheet_add_validation(wb, 0, &v, &id), "add_validation");
  }
}

void add_tables(fm_workbook_t* wb, const Options& o) {
  for (std::uint32_t i = 0; i < o.tables; ++i) {
    const std::uint32_t row = i * 4U;
    check(fm_sheet_set_text(wb, 0, row, kSideCol, "Key"), "set_text");
    check(fm_sheet_set_text(wb, 0, row, kSideCol + 1U, "Amount"), "set_text");
    check(fm_sheet_set_number(wb, 0, row + 1U, kSideCol, 1.0), "set_number");
    check(fm_sheet_set_number(wb, 0, row + 1U, kSideCol + 1U, 2.0), "set_number");
    const std::string name = "Ledger" + std::to_string(i);
    fm_table_spec_t spec = FM_STRUCT_INIT(fm_table_spec_t);
    spec.range = fm_cell_rect_t{row, kSideCol, row + 1U, kSideCol + 1U};
    spec.name = name.c_str();
    std::size_t index = 0;
    check(fm_sheet_add_table(wb, 0, &spec, &index), "add_table");
  }
}

void add_links(fm_workbook_t* wb, const Options& o) {
  for (std::uint32_t i = 0; i < o.links; ++i) {
    const std::uint32_t row = i * 3U % o.rows;
    const std::uint32_t col = i % kCols;
    const std::string location = "Sheet2!A" + std::to_string(i + 1U);
    fm_hyperlink_t link = FM_STRUCT_INIT(fm_hyperlink_t);
    link.rect = fm_cell_rect_t{row, col, row, col};
    link.location = location.c_str();
    check(fm_sheet_set_hyperlink(wb, 0, &link), "set_hyperlink");
  }
}

fm_workbook_t* build(const Options& o) {
  fm_workbook_t* wb = nullptr;
  check(fm_workbook_create_default(&wb), "create_default");
  check(fm_workbook_set_calc_mode(wb, FM_CALC_MODE_MANUAL), "set_calc_mode");
  add_names(wb, o);
  fill_block(wb, o);
  add_shifted_names(wb, o);
  add_cf(wb, o);
  add_dv(wb, o);
  add_tables(wb, o);
  add_links(wb, o);
  check(fm_workbook_recalc_full(wb), "recalc_full");
  if (!o.manual) {
    check(fm_workbook_set_calc_mode(wb, FM_CALC_MODE_AUTO), "set_calc_mode");
  }
  return wb;
}

void run_step(fm_workbook_t* wb, const std::string& name) {
  const std::uint32_t last = kBandFirst + kBandSize - 1U;
  if (name == "rows") {
    check(fm_sheet_insert_rows(wb, 0, kBandFirst, last), "insert_rows");
    check(fm_sheet_delete_rows(wb, 0, kBandFirst, last), "delete_rows");
  } else if (name == "cols") {
    check(fm_sheet_insert_columns(wb, 0, kBandFirst, last), "insert_columns");
    check(fm_sheet_delete_columns(wb, 0, kBandFirst, last), "delete_columns");
  } else if (name == "cells") {
    const fm_cell_rect_t band{kBandFirst, 2U, last, 6U};
    check(fm_sheet_insert_cells(wb, 0, &band, FM_CELL_SHIFT_DOWN), "insert_cells");
    check(fm_sheet_delete_cells(wb, 0, &band, FM_CELL_SHIFT_UP), "delete_cells");
  } else if (name == "names") {
    check(fm_sheet_insert_rows(wb, kDataSheet, kBandFirst, last), "insert_rows");
    check(fm_sheet_delete_rows(wb, kDataSheet, kBandFirst, last), "delete_rows");
  } else {
    std::fprintf(stderr, "bench_structural_edit: unknown step %s\n", name.c_str());
    std::exit(1);
  }
}

using Clock = std::chrono::steady_clock;

double timed(fm_workbook_t* wb, const std::string& name) {
  const auto start = Clock::now();
  run_step(wb, name);
  return std::chrono::duration<double, std::milli>(Clock::now() - start).count();
}

std::uint32_t parse_count(const char* text) {
  return static_cast<std::uint32_t>(std::strtoul(text, nullptr, 10));
}

}  // namespace

int main(int argc, char* argv[]) {
  Options o;
  int reps = 5;
  std::string step;
  for (int i = 1; i < argc; ++i) {
    const bool has_value = i + 1 < argc;
    if (std::strcmp(argv[i], "--reps") == 0 && has_value) {
      reps = std::atoi(argv[++i]);
    } else if (std::strcmp(argv[i], "--step") == 0 && has_value) {
      step = argv[++i];
    } else if (std::strcmp(argv[i], "--rows") == 0 && has_value) {
      o.rows = parse_count(argv[++i]);
    } else if (std::strcmp(argv[i], "--names") == 0 && has_value) {
      o.names = parse_count(argv[++i]);
    } else if (std::strcmp(argv[i], "--shifted-names") == 0 && has_value) {
      o.shifted_names = parse_count(argv[++i]);
    } else if (std::strcmp(argv[i], "--cf") == 0 && has_value) {
      o.cf = parse_count(argv[++i]);
    } else if (std::strcmp(argv[i], "--dv") == 0 && has_value) {
      o.dv = parse_count(argv[++i]);
    } else if (std::strcmp(argv[i], "--tables") == 0 && has_value) {
      o.tables = parse_count(argv[++i]);
    } else if (std::strcmp(argv[i], "--links") == 0 && has_value) {
      o.links = parse_count(argv[++i]);
    } else if (std::strcmp(argv[i], "--manual") == 0) {
      o.manual = true;
    }
  }
  if (o.rows < kBandFirst + kBandSize) {
    std::fprintf(stderr, "bench_structural_edit: --rows must be at least %u\n", kBandFirst + kBandSize);
    return 1;
  }
  fm_workbook_t* wb = build(o);
  if (!step.empty()) {
    for (int i = 0; i < reps; ++i) {
      run_step(wb, step);
    }
    fm_workbook_destroy(wb);
    return 0;
  }
  std::vector<std::string> steps = {"rows", "cols", "cells"};
  if (o.shifted_names != 0U) {
    steps.emplace_back("names");
  }
  std::map<std::string, double> best;
  for (int i = 0; i < reps; ++i) {
    std::string line = "{";
    for (const std::string& name : steps) {
      const double ms = timed(wb, name);
      if (i == 0 || ms < best[name]) {
        best[name] = ms;
      }
      line += "\"" + name + "\":" + std::to_string(ms) + ",";
    }
    line.back() = '}';
    std::printf("%s\n", line.c_str());
  }
  for (const std::string& name : steps) {
    std::printf("min\t%s\t%.3f\n", name.c_str(), best[name]);
  }
  fm_workbook_destroy(wb);
  return 0;
}
