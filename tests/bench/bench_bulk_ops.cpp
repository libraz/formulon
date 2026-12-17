//
// Bulk boundary workload through the C ABI, the path the WASM and native
// bindings take: value entry, formula entry, full recalc, value reads,
// xlsx / xlsb save and load, row insert / delete and sheet copies on a
// 400 x 25 block with a mixed formula per cell.
//
// Each step is timed once per repetition; the output is one line of
// per-step milliseconds per repetition, then the per-step minimum.
// `--reps <n>` (default 5) sets the repetition count, `--step <name>`
// repeats only that step's workload (for profiling) after the setup it needs.
// `--table` adds a two-column worksheet table below the block before any
// step, so formula entry runs against a book that has a table.
// `--names <n>` defines n workbook names over column A (timed as its own
// step) and adds two of them to every formula, so entry and load resolve
// names throughout.
// `pivot_shared_item_writes` writes record values that each hit one of the
// shared items of a field on a pivot's axis, the shared-item lookup path.
// `pivot_refresh` refreshes a pivot cache from a worksheet source of text,
// date and number columns, with text fields on both axes and a summed value.
//
// Not part of the regression gate: the C ABI covers paths whose cost moves
// with I/O features, so it is a profiling and A/B tool, not a baseline.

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

constexpr std::uint32_t kRows = 400U;
constexpr std::uint32_t kCols = 25U;
// First row of the optional table, clear of the block and of the row edits.
constexpr std::uint32_t kTableRow = 1000U;
// Shared items per pivot cache field, and record writes per field, in `pivot_shared_item_writes`.
constexpr std::size_t kSharedItems = 1000U;

bool g_with_table = false;
std::uint32_t g_names = 0U;

void check(fm_status_t rc, const char* what) {
  if (rc != 0) {
    std::fprintf(stderr, "bench_bulk_ops: %s failed with status %d\n", what, static_cast<int>(rc));
    std::exit(1);
  }
}

using Clock = std::chrono::steady_clock;

struct Timings {
  std::vector<std::pair<std::string, double>> steps;
  template <typename F>
  void step(const char* name, F&& fn) {
    const auto start = Clock::now();
    fn();
    steps.emplace_back(name, std::chrono::duration<double, std::milli>(Clock::now() - start).count());
  }
};

fm_workbook_t* new_workbook() {
  fm_workbook_t* wb = nullptr;
  check(fm_workbook_create_default(&wb), "create_default");
  if (g_with_table) {
    check(fm_sheet_set_text(wb, 0, kTableRow, 0U, "Key"), "set_text");
    check(fm_sheet_set_text(wb, 0, kTableRow, 1U, "Amount"), "set_text");
    check(fm_sheet_set_number(wb, 0, kTableRow + 1U, 0U, 1.0), "set_number");
    check(fm_sheet_set_number(wb, 0, kTableRow + 1U, 1U, 2.0), "set_number");
    fm_table_spec_t spec = FM_STRUCT_INIT(fm_table_spec_t);
    spec.range = fm_cell_rect_t{kTableRow, 0U, kTableRow + 1U, 1U};
    spec.name = "Ledger";
    std::size_t index = 0;
    check(fm_sheet_add_table(wb, 0, &spec, &index), "add_table");
  }
  return wb;
}

void define_names(fm_workbook_t* wb) {
  for (std::uint32_t i = 0; i < g_names; ++i) {
    const std::string name = "Rate" + std::to_string(i);
    const std::string body = "=Sheet1!$A$" + std::to_string(i % kRows + 1U);
    fm_defined_name_t def = FM_STRUCT_INIT(fm_defined_name_t);
    def.name = name.c_str();
    def.formula = body.c_str();
    def.local_sheet_id = FM_DEFINED_NAME_SCOPE_WORKBOOK;
    check(fm_workbook_set_defined_name(wb, &def), "set_defined_name");
  }
}

void enter_numbers(fm_workbook_t* wb) {
  for (std::uint32_t r = 0; r < kRows; ++r) {
    for (std::uint32_t c = 0; c < kCols; ++c) {
      check(fm_sheet_set_number(wb, 0, r, c, static_cast<double>(r * kCols + c) + 0.5), "set_number");
    }
  }
}

void enter_formulas(fm_workbook_t* wb) {
  std::string f;
  for (std::uint32_t r = 0; r < kRows; ++r) {
    const std::string n = std::to_string(r + 1U);
    for (std::uint32_t c = 0; c < kCols; ++c) {
      f = "=A" + n + "*2+SUM($A" + n + ":$E" + n + ")-IF(B" + n + ">100,ROUND(C" + n + "/3,2),VLOOKUP(A" + n +
          ",$A$1:$C$" + std::to_string(kRows) + ",2,FALSE))";
      if (g_names != 0U) {
        const std::uint32_t k = r * kCols + c;
        f += "+Rate" + std::to_string(k % g_names) + "*Rate" + std::to_string((k * 7U + 3U) % g_names);
      }
      check(fm_sheet_set_formula(wb, 0, r, c + kCols, f.c_str()), "set_formula");
    }
  }
}

double read_values(fm_workbook_t* wb) {
  double s = 0.0;
  for (std::uint32_t r = 0; r < kRows; ++r) {
    for (std::uint32_t c = kCols; c < 2U * kCols; ++c) {
      fm_value_t v{};
      check(fm_sheet_get_value(wb, 0, r, c, &v), "get_value");
      if (v.kind == FM_VALUE_KIND_NUMBER) {
        s += v.u.number;
      }
    }
  }
  return s;
}

std::vector<std::uint8_t> save(fm_workbook_t* wb, int32_t format) {
  std::uint8_t* out = nullptr;
  std::size_t len = 0;
  check(fm_workbook_save(wb, format, &out, &len), "save");
  std::vector<std::uint8_t> bytes(out, out + len);
  fm_buffer_destroy(out);
  return bytes;
}

void load(const std::vector<std::uint8_t>& bytes) {
  fm_load_options_spec_t spec = FM_STRUCT_INIT(fm_load_options_spec_t);
  fm_workbook_t* wb = nullptr;
  check(fm_workbook_load(bytes.data(), bytes.size(), &spec, &wb), "load");
  fm_workbook_destroy(wb);
}

void row_edits(fm_workbook_t* wb) {
  for (int i = 0; i < 5; ++i) {
    check(fm_sheet_insert_rows(wb, 0, 10, 14), "insert_rows");
    check(fm_sheet_delete_rows(wb, 0, 10, 14), "delete_rows");
  }
}

void copy_sheets(fm_workbook_t* wb) {
  for (int i = 0; i < 3; ++i) {
    std::size_t out = 0;
    check(fm_workbook_copy_sheet(wb, 0, 1, nullptr, &out), "copy_sheet");
  }
}

// A workbook whose pivot cache has a text field on the row axis and a number field on the page axis, each with
// `kSharedItems` distinct shared items, one per record.
fm_workbook_t* new_shared_item_workbook(std::uint32_t* out_cache_id) {
  fm_workbook_t* wb = nullptr;
  check(fm_workbook_create_default(&wb), "create_default");
  std::uint32_t cache_id = 0;
  check(fm_workbook_add_pivot_cache(wb, 0, &cache_id), "add_pivot_cache");
  std::size_t region = 0;
  std::size_t amount = 0;
  check(fm_workbook_add_pivot_cache_field(wb, cache_id, "Region", &region), "add_pivot_cache_field");
  check(fm_workbook_add_pivot_cache_field(wb, cache_id, "Amount", &amount), "add_pivot_cache_field");
  for (std::size_t k = 0; k < kSharedItems; ++k) {
    std::size_t record = 0;
    check(fm_workbook_add_pivot_cache_record(wb, cache_id, &record), "add_pivot_cache_record");
    const std::string text = "Region " + std::to_string(k);
    check(fm_workbook_set_pivot_cache_record_text(wb, cache_id, record, region, text.c_str()), "set_record_text");
    check(fm_workbook_set_pivot_cache_record_number(wb, cache_id, record, amount, static_cast<double>(k) * 1.5),
          "set_record_number");
  }
  fm_pivot_spec_t spec = FM_STRUCT_INIT(fm_pivot_spec_t);
  spec.name = "PT";
  spec.cache_id = cache_id;
  spec.anchor_row = 2U;
  spec.anchor_col = 0U;
  std::size_t pivot = 0;
  check(fm_sheet_add_pivot(wb, 0, &spec, &pivot), "add_pivot");
  check(fm_sheet_set_pivot_field_axis(wb, 0, pivot, region, FM_PIVOT_AXIS_ROW), "set_pivot_field_axis");
  check(fm_sheet_set_pivot_field_axis(wb, 0, pivot, amount, FM_PIVOT_AXIS_PAGE), "set_pivot_field_axis");
  for (const std::size_t field : {region, amount}) {
    std::size_t count = 0;
    check(fm_workbook_get_pivot_cache_field_shared_item_count(wb, cache_id, field, &count), "shared_item_count");
    if (count != kSharedItems) {
      std::fprintf(stderr, "bench_bulk_ops: field %zu shares %zu items, not %zu\n", field, count, kSharedItems);
      std::exit(1);
    }
  }
  *out_cache_id = cache_id;
  return wb;
}

// Rewrites every record's text and number, each to another record's value under a different case, so every write
// finds an existing shared item and none grows the field.
void write_shared_items(fm_workbook_t* wb, std::uint32_t cache_id) {
  std::string text;
  for (std::size_t record = 0; record < kSharedItems; ++record) {
    const std::size_t k = (record * 7919U) % kSharedItems;
    text = "REGION " + std::to_string(k);
    check(fm_workbook_set_pivot_cache_record_text(wb, cache_id, record, 0U, text.c_str()), "set_record_text");
    check(fm_workbook_set_pivot_cache_record_number(wb, cache_id, record, 1U, static_cast<double>(k) * 1.5),
          "set_record_number");
  }
}

// Source rows, and distinct row-axis and column-axis texts, in `pivot_refresh`.
constexpr std::uint32_t kRefreshRows = 50000U;
constexpr std::uint32_t kRefreshRegions = 1000U;
constexpr std::uint32_t kRefreshCategories = 40U;

// A workbook whose second sheet holds the refresh source and whose first sheet a pivot of it: Region on rows,
// Category on columns, the sum of Amount as values. The cache is refreshed once, so the timed refresh replaces
// a populated cache and report.
fm_workbook_t* new_refresh_workbook(std::uint32_t* out_cache_id) {
  fm_workbook_t* wb = nullptr;
  check(fm_workbook_create_default(&wb), "create_default");
  std::size_t data = 0;
  check(fm_workbook_add_sheet(wb, "Data", 1U, &data), "add_sheet");
  const char* headers[] = {"Region", "Category", "Date", "Amount", "Qty"};
  for (std::uint32_t col = 0; col < 5U; ++col) {
    check(fm_sheet_set_text(wb, data, 0U, col, headers[col]), "set_text");
  }
  std::string text;
  for (std::uint32_t row = 1; row <= kRefreshRows; ++row) {
    text = "Region " + std::to_string((row * 7919U) % kRefreshRegions);
    check(fm_sheet_set_text(wb, data, row, 0U, text.c_str()), "set_text");
    text = "Category " + std::to_string((row * 31U) % kRefreshCategories);
    check(fm_sheet_set_text(wb, data, row, 1U, text.c_str()), "set_text");
    check(fm_sheet_set_number(wb, data, row, 2U, 45000.0 + static_cast<double>(row % 365U)), "set_number");
    check(fm_sheet_set_number(wb, data, row, 3U, static_cast<double>(row) * 1.25), "set_number");
    check(fm_sheet_set_number(wb, data, row, 4U, static_cast<double>(row % 100U)), "set_number");
  }
  std::uint32_t cache_id = 0;
  check(fm_workbook_add_pivot_cache(wb, 0, &cache_id), "add_pivot_cache");
  const std::string ref = "A1:E" + std::to_string(kRefreshRows + 1U);
  fm_pivot_worksheet_source_t source = FM_STRUCT_INIT(fm_pivot_worksheet_source_t);
  source.ref = ref.c_str();
  source.sheet = "Data";
  check(fm_workbook_set_pivot_cache_worksheet_source(wb, cache_id, &source), "set_worksheet_source");
  check(fm_workbook_refresh_pivot_cache(wb, cache_id), "refresh_pivot_cache");
  fm_pivot_spec_t spec = FM_STRUCT_INIT(fm_pivot_spec_t);
  spec.name = "PT";
  spec.cache_id = cache_id;
  spec.anchor_row = 2U;
  std::size_t pivot = 0;
  check(fm_sheet_add_pivot(wb, 0, &spec, &pivot), "add_pivot");
  check(fm_sheet_set_pivot_field_axis(wb, 0, pivot, 0U, FM_PIVOT_AXIS_ROW), "set_pivot_field_axis");
  check(fm_sheet_set_pivot_field_axis(wb, 0, pivot, 1U, FM_PIVOT_AXIS_COLUMN), "set_pivot_field_axis");
  fm_pivot_data_field_t value = FM_STRUCT_INIT(fm_pivot_data_field_t);
  value.field_index = 3U;
  value.aggregation = FM_PIVOT_AGGREGATION_SUM;
  std::size_t value_index = 0;
  check(fm_sheet_add_pivot_data_field(wb, 0, pivot, &value, &value_index), "add_pivot_data_field");
  check(fm_workbook_refresh_pivot_cache(wb, cache_id), "refresh_pivot_cache");
  *out_cache_id = cache_id;
  return wb;
}

void pivot_refresh(Timings& t) {
  std::uint32_t cache_id = 0;
  fm_workbook_t* wb = new_refresh_workbook(&cache_id);
  t.step("pivot_refresh", [&] { check(fm_workbook_refresh_pivot_cache(wb, cache_id), "refresh_pivot_cache"); });
  fm_workbook_destroy(wb);
}

void shared_item_writes(Timings& t) {
  std::uint32_t cache_id = 0;
  fm_workbook_t* wb = new_shared_item_workbook(&cache_id);
  t.step("pivot_shared_item_writes", [&] { write_shared_items(wb, cache_id); });
  std::size_t count = 0;
  check(fm_workbook_get_pivot_cache_field_shared_item_count(wb, cache_id, 0U, &count), "shared_item_count");
  if (count != kSharedItems) {
    std::fprintf(stderr, "bench_bulk_ops: a shared-item write missed its item\n");
    std::exit(1);
  }
  fm_workbook_destroy(wb);
}

Timings run_once() {
  Timings t;
  fm_workbook_t* wb = new_workbook();
  t.step("define_names", [&] { define_names(wb); });
  t.step("entry_numbers", [&] { enter_numbers(wb); });
  t.step("entry_formulas", [&] { enter_formulas(wb); });
  t.step("recalc_full", [&] { check(fm_workbook_recalc_full(wb), "recalc_full"); });
  volatile double sink = 0.0;
  t.step("read_values", [&] { sink = read_values(wb); });
  (void)sink;
  std::vector<std::uint8_t> xlsx;
  std::vector<std::uint8_t> xlsb;
  t.step("save_xlsx", [&] { xlsx = save(wb, FM_WORKBOOK_FORMAT_XLSX); });
  t.step("save_xlsb", [&] { xlsb = save(wb, FM_WORKBOOK_FORMAT_XLSB); });
  t.step("load_xlsx", [&] { load(xlsx); });
  t.step("load_xlsb", [&] { load(xlsb); });
  t.step("row_edits", [&] { row_edits(wb); });
  t.step("copy_sheet", [&] { copy_sheets(wb); });
  fm_workbook_destroy(wb);
  shared_item_writes(t);
  pivot_refresh(t);
  return t;
}

// Repeats one step's workload `reps` times on a freshly prepared workbook so
// a sampling profiler sees mostly that step.
int profile_step(const std::string& name, int reps) {
  for (int i = 0; i < reps; ++i) {
    if (name == "pivot_shared_item_writes") {
      std::uint32_t cache_id = 0;
      fm_workbook_t* wb = new_shared_item_workbook(&cache_id);
      write_shared_items(wb, cache_id);
      fm_workbook_destroy(wb);
      continue;
    }
    if (name == "pivot_refresh") {
      std::uint32_t cache_id = 0;
      fm_workbook_t* wb = new_refresh_workbook(&cache_id);
      check(fm_workbook_refresh_pivot_cache(wb, cache_id), "refresh_pivot_cache");
      fm_workbook_destroy(wb);
      continue;
    }
    fm_workbook_t* wb = new_workbook();
    define_names(wb);
    if (name == "define_names") {
      fm_workbook_destroy(wb);
      continue;
    }
    enter_numbers(wb);
    if (name == "entry_formulas") {
      enter_formulas(wb);
      fm_workbook_destroy(wb);
      continue;
    }
    enter_formulas(wb);
    check(fm_workbook_recalc_full(wb), "recalc_full");
    if (name == "recalc_full") {
      check(fm_workbook_recalc_full(wb), "recalc_full");
    } else if (name == "save_xlsx") {
      (void)save(wb, FM_WORKBOOK_FORMAT_XLSX);
    } else if (name == "save_xlsb") {
      (void)save(wb, FM_WORKBOOK_FORMAT_XLSB);
    } else if (name == "load_xlsx") {
      load(save(wb, FM_WORKBOOK_FORMAT_XLSX));
    } else if (name == "load_xlsb") {
      load(save(wb, FM_WORKBOOK_FORMAT_XLSB));
    } else if (name == "row_edits") {
      row_edits(wb);
    } else if (name == "copy_sheet") {
      copy_sheets(wb);
    } else if (name != "entry_numbers") {
      std::fprintf(stderr, "bench_bulk_ops: unknown step %s\n", name.c_str());
      return 1;
    }
    fm_workbook_destroy(wb);
  }
  return 0;
}

}  // namespace

int main(int argc, char* argv[]) {
  int reps = 5;
  std::string step;
  for (int i = 1; i < argc; ++i) {
    if (std::strcmp(argv[i], "--reps") == 0 && i + 1 < argc) {
      reps = std::atoi(argv[++i]);
    } else if (std::strcmp(argv[i], "--step") == 0 && i + 1 < argc) {
      step = argv[++i];
    } else if (std::strcmp(argv[i], "--table") == 0) {
      g_with_table = true;
    } else if (std::strcmp(argv[i], "--names") == 0 && i + 1 < argc) {
      g_names = static_cast<std::uint32_t>(std::strtoul(argv[++i], nullptr, 10));
    }
  }
  if (!step.empty()) {
    return profile_step(step, reps);
  }
  std::map<std::string, double> best;
  std::vector<std::string> order;
  for (int i = 0; i < reps; ++i) {
    const Timings t = run_once();
    std::string line = "{";
    for (const auto& [name, ms] : t.steps) {
      if (i == 0) {
        order.push_back(name);
        best[name] = ms;
      } else if (ms < best[name]) {
        best[name] = ms;
      }
      line += "\"" + name + "\":" + std::to_string(ms) + ",";
    }
    line.back() = '}';
    std::printf("%s\n", line.c_str());
  }
  for (const auto& name : order) {
    std::printf("min\t%s\t%.3f\n", name.c_str(), best[name]);
  }
  return 0;
}
