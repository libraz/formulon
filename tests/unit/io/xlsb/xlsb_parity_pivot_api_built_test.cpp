// PivotTables built through the C API and saved as `.xlsb`: the cases of tests/fixtures/excel/xlsb_parity/pivot/
// api_built, each built as the workbook Excel 16.115 opened from the engine's `.xlsx` save and re-saved as `.xlsb`
// (`<case>.xlsb`). The save keeps every pivot part, passes the package validator, reads back to the same tables, and
// its pivot records match Excel's but for the revision uid Excel adds.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <set>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/read_options.h"
#include "io/xlsb/frt_records.h"
#include "io/xlsb/pivot_records_common.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/writer.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_table.h"
#include "support/xlsb_package_validator.h"
#include "utils/structured_log.h"
#include "workbook.h"
#include "writer_test_helpers.h"
#include "xlsb_twin_compare.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace io {
namespace xlsb {
namespace {

namespace tc = test;

constexpr const char* kRegions[] = {"East", "West", "North"};
constexpr const char* kProducts[] = {"Apple", "Pear", "Plum", "Fig"};
constexpr std::uint32_t kRows = 12;
/// Mac Excel saved the twins from a workbook built under English captions.
constexpr const char* kProfile = "mac-365-en_US";

/// The Data sheet A1:E13 (Region, Product, Date, Amt, Qty) and a refreshed cache on it.
std::uint32_t BuildSource(fm_workbook_t* wb) {
  EXPECT_EQ(fm_workbook_rename_sheet(wb, 0U, "Data"), 0) << fm_get_last_error_message();
  const char* const headers[] = {"Region", "Product", "Date", "Amt", "Qty"};
  for (std::uint32_t c = 0; c < 5U; ++c) {
    EXPECT_EQ(fm_sheet_set_text(wb, 0U, 0U, c, headers[c]), 0);
  }
  std::uint32_t num_fmt = 0;
  EXPECT_EQ(fm_workbook_add_number_format(wb, "yyyy-mm-dd", &num_fmt), 0) << fm_get_last_error_message();
  fm_cell_xf_t xf{};
  xf.num_fmt_id = num_fmt;
  std::uint32_t date_xf = 0;
  EXPECT_EQ(fm_workbook_add_cell_xf(wb, &xf, &date_xf), 0) << fm_get_last_error_message();
  for (std::uint32_t i = 0; i < kRows; ++i) {
    EXPECT_EQ(fm_sheet_set_text(wb, 0U, i + 1U, 0U, kRegions[i % 3U]), 0);
    EXPECT_EQ(fm_sheet_set_text(wb, 0U, i + 1U, 1U, kProducts[i % 4U]), 0);
    EXPECT_EQ(fm_sheet_set_number(wb, 0U, i + 1U, 2U, 45292.0 + 31.0 * i), 0);
    EXPECT_EQ(fm_sheet_set_cell_xf_index(wb, 0U, i + 1U, 2U, date_xf), 0);
    EXPECT_EQ(fm_sheet_set_number(wb, 0U, i + 1U, 3U, 100.0 + 10.0 * i), 0);
    EXPECT_EQ(fm_sheet_set_number(wb, 0U, i + 1U, 4U, 1.0 + i % 5U), 0);
  }
  std::uint32_t cache_id = 0;
  EXPECT_EQ(fm_workbook_add_pivot_cache(wb, 0U, &cache_id), 0) << fm_get_last_error_message();
  fm_pivot_worksheet_source_t source{sizeof(fm_pivot_worksheet_source_t), "A1:E13", "Data", nullptr};
  EXPECT_EQ(fm_workbook_set_pivot_cache_worksheet_source(wb, cache_id, &source), 0) << fm_get_last_error_message();
  EXPECT_EQ(fm_workbook_refresh_pivot_cache(wb, cache_id), 0) << fm_get_last_error_message();
  return cache_id;
}

/// A new sheet `sheet` holding pivot `name` on `cache_id` at row `anchor_row`, column A.
struct Placed {
  std::size_t sheet = 0;
  std::size_t pivot = 0;
};
Placed AddPivot(fm_workbook_t* wb, const char* sheet, std::uint32_t cache_id, const char* name,
                std::uint32_t anchor_row = 2U) {
  Placed out;
  std::size_t count = 0;
  EXPECT_EQ(fm_workbook_get_sheet_count(wb, &count), 0);
  EXPECT_EQ(fm_workbook_add_sheet(wb, sheet, count, &out.sheet), 0) << fm_get_last_error_message();
  fm_pivot_spec_t spec{sizeof(fm_pivot_spec_t), name, cache_id, anchor_row, 0U};
  EXPECT_EQ(fm_sheet_add_pivot(wb, out.sheet, &spec, &out.pivot), 0) << fm_get_last_error_message();
  return out;
}

void Axis(fm_workbook_t* wb, const Placed& p, std::size_t field, int32_t axis) {
  EXPECT_EQ(fm_sheet_set_pivot_field_axis(wb, p.sheet, p.pivot, field, axis), 0) << fm_get_last_error_message();
}

void SumOf(fm_workbook_t* wb, const Placed& p, std::size_t field) {
  fm_pivot_data_field_t data{};
  data.struct_size = sizeof(fm_pivot_data_field_t);
  data.field_index = static_cast<std::uint32_t>(field);
  data.aggregation = FM_PIVOT_AGGREGATION_SUM;
  std::size_t index = 0;
  EXPECT_EQ(fm_sheet_add_pivot_data_field(wb, p.sheet, p.pivot, &data, &index), 0) << fm_get_last_error_message();
}

void Project(fm_workbook_t* wb, const Placed& p) {
  EXPECT_EQ(fm_sheet_project_pivot(wb, p.sheet, p.pivot), 0) << fm_get_last_error_message();
}

void BuildCase(const std::string& name, fm_workbook_t* wb) {
  const std::uint32_t cache = BuildSource(wb);
  if (name == "a_plain") {
    const Placed p = AddPivot(wb, "PA", cache, "PivotA");
    Axis(wb, p, 0U, FM_PIVOT_AXIS_ROW);
    Axis(wb, p, 1U, FM_PIVOT_AXIS_COLUMN);
    SumOf(wb, p, 3U);
    Project(wb, p);
  } else if (name == "b_page_filter") {
    const Placed p = AddPivot(wb, "PB", cache, "PivotB", 3U);
    Axis(wb, p, 0U, FM_PIVOT_AXIS_PAGE);
    Axis(wb, p, 1U, FM_PIVOT_AXIS_ROW);
    SumOf(wb, p, 3U);
    std::size_t items = 0;
    EXPECT_EQ(fm_sheet_get_pivot_field_item_count(wb, p.sheet, p.pivot, 0U, &items), 0);
    for (std::size_t i = 0; i < items; ++i) {
      fm_pivot_item_info_t info{};
      info.struct_size = sizeof(info);
      EXPECT_EQ(fm_sheet_get_pivot_field_item_at(wb, p.sheet, p.pivot, 0U, i, &info), 0);
      if (info.has_cache_index != 0 && std::string(info.name != nullptr ? info.name : "") != "East") {
        fm_pivot_item_patch_t patch{};
        patch.struct_size = sizeof(patch);
        patch.visible_op = FM_PATCH_OP_SET;
        patch.visible = 0;
        EXPECT_EQ(fm_sheet_update_pivot_field_item(wb, p.sheet, p.pivot, 0U, i, &patch), 0)
            << fm_get_last_error_message();
      }
    }
    fm_pivot_filter_t filter{};
    filter.struct_size = sizeof(filter);
    filter.field_index = 1U;
    filter.kind = FM_PIVOT_FILTER_KIND_LABEL_BEGINS_WITH;
    filter.value_kind = FM_PIVOT_FILTER_OPERAND_KIND_TEXT;
    filter.value_text = "P";
    std::size_t filter_index = 0;
    EXPECT_EQ(fm_sheet_add_pivot_filter(wb, p.sheet, p.pivot, &filter, &filter_index), 0)
        << fm_get_last_error_message();
    Project(wb, p);
  } else if (name == "c_date_group") {
    const Placed p = AddPivot(wb, "PC", cache, "PivotC");
    Axis(wb, p, 2U, FM_PIVOT_AXIS_ROW);
    fm_pivot_date_group_t group{};
    group.struct_size = sizeof(group);
    group.periods = FM_PIVOT_PERIOD_YEARS | FM_PIVOT_PERIOD_MONTHS;
    group.calendar = FM_PIVOT_CALENDAR_GREGORIAN;
    group.interval_days = 1U;
    EXPECT_EQ(fm_sheet_set_pivot_field_date_group(wb, p.sheet, p.pivot, 2U, &group), 0) << fm_get_last_error_message();
    SumOf(wb, p, 3U);
    Project(wb, p);
  } else if (name == "d_calc_field" || name == "d_calc_field_spaced") {
    std::size_t margin = 0;
    const char* formula = name == "d_calc_field" ? "=Amt*0.1" : "= amt * 0.10";
    EXPECT_EQ(fm_workbook_add_pivot_cache_calculated_field(wb, cache, "Margin", formula, &margin), 0)
        << fm_get_last_error_message();
    const Placed p = AddPivot(wb, "PD", cache, "PivotD");
    Axis(wb, p, 0U, FM_PIVOT_AXIS_ROW);
    SumOf(wb, p, 3U);
    SumOf(wb, p, margin);
    Project(wb, p);
  } else if (name == "e_shared_cache") {
    const Placed p1 = AddPivot(wb, "PE1", cache, "PivotE1");
    Axis(wb, p1, 0U, FM_PIVOT_AXIS_ROW);
    SumOf(wb, p1, 3U);
    Project(wb, p1);
    const Placed p2 = AddPivot(wb, "PE2", cache, "PivotE2");
    Axis(wb, p2, 1U, FM_PIVOT_AXIS_ROW);
    SumOf(wb, p2, 4U);
    Project(wb, p2);
  } else if (name == "f_quarter_group") {
    const Placed p = AddPivot(wb, "PF", cache, "PivotF");
    Axis(wb, p, 2U, FM_PIVOT_AXIS_ROW);
    fm_pivot_date_group_t group{};
    group.struct_size = sizeof(group);
    group.periods = FM_PIVOT_PERIOD_YEARS | FM_PIVOT_PERIOD_QUARTERS;
    group.calendar = FM_PIVOT_CALENDAR_GREGORIAN;
    group.interval_days = 1U;
    EXPECT_EQ(fm_sheet_set_pivot_field_date_group(wb, p.sheet, p.pivot, 2U, &group), 0) << fm_get_last_error_message();
    SumOf(wb, p, 3U);
    Project(wb, p);
  } else if (name == "g_numeric_group") {
    const Placed p = AddPivot(wb, "PG", cache, "PivotG");
    Axis(wb, p, 3U, FM_PIVOT_AXIS_ROW);
    fm_pivot_numeric_group_t group{};
    group.struct_size = sizeof(group);
    group.interval = 50.0;
    EXPECT_EQ(fm_sheet_set_pivot_field_numeric_group(wb, p.sheet, p.pivot, 3U, &group), 0)
        << fm_get_last_error_message();
    SumOf(wb, p, 4U);
    Project(wb, p);
  } else if (name == "h_rank" || name == "i_running_percent") {
    const Placed p = AddPivot(wb, name == "h_rank" ? "PH" : "PI", cache, name == "h_rank" ? "PivotH" : "PivotI");
    Axis(wb, p, 0U, FM_PIVOT_AXIS_ROW);
    fm_pivot_data_field_t data{};
    data.struct_size = sizeof(data);
    data.field_index = 3U;
    data.aggregation = FM_PIVOT_AGGREGATION_SUM;
    data.show_as =
        name == "h_rank" ? FM_PIVOT_SHOW_VALUES_AS_RANK_DESCENDING : FM_PIVOT_SHOW_VALUES_AS_PERCENT_OF_RUNNING_TOTAL;
    data.has_show_as_base_field = 1;
    data.show_as_base_field = 0U;
    std::size_t index = 0;
    EXPECT_EQ(fm_sheet_add_pivot_data_field(wb, p.sheet, p.pivot, &data, &index), 0) << fm_get_last_error_message();
    Project(wb, p);
  } else {
    ADD_FAILURE() << "unknown case " << name;
  }
}

/// Each pivot's name and the display text of its sheet's A1:H20, per sheet.
std::vector<std::string> Report(const fm_workbook_t* wb) {
  std::vector<std::string> out;
  std::size_t sheets = 0;
  EXPECT_EQ(fm_workbook_get_sheet_count(wb, &sheets), 0);
  for (std::size_t s = 0; s < sheets; ++s) {
    std::size_t pivots = 0;
    EXPECT_EQ(fm_sheet_get_pivot_count(wb, s, &pivots), 0);
    for (std::size_t p = 0; p < pivots; ++p) {
      const char* name = nullptr;
      EXPECT_EQ(fm_sheet_get_pivot_name(wb, s, p, &name), 0);
      out.push_back("sheet " + std::to_string(s) + " pivot " + (name != nullptr ? name : ""));
    }
    if (pivots == 0U) {
      continue;
    }
    for (std::uint32_t r = 0; r < 20U; ++r) {
      std::string line = "  row " + std::to_string(r) + ":";
      for (std::uint32_t c = 0; c < 8U; ++c) {
        const char* text = nullptr;
        std::int32_t status = 0;
        EXPECT_EQ(fm_sheet_get_display_text(wb, s, r, c, &text, &status), 0);
        line += std::string(" |") + (text != nullptr ? text : "");
      }
      out.push_back(line);
    }
  }
  return out;
}

/// The pivot lines of a `Report`.
std::vector<std::string> PivotNames(const std::vector<std::string>& report) {
  std::vector<std::string> out;
  for (const std::string& line : report) {
    if (line.rfind("sheet ", 0) == 0) {
      out.push_back(line);
    }
  }
  return out;
}

struct Saved {
  std::vector<std::uint8_t> bytes;
  std::size_t deferred = 0;
  std::vector<std::string> report;  ///< `Report` of the built workbook.
};

Saved SaveCase(const std::string& name) {
  Saved out;
  fm_workbook_t* wb = nullptr;
  EXPECT_EQ(fm_workbook_create_for_profile(kProfile, &wb), 0) << fm_get_last_error_message();
  BuildCase(name, wb);
  out.report = Report(wb);
  std::uint8_t* bytes = nullptr;
  std::size_t len = 0;
  fm_save_diagnostics_info_t info{};
  info.struct_size = sizeof(fm_save_diagnostics_info_t);
  const fm_status_t status = fm_workbook_save_with_diagnostics(wb, FM_WORKBOOK_FORMAT_XLSB, &bytes, &len, &info);
  fm_workbook_destroy(wb);
  EXPECT_EQ(status, 0) << fm_get_last_error_message();
  if (status == 0) {
    out.bytes.assign(bytes, bytes + len);
    fm_buffer_destroy(bytes);
  }
  out.deferred = info.deferred_feature_count;
  return out;
}

std::vector<std::string> ReloadedReport(const std::vector<std::uint8_t>& bytes) {
  fm_workbook_t* wb = nullptr;
  fm_load_options_spec_t options{sizeof(fm_load_options_spec_t), kProfile};
  EXPECT_EQ(fm_workbook_load(bytes.data(), bytes.size(), &options, &wb), 0) << fm_get_last_error_message();
  if (wb == nullptr) {
    return {};
  }
  std::vector<std::string> out = Report(wb);
  fm_workbook_destroy(wb);
  return out;
}

void ExpectValid(const std::vector<std::uint8_t>& bytes) {
  const std::vector<std::string> findings = formulon::test::ValidateXlsbPackage(SpanOf(bytes));
  EXPECT_TRUE(findings.empty()) << findings.front();
}

/// Every record type of Excel's pivot parts but the revision-uid wrapper Excel adds on save, which the engine's
/// saves never write.
std::set<std::uint16_t> PivotTypesButUid(const tc::Bytes& excel) {
  std::set<std::uint16_t> types;
  for (const auto& [part, records] : tc::ExtractRecords(excel, {})) {
    if (part.rfind("xl/pivot", 0) == 0) {
      for (const tc::IndexedRecord& rec : records) {
        types.insert(rec.type);
      }
    }
  }
  for (const std::uint16_t uid_record : {kAcBegin, kUid, kAcEnd}) {
    types.erase(uid_record);
  }
  return types;
}

/// What a comparison ignores: the union bytes Excel leaves unset before a string filter operand, the four unset bytes
/// ending a cache definition with no refreshedBy, which ours leaves out or keeps from load, the refresh date of a cache
/// that refreshes on load (Excel's save holds the date of its own refresh), and the ids Excel renumbers on load, the
/// table's idCache (BrtBeginSXView bytes 28-31) and a custom number format's id (BrtBeginPCDField bytes 2-3).
tc::ByteMask Unmatched(const tc::Bytes& excel) {
  constexpr std::uint16_t kFirstCustomNumFmt = 164;
  constexpr std::uint8_t kVtsString = 0x06;
  constexpr std::size_t kRefreshedByFlagByte = 16;
  constexpr std::size_t kUnsetTail = 4;
  constexpr std::size_t kCacheFlagsByte = 3;
  constexpr std::uint8_t kRefreshOnLoad = 0x04;
  constexpr std::size_t kRefreshDate = 8;
  tc::ByteMask mask;
  for (const auto& [part, records] : tc::ExtractRecords(excel, {pivot_records::kBeginPivotCacheDef})) {
    for (const tc::IndexedRecord& rec : records) {
      if (rec.payload.size() > kRefreshedByFlagByte + kUnsetTail && (rec.payload[kRefreshedByFlagByte] & 0x01U) == 0U) {
        mask.unset_tails[{part, rec.index}] = kUnsetTail;
      }
      if (rec.payload.size() >= kRefreshDate + sizeof(double) &&
          (rec.payload[kCacheFlagsByte] & kRefreshOnLoad) != 0U) {
        for (std::size_t offset = kRefreshDate; offset < kRefreshDate + sizeof(double); ++offset) {
          mask.bytes[part][rec.index].insert(offset);
        }
      }
    }
  }
  // Past its first two bytes, the union before a string operand is unset memory in Excel's save.
  for (const auto& [part, records] : tc::ExtractRecords(excel, {kBrtCustomFilter})) {
    for (const tc::IndexedRecord& rec : records) {
      if (!rec.payload.empty() && rec.payload[0] == kVtsString) {
        for (std::size_t offset = 4; offset < 10U; ++offset) {
          mask.bytes[part][rec.index].insert(offset);
        }
      }
    }
  }
  for (const auto& [part, records] :
       tc::ExtractRecords(excel, {pivot_records::kBeginSXView, pivot_records::kBeginPCDField})) {
    for (const tc::IndexedRecord& rec : records) {
      const bool view = rec.type == pivot_records::kBeginSXView;
      if (!view && (rec.payload.size() < 4U || (rec.payload[2] | rec.payload[3] << 8U) < kFirstCustomNumFmt)) {
        continue;
      }
      const std::size_t first = view ? 28U : 2U;
      const std::size_t width = view ? 4U : 2U;
      for (std::size_t offset = first; offset < first + width; ++offset) {
        mask.bytes[part][rec.index].insert(offset);
      }
    }
  }
  return mask;
}

class XlsbParityPivotApiBuilt : public ::testing::TestWithParam<const char*> {};

TEST_P(XlsbParityPivotApiBuilt, WritesExcelsPivotRecords) {
  const std::string name = GetParam();
  const Saved saved = SaveCase(name);
  ASSERT_FALSE(saved.bytes.empty());
  EXPECT_EQ(saved.deferred, 0U);
  ExpectValid(saved.bytes);
  EXPECT_EQ(ReloadedReport(saved.bytes), saved.report);

  const tc::Bytes excel =
      tc::ReadBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsb_parity/pivot/api_built/" + name + ".xlsb");
  ASSERT_FALSE(excel.empty());
  // Excel's save, which names no refreshedBy, reads back with the same pivots; its cells are an older projection.
  EXPECT_EQ(PivotNames(ReloadedReport(excel)), PivotNames(saved.report));
  std::string diff;
  for (const std::string& line : tc::CompareRecordSets(saved.bytes, excel, PivotTypesButUid(excel), Unmatched(excel))) {
    if (line.find("xl/pivot") != std::string::npos) {
      diff += "  " + line + "\n";
    }
  }
  EXPECT_TRUE(diff.empty()) << diff;
}

INSTANTIATE_TEST_SUITE_P(Cases, XlsbParityPivotApiBuilt,
                         ::testing::Values("a_plain", "b_page_filter", "e_shared_cache"));

/// Reads Excel's save `source` (relative to the fixtures root), writes it as `.xlsb`, and holds the records of every
/// part under `parts` against Excel's own `.xlsb` save `excel_save`. Returns the written package.
tc::Bytes ExpectExcelsRecords(const std::string& source, const std::string& excel_save,
                              const std::string& parts = "xl/pivot") {
  ReadOptions mac;
  mac.profile = mac_365_en_us_profile();
  const tc::Converted ours = tc::ConvertToXlsb(std::string(FORMULON_FIXTURES_DIR), source, mac);
  EXPECT_TRUE(ours.error.empty()) << ours.error;
  const tc::Bytes excel = tc::ReadBytes(std::string(FORMULON_FIXTURES_DIR) + "/" + excel_save);
  EXPECT_FALSE(excel.empty());
  if (!ours.error.empty() || excel.empty()) {
    return {};
  }
  std::string diff;
  for (const std::string& line : tc::CompareRecordSets(ours.bytes, excel, PivotTypesButUid(excel), Unmatched(excel))) {
    if (line.find(parts) != std::string::npos) {
      diff += "  " + line + "\n";
    }
  }
  EXPECT_TRUE(diff.empty()) << diff;
  return ours.bytes;
}

/// Reads Excel's `.xlsx` save `<dir>/<stem>.xlsx`, writes it as `.xlsb`, and holds every pivot record against Excel's
/// own `<stem>.xlsb` save.
void ExpectExcelsPivotRecords(const std::string& dir, const std::string& stem) {
  const std::string base = "excel/xlsb_parity/pivot/" + dir + "/" + stem;
  ExpectExcelsRecords(base + ".xlsx", base + ".xlsb");
}

// A pivot withheld by an occupied range, with a page field (pvpage_blocked) or not: Excel's .xlsx and .xlsb saves of
// one book (rich_errors, rich_errors_xlsb). A save from either writes Excel's table records and its anchor's rich
// value, and reads back withheld.
class XlsbParityPivotBlocked : public ::testing::TestWithParam<const char*> {};

/// Every cell record of `package` that follows a BrtValueMeta, as its row, column, record type, vm and error byte,
/// sorted: Excel numbers worksheet parts by creation order, so cells are matched by position, not by part.
std::vector<std::string> ValueMetaCells(const tc::Bytes& package) {
  constexpr std::uint16_t kRowHeader = 0;
  constexpr std::uint16_t kFirstCell = 1;
  constexpr std::uint16_t kLastCell = 11;
  constexpr std::uint16_t kCellError = 3;
  constexpr std::uint16_t kFormulaError = 11;
  constexpr std::uint16_t kValueMeta = 50;
  const auto u32 = [](const tc::Bytes& b, std::size_t at) {
    return b.size() < at + 4U
               ? 0U
               : static_cast<std::uint32_t>(b[at]) | (static_cast<std::uint32_t>(b[at + 1U]) << 8U) |
                     (static_cast<std::uint32_t>(b[at + 2U]) << 16U) | (static_cast<std::uint32_t>(b[at + 3U]) << 24U);
  };
  std::vector<std::string> out;
  for (const auto& [part, records] : tc::ExtractRecords(package, {})) {
    if (part.rfind("xl/worksheets/sheet", 0) != 0) {
      continue;
    }
    std::uint32_t row = 0;
    std::uint32_t vm = 0;
    for (const tc::IndexedRecord& rec : records) {
      if (rec.type == kRowHeader) {
        row = u32(rec.payload, 0);
        vm = 0;
      } else if (rec.type == kValueMeta) {
        vm = u32(rec.payload, 0);
      } else if (rec.type >= kFirstCell && rec.type <= kLastCell) {
        if (vm != 0U) {
          const bool error = (rec.type == kCellError || rec.type == kFormulaError) && rec.payload.size() > 8U;
          out.push_back("R" + std::to_string(row) + "C" + std::to_string(u32(rec.payload, 0)) + " type " +
                        std::to_string(rec.type) + " vm " + std::to_string(vm) + " error " +
                        (error ? std::to_string(rec.payload[8]) : std::string("-")));
        }
        vm = 0;
      }
    }
  }
  std::sort(out.begin(), out.end());
  return out;
}

/// The anchor's rich value: the cells that name one, the metadata part's records and the richData parts, as
/// Excel's save writes them.
void ExpectExcelsRichValues(const tc::Bytes& ours, const tc::Bytes& excel) {
  EXPECT_EQ(ValueMetaCells(ours), ValueMetaCells(excel));
  const auto records = [](const std::optional<tc::Bytes>& part) {
    std::vector<std::pair<std::uint16_t, tc::Bytes>> out;
    for (const tc::IndexedRecord& rec : part ? tc::SplitPart(*part) : std::vector<tc::IndexedRecord>{}) {
      out.emplace_back(rec.type, rec.payload);
    }
    return out;
  };
  const std::optional<tc::Bytes> metadata = tc::ReadPart(excel, "xl/metadata.bin");
  ASSERT_TRUE(metadata.has_value());
  EXPECT_EQ(records(tc::ReadPart(ours, "xl/metadata.bin")), records(metadata));
  std::size_t rich_parts = 0;
  for (const std::string& name : tc::ListParts(excel)) {
    if (name.rfind("xl/richData/", 0) == 0) {
      ++rich_parts;
      const std::optional<tc::Bytes> got = tc::ReadPart(ours, name);
      const std::optional<tc::Bytes> want = tc::ReadPart(excel, name);
      EXPECT_EQ(got ? std::string(got->begin(), got->end()) : std::string("<missing>"),
                std::string(want->begin(), want->end()))
          << name;
    }
  }
  EXPECT_GT(rich_parts, 0U);
}

TEST_P(XlsbParityPivotBlocked, WritesExcelsTableRecords) {
  const std::string stem = GetParam();
  const std::string excel_save = "excel/rich_errors_xlsb/" + stem + ".xlsb";
  for (const std::string& source : {"excel/rich_errors/" + stem + ".xlsx", excel_save}) {
    SCOPED_TRACE(source);
    const tc::Bytes ours = ExpectExcelsRecords(source, excel_save, "xl/pivotTables/");
    ASSERT_FALSE(ours.empty());
    ExpectValid(ours);
    ExpectExcelsRichValues(ours, tc::ReadBytes(std::string(FORMULON_FIXTURES_DIR) + "/" + excel_save));
    auto back = read_xlsb(SpanOf(ours));
    ASSERT_TRUE(back.has_value()) << back.error().message;
    const Workbook& wb = back.value().workbook;
    std::size_t blocked = 0;
    std::size_t pivots = 0;
    for (std::size_t s = 0; s < wb.sheet_count(); ++s) {
      for (const auto& table : wb.sheet(s).pivot_tables()) {
        ++pivots;
        blocked += table != nullptr && table->blocked().has_value() ? 1U : 0U;
      }
    }
    EXPECT_EQ(pivots, 1U);
    EXPECT_EQ(blocked, 1U);
  }
}

INSTANTIATE_TEST_SUITE_P(Rich, XlsbParityPivotBlocked, ::testing::Values("pivot_blocked", "pvpage_blocked"));

// A blocked pivot whose table part the save leaves out keeps a plain anchor; the other rich values stay.
TEST(XlsbParityPivotBlockedLost, LeftOutTableKeepsAPlainAnchor) {
  ReadOptions mac;
  mac.profile = mac_365_en_us_profile();
  const tc::Bytes source = tc::ReadBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/rich_errors/pivot_blocked.xlsx");
  auto loaded = read_ooxml(SpanOf(source), mac);
  ASSERT_TRUE(loaded.has_value()) << loaded.error().message;
  Workbook& wb = loaded.value().workbook;
  pivot::PivotTable* table = nullptr;
  for (std::size_t s = 0; s < wb.sheet_count(); ++s) {
    for (auto& t : wb.sheet(s).mutable_pivot_tables()) {
      table = t.get();
    }
  }
  ASSERT_NE(table, nullptr);
  ASSERT_TRUE(table->blocked().has_value());
  // `dataPosition` has no Excel-saved sample, so the table bridge refuses the table.
  table->mutable_passthrough_attrs().emplace_back("dataPosition", "0");
  auto saved = write_xlsb_with_result(wb);
  ASSERT_TRUE(saved.has_value()) << saved.error().message;
  EXPECT_GT(saved.value().diagnostics.deferred_feature_count, 0U);
  const std::vector<std::string> cells = ValueMetaCells(saved.value().bytes);
  const std::string anchor =
      "R" + std::to_string(table->anchor_row()) + "C" + std::to_string(table->anchor_col()) + " ";
  EXPECT_TRUE(std::none_of(cells.begin(), cells.end(), [&](const std::string& c) { return c.rfind(anchor, 0) == 0; }))
      << ::testing::PrintToString(cells);
  EXPECT_EQ(cells.size(), ValueMetaCells(tc::ReadBytes(std::string(FORMULON_FIXTURES_DIR) +
                                                       "/excel/rich_errors_xlsb/pivot_blocked.xlsb"))
                                  .size() -
                              1U);
}

// A source row left wholly or partly blank (xlsb_parity/pivot/blank, Excel 16.115's saves after a refresh): the
// blank cells and missing items are written as Excel writes them.
class XlsbParityPivotBlank : public ::testing::TestWithParam<const char*> {};

TEST_P(XlsbParityPivotBlank, WritesExcelsPivotRecords) {
  ExpectExcelsPivotRecords("blank", GetParam());
}

INSTANTIATE_TEST_SUITE_P(Blanks, XlsbParityPivotBlank,
                         ::testing::Values("blank_control", "blank_whole_row", "blank_row_field_only",
                                           "blank_value_only", "blank_date_not_on_axis", "blank_control_date_rows",
                                           "blank_date_row_field"));

// A cache over a range, a workbook or sheet-scoped name, a dynamic name or a table, the table resized with and
// without a refresh (xlsb_parity/pivot/source, Excel 16.115's saves).
class XlsbParityPivotSource : public ::testing::TestWithParam<const char*> {};

TEST_P(XlsbParityPivotSource, WritesExcelsPivotRecords) {
  ExpectExcelsPivotRecords("source", GetParam());
}

INSTANTIATE_TEST_SUITE_P(Sources, XlsbParityPivotSource,
                         ::testing::Values("source_control_range", "source_workbook_name", "source_sheet_name",
                                           "source_dynamic_name", "source_table", "source_table_resized_not_refreshed",
                                           "source_table_resized_refreshed", "source_table_on_pivot_sheet"));

// A calculated field over database fields, over another calculated field, with a fractional or integer constant,
// naming one field twice, two at once, and one not used as a data field (xlsb_parity/pivot/calcfield, Excel 16.115's
// saves), against the control with none.
class XlsbParityPivotCalcField : public ::testing::TestWithParam<const char*> {};

TEST_P(XlsbParityPivotCalcField, WritesExcelsPivotRecords) {
  ExpectExcelsPivotRecords("calcfield", GetParam());
}

INSTANTIATE_TEST_SUITE_P(CalcFields, XlsbParityPivotCalcField,
                         ::testing::Values("calcfield_control_none", "calcfield_one", "calcfield_not_data",
                                           "calcfield_int_constant", "calcfield_same_field_twice",
                                           "calcfield_two_chained", "calcfield_two_fields",
                                           "calcfield_two_independent"));

// A cache saved without its data (xlsb_parity/pivot/save_data, Excel 16.115's saves; set through the object model,
// authored, and over a calculated field), against the control that saves it: no records part, the record count
// kept, and the table's asteriskTotals.
class XlsbParityPivotSaveData : public ::testing::TestWithParam<const char*> {};

TEST_P(XlsbParityPivotSaveData, WritesExcelsPivotRecords) {
  ExpectExcelsPivotRecords("save_data", GetParam());
}

INSTANTIATE_TEST_SUITE_P(SaveData, XlsbParityPivotSaveData,
                         ::testing::Values("option_control_s", "option_save_data_off", "authored_save_data_off",
                                           "option_save_data_off_calcfield"));

// A calculated item naming items by position (xlsb_parity/pivot/calc_item_position, Excel 16.115's saves): absolute,
// past the end and `[0]`, relative before and after, mixed with a name, after a sort and a manual move, against the
// control naming its item.
class XlsbParityPivotCalcItemPosition : public ::testing::TestWithParam<const char*> {};

TEST_P(XlsbParityPivotCalcItemPosition, WritesExcelsPivotRecords) {
  ExpectExcelsPivotRecords("calc_item_position", GetParam());
}

INSTANTIATE_TEST_SUITE_P(Positions, XlsbParityPivotCalcItemPosition,
                         ::testing::Values("ctl", "p_abs1", "p_abs2", "p_big", "p_prev", "p_bare", "p_next", "p_mix",
                                           "p_prod", "p_zero", "p_zero_bare", "d_desc_abs1", "d_desc_prev",
                                           "d_move_abs1", "d_move_late"));

// Every x14 value display (xlsb_parity/pivot/show_as, Excel 16.115's saves): percent of the parent row and column,
// percent of the parent total and of the running total over two base fields each, and rank ascending and descending.
class XlsbParityPivotShowAs : public ::testing::TestWithParam<const char*> {};

TEST_P(XlsbParityPivotShowAs, WritesExcelsPivotRecords) {
  ExpectExcelsPivotRecords("show_as", GetParam());
}

INSTANTIATE_TEST_SUITE_P(ShowAs, XlsbParityPivotShowAs,
                         ::testing::Values("K1_parentRow", "K1_parentCol", "K1_parentRegion", "K1_parentBase11",
                                           "P1Z22", "S8_pctRunR", "RKa", "K1_rankDescGrp"));

// Table options with a view-header bit or byte (xlsb_parity/pivot/options, Excel 16.115's saves, set through the
// object model or authored): items shown on empty rows and columns, page fields wrapped down then over and over
// then down, and hidden page items in subtotals, against the controls with page fields and with items shown.
class XlsbParityPivotOptions : public ::testing::TestWithParam<const char*> {};

TEST_P(XlsbParityPivotOptions, WritesExcelsPivotRecords) {
  ExpectExcelsPivotRecords("options", GetParam());
}

INSTANTIATE_TEST_SUITE_P(Options, XlsbParityPivotOptions,
                         ::testing::Values("option_control_p3", "option_control_show_all_only",
                                           "option_page_wrap_2_down_then_over", "option_page_wrap_2_over_then_down",
                                           "option_show_empty_row", "option_show_empty_col",
                                           "option_subtotal_hidden_items", "authored_page_wrap_2_down_over",
                                           "authored_page_wrap_2_over_down", "authored_subtotal_hidden_items"));

// A numeric range group in place on its database field (xlsb_parity/pivot/groups, Excel 16.115's saves, ja-JP and
// en-US): the field keeps its shared items and carries the group, with automatic and manual bounds, on rows and
// columns, against the ungrouped control.
class XlsbParityPivotNumericGroups : public ::testing::TestWithParam<const char*> {};

TEST_P(XlsbParityPivotNumericGroups, WritesExcelsPivotRecords) {
  ExpectExcelsPivotRecords("groups", GetParam());
}

INSTANTIATE_TEST_SUITE_P(NumericGroups, XlsbParityPivotNumericGroups,
                         ::testing::Values("numgroup_rows_auto", "numgroup_rows_control_none",
                                           "numgroup_rows_manual_start", "numgroup_rows_manual_end",
                                           "numgroup_rows_manual_both", "numgroup_cols_auto",
                                           "numgroup_cols_control_none", "numgroup_cols_manual_start",
                                           "numgroup_cols_manual_end", "numgroup_cols_manual_both",
                                           "en-US/numgroup_rows_auto", "en-US/numgroup_rows_control_none",
                                           "en-US/numgroup_cols_auto", "en-US/numgroup_cols_control_none"));

// Excel 16.118's untouched re-saves of older Excel saves (xlsb_parity/pivot/autorefresh): every cache's version
// info lists Autorefresh after its x14 extension. A save of the re-saved .xlsx and a save of the older file both
// write Excel 16.118's records, so a load without Autorefresh gains it on save.
struct AutorefreshCase {
  const char* stem;
  const char* older;  ///< The older Excel save under xlsb_parity/pivot that Excel 16.118 re-saved.
};

class XlsbParityPivotAutorefresh : public ::testing::TestWithParam<AutorefreshCase> {};

TEST_P(XlsbParityPivotAutorefresh, WritesExcelsPivotRecords) {
  ExpectExcelsPivotRecords("autorefresh", GetParam().stem);
  ExpectExcelsRecords(std::string("excel/xlsb_parity/pivot/") + GetParam().older,
                      std::string("excel/xlsb_parity/pivot/autorefresh/") + GetParam().stem + ".xlsb");
}

INSTANTIATE_TEST_SUITE_P(Resaves, XlsbParityPivotAutorefresh,
                         ::testing::Values(AutorefreshCase{"e_shared_cache", "api_built/e_shared_cache.xlsb"},
                                           AutorefreshCase{"source_control_range", "source/source_control_range.xlsx"},
                                           AutorefreshCase{"source_workbook_name", "source/source_workbook_name.xlsx"},
                                           AutorefreshCase{"x14_fill_down", "x14_fill_down.xlsx"},
                                           AutorefreshCase{"x14_show_as", "x14_show_as.xlsb"}));

// The date group's cache refreshes on load, so Excel's save is a refreshed state with its own group labels; the
// group and range records still hold the base field, the parent field and the months and years periods as Excel's.
/// The record types of every field group block in the package's first cache definition, in stream order.
std::vector<std::uint16_t> GroupBlockTypes(const tc::Bytes& package) {
  std::vector<std::uint16_t> types;
  const auto part = tc::ReadPart(package, "xl/pivotCache/pivotCacheDefinition1.bin");
  if (!part) {
    return types;
  }
  bool in_group = false;
  for (const tc::IndexedRecord& rec : tc::SplitPart(*part)) {
    in_group = in_group || rec.type == pivot_records::kBeginPCDFGroup;
    if (in_group) {
      types.push_back(rec.type);
    }
    in_group = in_group && rec.type != pivot_records::kEndPCDFGroup;
  }
  return types;
}

TEST(XlsbParityPivotApiBuiltGroups, WritesExcelsDateGroupRecords) {
  const Saved saved = SaveCase("c_date_group");
  ASSERT_FALSE(saved.bytes.empty());
  EXPECT_EQ(saved.deferred, 0U);
  ExpectValid(saved.bytes);
  EXPECT_EQ(ReloadedReport(saved.bytes), saved.report);

  const tc::Bytes excel =
      tc::ReadBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsb_parity/pivot/api_built/c_date_group.xlsb");
  ASSERT_FALSE(excel.empty());
  const std::set<std::uint16_t> types = {pivot_records::kBeginPCDFGroup, pivot_records::kBeginPCDFGRange};
  std::string diff;
  for (const std::string& line : tc::CompareRecordSets(saved.bytes, excel, types, tc::ByteMask{})) {
    if (line.find("xl/pivot") != std::string::npos) {
      diff += "  " + line + "\n";
    }
  }
  EXPECT_TRUE(diff.empty()) << diff;
  const tc::RecordSet ours = tc::ExtractRecords(saved.bytes, types);
  ASSERT_EQ(ours.count("xl/pivotCache/pivotCacheDefinition1.bin"), 1U);
  EXPECT_EQ(ours.at("xl/pivotCache/pivotCacheDefinition1.bin").size(), 5U);
  // The item texts follow the locale Excel refreshed under; the item lists' records do not: the 14 months as one
  // run, and the one-year years group's 3 items as single string records.
  const std::vector<std::uint16_t> excel_types = GroupBlockTypes(excel);
  ASSERT_FALSE(excel_types.empty());
  EXPECT_EQ(GroupBlockTypes(saved.bytes), excel_types);
}

// A calculated field refreshes its cache on load, so Excel's save is a refreshed state whose styles renumber the
// date field's number format; the calculated field's record, its formula among it, is still Excel's.
TEST(XlsbParityPivotApiBuiltCalcField, WritesExcelsCalculatedFieldRecord) {
  const Saved saved = SaveCase("d_calc_field");
  ASSERT_FALSE(saved.bytes.empty());
  EXPECT_EQ(saved.deferred, 0U);
  ExpectValid(saved.bytes);
  EXPECT_EQ(ReloadedReport(saved.bytes), saved.report);

  const tc::Bytes excel =
      tc::ReadBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsb_parity/pivot/api_built/d_calc_field.xlsb");
  ASSERT_FALSE(excel.empty());
  EXPECT_EQ(PivotNames(ReloadedReport(excel)), PivotNames(saved.report));
  const std::string part = "xl/pivotCache/pivotCacheDefinition1.bin";
  const tc::RecordSet ours = tc::ExtractRecords(saved.bytes, {pivot_records::kBeginPCDField});
  const tc::RecordSet theirs = tc::ExtractRecords(excel, {pivot_records::kBeginPCDField});
  ASSERT_EQ(ours.count(part), 1U);
  ASSERT_EQ(theirs.count(part), 1U);
  ASSERT_EQ(ours.at(part).size(), theirs.at(part).size());
  EXPECT_EQ(ours.at(part).back().payload, theirs.at(part).back().payload);
}

// Whitespace, letter case and trailing zeros in a calculated field's formula do not leave its pivot out of the save.
TEST(XlsbParityPivotApiBuiltCalcField, AFormulaWithSpacesKeepsItsPivot) {
  const Saved plain = SaveCase("d_calc_field");
  const Saved spaced = SaveCase("d_calc_field_spaced");
  ASSERT_FALSE(spaced.bytes.empty());
  EXPECT_EQ(spaced.deferred, 0U);
  ExpectValid(spaced.bytes);
  EXPECT_EQ(ReloadedReport(spaced.bytes), plain.report);
}

void AppendRecord(std::string_view record, void* log) {
  static_cast<std::string*>(log)->append(record);
}

/// A pivot on PV over Sheet1!K1:L4 whose Amt column holds `second` in row 2 (blank when empty), `third` (a date when
/// `third_is_date`) and `fourth_text` (the number 2 when null) below it, then a blank row 5 when `fifth_is_blank`.
/// Returns the xlsb save's deferred count and the warn log written while saving.
std::pair<std::size_t, std::string> SaveRefreshedOver(const char* second, double third = 1.0,
                                                      bool third_is_date = false, const char* fourth_text = nullptr,
                                                      bool fifth_is_blank = false) {
  fm_workbook_t* wb = nullptr;
  EXPECT_EQ(fm_workbook_create_for_profile(kProfile, &wb), 0);
  EXPECT_EQ(fm_sheet_set_text(wb, 0U, 0U, 10U, "Item"), 0);
  EXPECT_EQ(fm_sheet_set_text(wb, 0U, 0U, 11U, "Amt"), 0);
  EXPECT_EQ(fm_sheet_set_text(wb, 0U, 1U, 10U, "C"), 0);
  if (*second != '\0') {
    EXPECT_EQ(fm_sheet_set_text(wb, 0U, 1U, 11U, second), 0);
  }
  EXPECT_EQ(fm_sheet_set_text(wb, 0U, 2U, 10U, "A"), 0);
  EXPECT_EQ(fm_sheet_set_number(wb, 0U, 2U, 11U, third), 0);
  if (third_is_date) {
    std::uint32_t num_fmt = 0;
    EXPECT_EQ(fm_workbook_add_number_format(wb, "yyyy-mm-dd", &num_fmt), 0) << fm_get_last_error_message();
    fm_cell_xf_t xf{};
    xf.num_fmt_id = num_fmt;
    std::uint32_t date_xf = 0;
    EXPECT_EQ(fm_workbook_add_cell_xf(wb, &xf, &date_xf), 0) << fm_get_last_error_message();
    EXPECT_EQ(fm_sheet_set_cell_xf_index(wb, 0U, 2U, 11U, date_xf), 0);
  }
  EXPECT_EQ(fm_sheet_set_text(wb, 0U, 3U, 10U, "B"), 0);
  if (fourth_text != nullptr) {
    EXPECT_EQ(fm_sheet_set_text(wb, 0U, 3U, 11U, fourth_text), 0);
  } else {
    EXPECT_EQ(fm_sheet_set_number(wb, 0U, 3U, 11U, 2.0), 0);
  }
  if (fifth_is_blank) {
    EXPECT_EQ(fm_sheet_set_text(wb, 0U, 4U, 10U, "D"), 0);
  }
  std::uint32_t cache_id = 0;
  EXPECT_EQ(fm_workbook_add_pivot_cache(wb, 0U, &cache_id), 0) << fm_get_last_error_message();
  fm_pivot_worksheet_source_t source{sizeof(fm_pivot_worksheet_source_t), fifth_is_blank ? "K1:L5" : "K1:L4", "Sheet1",
                                     nullptr};
  EXPECT_EQ(fm_workbook_set_pivot_cache_worksheet_source(wb, cache_id, &source), 0) << fm_get_last_error_message();
  EXPECT_EQ(fm_workbook_refresh_pivot_cache(wb, cache_id), 0) << fm_get_last_error_message();
  const Placed p = AddPivot(wb, "PV", cache_id, "PivotS");
  Axis(wb, p, 0U, FM_PIVOT_AXIS_ROW);
  SumOf(wb, p, 1U);
  Project(wb, p);
  std::string log;
  set_structured_log_sink(&AppendRecord, &log);
  set_structured_log_min_level(StructuredLogLevel::kWarn);
  std::uint8_t* bytes = nullptr;
  std::size_t len = 0;
  fm_save_diagnostics_info_t info{};
  info.struct_size = sizeof(info);
  EXPECT_EQ(fm_workbook_save_with_diagnostics(wb, FM_WORKBOOK_FORMAT_XLSB, &bytes, &len, &info), 0);
  set_structured_log_min_level(StructuredLogLevel::kOff);
  set_structured_log_sink(nullptr);
  fm_buffer_destroy(bytes);
  fm_workbook_destroy(wb);
  return {info.deferred_feature_count, log};
}

// A blank source cell in a field with no shared items is written as Excel writes it, so the pivot is not left out.
TEST(XlsbParityPivotApiBuiltBlank, ABlankInAnInlineFieldIsWritten) {
  const auto [deferred, log] = SaveRefreshedOver("");
  EXPECT_EQ(deferred, 0U) << log;
}

// Text beside integral numbers in a field with no shared items is written as Excel writes it.
TEST(XlsbParityPivotApiBuiltMixed, TextBesideIntegralNumbersInAnInlineFieldIsWritten) {
  const auto [deferred, log] = SaveRefreshedOver("x");
  EXPECT_EQ(deferred, 0U) << log;
}

// Text beside a fractional number in a field with no shared items is written as Excel writes it.
TEST(XlsbParityPivotApiBuiltMixed, TextBesideAFractionalNumberInAnInlineFieldIsWritten) {
  const auto [deferred, log] = SaveRefreshedOver("x", 1.5);
  EXPECT_EQ(deferred, 0U) << log;
}

// Text beside a date in a field with no shared items is written as Excel writes it.
TEST(XlsbParityPivotApiBuiltMixed, TextBesideADateInAnInlineFieldIsWritten) {
  const auto [deferred, log] = SaveRefreshedOver("x", 45292.0, true, "y");
  EXPECT_EQ(deferred, 0U) << log;
}

// A date beside a number, with text or a blank cell too, in a field with no shared items is written as Excel writes it.
TEST(XlsbParityPivotApiBuiltMixed, ADateBesideANumberAndTextOrABlankInAnInlineFieldIsWritten) {
  for (const char* second : {"x", ""}) {
    const auto [deferred, log] = SaveRefreshedOver(second, 45292.0, true);
    EXPECT_EQ(deferred, 0U) << second << log;
  }
}

// A date beside a number, text and a blank cell has no known spelling: the pivot is left out, counted, and logged.
TEST(XlsbParityPivotApiBuiltDeferred, MixedTypesInAnInlineFieldAreLeftOutWithTheirReason) {
  const auto [deferred, log] = SaveRefreshedOver("x", 45292.0, true, nullptr, true);
  EXPECT_EQ(deferred, 1U);
  EXPECT_NE(log.find("\"event\":\"xlsb.writer.pivot_deferred\""), std::string::npos) << log;
}

/// The xlsx cache definition of `wb`'s first cache.
std::string CacheDefinitionXml(fm_workbook_t* wb) {
  std::uint8_t* bytes = nullptr;
  std::size_t len = 0;
  EXPECT_EQ(fm_workbook_save(wb, FM_WORKBOOK_FORMAT_XLSX, &bytes, &len), 0) << fm_get_last_error_message();
  const tc::Bytes package(bytes, bytes + len);
  fm_buffer_destroy(bytes);
  const std::optional<tc::Bytes> part = tc::ReadPart(package, "xl/pivotCache/pivotCacheDefinition1.xml");
  return part.has_value() ? std::string(part->begin(), part->end()) : std::string();
}

// Adding, editing or removing a calculated field leaves the records what the refresh read, so the cache built through
// the API saves without refreshOnLoad.
TEST(XlsbParityPivotApiBuiltCalculatedField, FieldEditsKeepTheCacheRefreshed) {
  fm_workbook_t* wb = nullptr;
  ASSERT_EQ(fm_workbook_create_for_profile(kProfile, &wb), 0);
  BuildCase("d_calc_field", wb);
  std::uint32_t cache_id = 0;
  ASSERT_EQ(fm_workbook_get_pivot_cache_id_at(wb, 0U, &cache_id), 0);
  constexpr std::size_t kMargin = 5;
  std::string xml = CacheDefinitionXml(wb);
  EXPECT_NE(xml.find("name=\"Margin\""), std::string::npos) << xml;
  EXPECT_EQ(xml.find("refreshOnLoad"), std::string::npos) << xml;
  ASSERT_EQ(fm_workbook_set_pivot_cache_calculated_field_formula(wb, cache_id, kMargin, "=Amt*0.2"), 0)
      << fm_get_last_error_message();
  xml = CacheDefinitionXml(wb);
  EXPECT_EQ(xml.find("refreshOnLoad"), std::string::npos) << xml;
  ASSERT_EQ(fm_workbook_remove_pivot_cache_calculated_field(wb, cache_id, kMargin), 0) << fm_get_last_error_message();
  xml = CacheDefinitionXml(wb);
  EXPECT_EQ(xml.find("name=\"Margin\""), std::string::npos) << xml;
  EXPECT_EQ(xml.find("refreshOnLoad"), std::string::npos) << xml;
  fm_workbook_destroy(wb);
}

/// The pivot table parts of a saved package.
std::size_t PivotTableParts(const std::vector<std::uint8_t>& bytes) {
  std::size_t out = 0;
  for (const std::string& part : tc::ListParts(bytes)) {
    out += part.rfind("xl/pivotTables/pivotTable", 0) == 0U ? 1U : 0U;
  }
  return out;
}

/// The xlsb save of case `name` after the engine's own xlsx save of it is read back.
Saved SaveThroughXlsx(const std::string& name) {
  Saved out;
  fm_workbook_t* built = nullptr;
  EXPECT_EQ(fm_workbook_create_for_profile(kProfile, &built), 0) << fm_get_last_error_message();
  BuildCase(name, built);
  out.report = Report(built);
  std::uint8_t* xlsx = nullptr;
  std::size_t xlsx_len = 0;
  EXPECT_EQ(fm_workbook_save(built, FM_WORKBOOK_FORMAT_XLSX, &xlsx, &xlsx_len), 0) << fm_get_last_error_message();
  fm_workbook_destroy(built);
  fm_load_options_spec_t options{sizeof(fm_load_options_spec_t), kProfile};
  fm_workbook_t* wb = nullptr;
  EXPECT_EQ(fm_workbook_load(xlsx, xlsx_len, &options, &wb), 0) << fm_get_last_error_message();
  fm_buffer_destroy(xlsx);
  std::uint8_t* bytes = nullptr;
  std::size_t len = 0;
  fm_save_diagnostics_info_t info{};
  info.struct_size = sizeof(fm_save_diagnostics_info_t);
  const fm_status_t status = fm_workbook_save_with_diagnostics(wb, FM_WORKBOOK_FORMAT_XLSB, &bytes, &len, &info);
  fm_workbook_destroy(wb);
  EXPECT_EQ(status, 0) << fm_get_last_error_message();
  if (status == 0) {
    out.bytes.assign(bytes, bytes + len);
    fm_buffer_destroy(bytes);
  }
  out.deferred = info.deferred_feature_count;
  return out;
}

/// The BrtBeginPivotCacheDef payloads of a package.
std::vector<tc::Bytes> CacheDefinitions(const tc::Bytes& package) {
  std::vector<tc::Bytes> out;
  for (const auto& [part, records] : tc::ExtractRecords(package, {pivot_records::kBeginPivotCacheDef})) {
    for (const tc::IndexedRecord& rec : records) {
      out.push_back(rec.payload);
    }
  }
  return out;
}

// A pivot reopened from the engine's xlsx save, whose cache no refresh dated, is written to xlsb as Excel saves that
// xlsx without a refresh: the version triple, refreshedDate 0 and no refreshedBy.
TEST(XlsbParityPivotApiBuiltReopened, WritesTheCacheAsExcelSavesItWithoutARefresh) {
  for (const char* name : {"a_plain", "b_page_filter"}) {
    const Saved saved = SaveThroughXlsx(name);
    ASSERT_FALSE(saved.bytes.empty()) << name;
    EXPECT_EQ(saved.deferred, 0U) << name;
    ExpectValid(saved.bytes);
    EXPECT_EQ(PivotNames(ReloadedReport(saved.bytes)), PivotNames(saved.report)) << name;
    const tc::Bytes excel =
        tc::ReadBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsb_parity/pivot/api_built/" + name + ".xlsb");
    const std::vector<tc::Bytes> ours = CacheDefinitions(saved.bytes);
    const std::vector<tc::Bytes> theirs = CacheDefinitions(excel);
    ASSERT_EQ(ours.size(), 1U) << name;
    ASSERT_EQ(theirs.size(), 1U) << name;
    ASSERT_GE(ours[0].size(), 17U);
    ASSERT_GE(theirs[0].size(), 17U);
    // Bytes 0-2 the version triple, 8-15 refreshedDate, 16 the flag naming a refreshedBy.
    for (const std::size_t offset : {0U, 1U, 2U, 8U, 9U, 10U, 11U, 12U, 13U, 14U, 15U, 16U}) {
      EXPECT_EQ(ours[0][offset], theirs[0][offset]) << name << " byte " << offset;
    }
  }
}

// A rank and a percent-of-running-total display are written with their x14 display mode and read back with it.
class XlsbParityPivotApiBuiltX14ShowAs : public ::testing::TestWithParam<const char*> {};

TEST_P(XlsbParityPivotApiBuiltX14ShowAs, WritesTheDisplayAndReadsItBack) {
  const Saved saved = SaveCase(GetParam());
  ASSERT_FALSE(saved.bytes.empty());
  EXPECT_EQ(saved.deferred, 0U);
  ExpectValid(saved.bytes);
  EXPECT_EQ(ReloadedReport(saved.bytes), saved.report);
}

INSTANTIATE_TEST_SUITE_P(Modes, XlsbParityPivotApiBuiltX14ShowAs, ::testing::Values("h_rank", "i_running_percent"));

/// The BrtBeginPCDFGRange payloads (groupBy, flags, start, end, interval) of a package's caches.
std::vector<tc::Bytes> RangeGroups(const tc::Bytes& package) {
  std::vector<tc::Bytes> out;
  for (const auto& [part, records] : tc::ExtractRecords(package, {pivot_records::kBeginPCDFGRange})) {
    for (const tc::IndexedRecord& rec : records) {
      out.push_back(rec.payload);
    }
  }
  return out;
}

// A quarter group over dates and a numeric range group are written: groupBy 6 with the date bit and the automatic
// bounds, and groupBy 0 with the bounds as numbers and no date bit. The saves read back with their pivots.
TEST(XlsbParityPivotApiBuiltGroups, WritesQuarterAndNumericRangeGroups) {
  const struct {
    const char* name;
    std::uint8_t group_by;
    std::uint8_t flags;
  } kCases[] = {{"f_quarter_group", 6U, 0x07U}, {"g_numeric_group", 0U, 0x03U}};
  for (const auto& c : kCases) {
    SCOPED_TRACE(c.name);
    const Saved saved = SaveCase(c.name);
    ASSERT_FALSE(saved.bytes.empty());
    EXPECT_EQ(saved.deferred, 0U);
    ExpectValid(saved.bytes);
    EXPECT_EQ(PivotNames(ReloadedReport(saved.bytes)), PivotNames(saved.report));
    bool found = false;
    for (const tc::Bytes& range : RangeGroups(saved.bytes)) {
      ASSERT_GE(range.size(), 2U);
      found = found || (range[0] == c.group_by && range[1] == c.flags);
    }
    EXPECT_TRUE(found);
  }
}

// The numeric group is written on the Amt field itself: the reload holds the five source fields and reads the group
// from field 3 alone.
TEST(XlsbParityPivotApiBuiltGroups, WritesTheNumericGroupOnItsOwnField) {
  const Saved saved = SaveCase("g_numeric_group");
  ASSERT_FALSE(saved.bytes.empty());
  fm_workbook_t* wb = nullptr;
  fm_load_options_spec_t options{sizeof(fm_load_options_spec_t), kProfile};
  ASSERT_EQ(fm_workbook_load(saved.bytes.data(), saved.bytes.size(), &options, &wb), 0) << fm_get_last_error_message();
  std::uint32_t cache_id = 0;
  EXPECT_EQ(fm_sheet_get_pivot_cache_id(wb, 1U, 0U, &cache_id), 0) << fm_get_last_error_message();
  std::size_t fields = 0;
  EXPECT_EQ(fm_workbook_get_pivot_cache_field_count(wb, cache_id, &fields), 0);
  EXPECT_EQ(fields, 5U);
  for (std::size_t field = 0; field < 5U; ++field) {
    std::int32_t present = -1;
    fm_pivot_numeric_group_t group{};
    group.struct_size = sizeof(group);
    EXPECT_EQ(fm_sheet_get_pivot_field_numeric_group(wb, 1U, 0U, field, &present, &group), 0)
        << fm_get_last_error_message();
    EXPECT_EQ(present, field == 3U ? 1 : 0) << field;
    if (field == 3U) {
      EXPECT_EQ(group.interval, 50.0);
    }
  }
  fm_workbook_destroy(wb);

  // The group record names Amt as its own base and no parent; the bounds follow the data, and the twelve source
  // values stay shared items under the five group items.
  auto back = read_xlsb(SpanOf(saved.bytes));
  ASSERT_TRUE(back.has_value()) << back.error().message;
  const auto& caches = back.value().workbook.pivot_caches();
  ASSERT_EQ(caches.size(), 1U);
  const auto& amt = caches[0]->fields()[3];
  ASSERT_TRUE(amt.field_group.has_value());
  EXPECT_EQ(amt.field_group->base, std::optional<std::uint32_t>(3U));
  EXPECT_FALSE(amt.field_group->par.has_value());
  EXPECT_EQ(amt.field_group->kind, pivot::GroupKind::Range);
  EXPECT_EQ(amt.field_group->range.by, pivot::GroupBy::Range);
  EXPECT_FALSE(amt.field_group->range.is_date);
  EXPECT_EQ(amt.field_group->range.start_num, 100.0);
  EXPECT_EQ(amt.field_group->range.end_num, 210.0);
  EXPECT_TRUE(amt.field_group->range.auto_start);
  EXPECT_TRUE(amt.field_group->range.auto_end);
  EXPECT_EQ(amt.field_group->group_items.size(), 5U);
  EXPECT_EQ(amt.shared_items.size(), static_cast<std::size_t>(kRows));
}

// A pivot table the records cannot hold is left out alone; the other table on its cache is saved.
TEST(XlsbParityPivotApiBuiltDeferred, ARefusedTableLeavesTheOthersOfItsCache) {
  for (const std::size_t refused : {std::size_t{0}, std::size_t{1}}) {
    SCOPED_TRACE(refused);
    fm_workbook_t* wb = nullptr;
    ASSERT_EQ(fm_workbook_create_for_profile(kProfile, &wb), 0) << fm_get_last_error_message();
    BuildCase("e_shared_cache", wb);
    // Hidden drop-down buttons have no known place in the records.
    fm_pivot_options_patch_t patch{};
    patch.struct_size = sizeof(patch);
    patch.show_data_drop_down_op = FM_PATCH_OP_SET;
    patch.show_data_drop_down = 0;
    EXPECT_EQ(fm_sheet_update_pivot_options(wb, refused + 1U, 0U, &patch), 0) << fm_get_last_error_message();
    const std::vector<std::string> names = PivotNames(Report(wb));
    ASSERT_EQ(names.size(), 2U);
    std::uint8_t* data = nullptr;
    std::size_t len = 0;
    fm_save_diagnostics_info_t info{};
    info.struct_size = sizeof(info);
    ASSERT_EQ(fm_workbook_save_with_diagnostics(wb, FM_WORKBOOK_FORMAT_XLSB, &data, &len, &info), 0)
        << fm_get_last_error_message();
    fm_workbook_destroy(wb);
    const std::vector<std::uint8_t> bytes(data, data + len);
    fm_buffer_destroy(data);
    EXPECT_EQ(info.deferred_feature_count, 1U);
    ExpectValid(bytes);
    EXPECT_EQ(PivotTableParts(bytes), 1U);
    EXPECT_EQ(PivotNames(ReloadedReport(bytes)), (std::vector<std::string>{names[1U - refused]}));
  }
}

// Every pivot the model holds is either written or counted as left out.
TEST(XlsbParityPivotApiBuiltCount, EveryPivotIsWrittenOrCounted) {
  for (const char* name : {"a_plain", "b_page_filter", "c_date_group", "d_calc_field", "e_shared_cache",
                           "f_quarter_group", "g_numeric_group", "h_rank", "i_running_percent"}) {
    const Saved saved = SaveCase(name);
    ASSERT_FALSE(saved.bytes.empty()) << name;
    EXPECT_EQ(PivotTableParts(saved.bytes) + saved.deferred, PivotNames(saved.report).size()) << name;
  }
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
