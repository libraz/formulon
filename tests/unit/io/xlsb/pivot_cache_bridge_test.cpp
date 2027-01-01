#include "io/xlsb/pivot_cache_bridge.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <initializer_list>
#include <iterator>
#include <limits>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "io/pivot_cache_reader.h"
#include "io/xlsb/pivot_cache_definition_records.h"
#include "io/xlsb/pivot_calc_item_records.h"
#include "io/xlsb/pivot_part_plan.h"
#include "io/xlsb/pivot_records_common.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/writer.h"
#include "io/xsd_double.h"
#include "io/zip_reader.h"
#include "pivot/field_grouping.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_formula_host.h"
#include "pivot_twin_corpus.h"
#include "utils/error.h"
#include "utils/resource_budget.h"
#include "value.h"
#include "workbook.h"
#include "xlsb_twin_compare.h"
#include "zip_repack_helpers.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

using ItemEntries = std::vector<pivot_cache_definition::ItemEntry>;

/// Encodes `cache` with its formulas parsed as the workbook writer parses them.
Expected<XlsbPivotCacheParts, Error> ToXlsb(const pivot::PivotCache& cache, bool date1904,
                                            std::string_view records_rel_id) {
  pivot::ParsedCacheFormulas formulas;
  Workbook::parse_pivot_cache_formulas(cache, &formulas);
  return pivot_cache_to_xlsb(cache, std::move(formulas), date1904, default_excel_profile().host, records_rel_id);
}

/// One cache of a corpus package: its two binary parts and the xlsx twin's parts of the same number.
struct CacheCase {
  std::string label;
  std::vector<std::uint8_t> definition;
  std::vector<std::uint8_t> records;
  std::vector<std::uint8_t> xlsx_definition;
  std::vector<std::uint8_t> xlsx_records;
  bool date1904 = false;
};

std::vector<std::uint8_t> ZipEntry(const std::vector<std::uint8_t>& package, const std::string& name) {
  ZipReader zip;
  if (!zip.open(SpanOf(package))) {
    return {};
  }
  auto bytes = zip.read_entry(name);
  return bytes ? std::move(bytes.value()) : std::vector<std::uint8_t>{};
}

/// `<case>.xlsx` for `<case>.xlsb` and for a second save `<case>.2.xlsb`.
std::string TwinOf(const std::string& xlsb_path) {
  std::string stem = xlsb_path.substr(0, xlsb_path.size() - 5U);
  if (stem.size() > 2U && stem.compare(stem.size() - 2U, 2U, ".2") == 0) {
    stem.resize(stem.size() - 2U);
  }
  return stem + ".xlsx";
}

/// The cache-item twins of xlsb_parity/pivot (both Excel saves of each where there are two) and the blank-row twins.
std::vector<std::string> ItemKindPaths() {
  const std::string root = std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsb_parity/pivot/";
  std::vector<std::string> paths;
  for (const char* stem : {"item_bare_m", "item_mixed_d", "item_b_e", "inline_datetime"}) {
    for (const char* save : {".xlsb", ".2.xlsb"}) {
      paths.push_back(root + stem + save);
    }
  }
  for (const char* stem :
       {"calc_items", "calc_items2", "calc_items_column", "d1904_inline", "d1904_items", "run_threshold"}) {
    paths.push_back(root + stem + ".xlsb");
  }
  // Source rows left blank: missing items and blank inline cells.
  for (const char* stem : {"blank_control", "blank_whole_row", "blank_row_field_only", "blank_value_only",
                           "blank_date_not_on_axis", "blank_control_date_rows", "blank_date_row_field"}) {
    paths.push_back(root + "blank/" + stem + ".xlsb");
  }
  // Calculated fields, and calculated items naming items by position.
  for (const char* stem :
       {"calcfield_control_none", "calcfield_one", "calcfield_not_data", "calcfield_int_constant",
        "calcfield_same_field_twice", "calcfield_two_chained", "calcfield_two_fields", "calcfield_two_independent"}) {
    paths.push_back(root + "calcfield/" + stem + ".xlsb");
  }
  for (const char* stem : {"ctl", "p_abs1", "p_abs2", "p_big", "p_prev", "p_bare", "p_next", "p_mix", "p_prod",
                           "p_zero", "p_zero_bare", "d_desc_abs1", "d_desc_prev", "d_move_abs1", "d_move_late"}) {
    paths.push_back(root + "calc_item_position/" + stem + ".xlsb");
  }
  return paths;
}

std::vector<CacheCase> Cases(const std::string& xlsb_path) {
  const std::string kDefinitionPrefix = "xl/pivotCache/pivotCacheDefinition";
  const std::string xlsx_path = TwinOf(xlsb_path);
  const std::vector<std::uint8_t> xlsx = ReadFixtureFile(xlsx_path);
  const std::vector<std::uint8_t> workbook = ZipEntry(xlsx, "xl/workbook.xml");
  const std::string workbook_xml(workbook.begin(), workbook.end());
  const bool date1904 = workbook_xml.find("date1904=\"1\"") != std::string::npos ||
                        workbook_xml.find("date1904=\"true\"") != std::string::npos;
  const auto records = pivot_twins::Parts(xlsb_path, "xl/pivotCache/pivotCacheRecords");
  std::vector<CacheCase> out;
  for (const auto& [name, bytes] : pivot_twins::Parts(xlsb_path, kDefinitionPrefix)) {
    const std::string number = name.substr(kDefinitionPrefix.size(), name.size() - kDefinitionPrefix.size() - 4U);
    CacheCase c;
    c.label = xlsb_path + " " + name;
    c.definition = bytes;
    c.date1904 = date1904;
    for (const auto& [records_name, records_bytes] : records) {
      if (records_name == "xl/pivotCache/pivotCacheRecords" + number + ".bin") {
        c.records = records_bytes;
      }
    }
    c.xlsx_definition = ZipEntry(xlsx, kDefinitionPrefix + number + ".xml");
    c.xlsx_records = ZipEntry(xlsx, "xl/pivotCache/pivotCacheRecords" + number + ".xml");
    EXPECT_FALSE(c.records.empty()) << c.label << " has no records part";
    EXPECT_FALSE(c.xlsx_definition.empty()) << c.label << " has no xlsx twin";
    out.push_back(std::move(c));
  }
  return out;
}

std::string Fixture(const std::string& stem) {
  std::vector<std::string> paths = pivot_twins::CorpusPaths();
  for (const std::string& path : ItemKindPaths()) {
    paths.push_back(path);
  }
  for (const std::string& path : paths) {
    const std::string suffix = "/" + stem + ".xlsb";
    if (path.size() >= suffix.size() && path.compare(path.size() - suffix.size(), suffix.size(), suffix) == 0) {
      return path;
    }
  }
  ADD_FAILURE() << "no corpus package " << stem;
  return {};
}

pivot::PivotCache FromXlsb(const CacheCase& c) {
  auto cache = pivot_cache_from_xlsb(SpanOf(c.definition), SpanOf(c.records), c.date1904);
  EXPECT_TRUE(cache.has_value()) << c.label << ": " << (cache ? "" : cache.error().message());
  return cache ? std::move(cache.value()) : pivot::PivotCache{};
}

pivot::PivotCache FirstCache(const std::string& stem, std::size_t index = 0) {
  const std::vector<CacheCase> cases = Cases(Fixture(stem));
  if (index >= cases.size()) {
    ADD_FAILURE() << stem << " has no cache " << index;
    return pivot::PivotCache{};
  }
  return FromXlsb(cases[index]);
}

std::string RecordsRelId(const std::vector<std::uint8_t>& definition) {
  auto doc = decode_pivot_cache_definition(SpanOf(definition));
  if (!doc) {
    return std::string();
  }
  return doc.value().rich ? doc.value().rich->records_rel_id : doc.value().records_rel_id;
}

void ExpectSameHints(const pivot::SharedItemsHints& a, const pivot::SharedItemsHints& b, const std::string& where) {
  EXPECT_EQ(a.contains_number, b.contains_number) << where;
  EXPECT_EQ(a.contains_integer, b.contains_integer) << where;
  EXPECT_EQ(a.contains_date, b.contains_date) << where;
  EXPECT_EQ(a.contains_string, b.contains_string) << where;
  EXPECT_EQ(a.contains_blank, b.contains_blank) << where;
  EXPECT_EQ(a.contains_semi_mixed, b.contains_semi_mixed) << where;
  EXPECT_EQ(a.contains_non_date, b.contains_non_date) << where;
  EXPECT_EQ(a.contains_mixed_types, b.contains_mixed_types) << where;
  EXPECT_EQ(a.has_contains_number, b.has_contains_number) << where;
  EXPECT_EQ(a.has_contains_integer, b.has_contains_integer) << where;
  EXPECT_EQ(a.has_contains_date, b.has_contains_date) << where;
  EXPECT_EQ(a.has_contains_string, b.has_contains_string) << where;
  EXPECT_EQ(a.has_contains_blank, b.has_contains_blank) << where;
  EXPECT_EQ(a.has_contains_semi_mixed, b.has_contains_semi_mixed) << where;
  EXPECT_EQ(a.has_contains_non_date, b.has_contains_non_date) << where;
  EXPECT_EQ(a.has_contains_mixed_types, b.has_contains_mixed_types) << where;
  EXPECT_EQ(a.has_min_value, b.has_min_value) << where;
  EXPECT_EQ(a.has_max_value, b.has_max_value) << where;
  EXPECT_EQ(a.has_min_date, b.has_min_date) << where;
  EXPECT_EQ(a.has_max_date, b.has_max_date) << where;
  EXPECT_EQ(a.min_value, b.min_value) << where;
  EXPECT_EQ(a.max_value, b.max_value) << where;
  EXPECT_EQ(a.min_date, b.min_date) << where;
  EXPECT_EQ(a.max_date, b.max_date) << where;
  EXPECT_EQ(a.present, b.present) << where;
  EXPECT_EQ(a.extra_attrs, b.extra_attrs) << where;
}

void ExpectSameGroup(const pivot::FieldGroup& a, const pivot::FieldGroup& b, const std::string& where) {
  EXPECT_EQ(a.par, b.par) << where;
  EXPECT_EQ(a.base, b.base) << where;
  EXPECT_EQ(a.kind, b.kind) << where;
  EXPECT_EQ(a.range.by, b.range.by) << where;
  EXPECT_EQ(a.range.is_date, b.range.is_date) << where;
  EXPECT_EQ(a.range.start_date, b.range.start_date) << where;
  EXPECT_EQ(a.range.end_date, b.range.end_date) << where;
  EXPECT_EQ(a.range.start_num, b.range.start_num) << where;
  EXPECT_EQ(a.range.end_num, b.range.end_num) << where;
  EXPECT_EQ(a.range.auto_start, b.range.auto_start) << where;
  EXPECT_EQ(a.range.auto_end, b.range.auto_end) << where;
  EXPECT_EQ(a.range.interval, b.range.interval) << where;
  EXPECT_EQ(a.discrete_map, b.discrete_map) << where;
  EXPECT_EQ(a.group_items, b.group_items) << where;
  EXPECT_EQ(a.group_item_is_date, b.group_item_is_date) << where;
  EXPECT_EQ(a.extra_attrs, b.extra_attrs) << where;
}

void ExpectSameArea(const pivot::PivotArea& a, const pivot::PivotArea& b, const std::string& where) {
  EXPECT_EQ(a.cache_index, b.cache_index) << where;
  EXPECT_EQ(a.outline, b.outline) << where;
  EXPECT_EQ(a.field_position, b.field_position) << where;
  EXPECT_EQ(a.extra_attrs, b.extra_attrs) << where;
  EXPECT_EQ(a.extra_children_xml, b.extra_children_xml) << where;
  ASSERT_EQ(a.references.size(), b.references.size()) << where;
  for (std::size_t i = 0; i < a.references.size(); ++i) {
    EXPECT_EQ(a.references[i].field, b.references[i].field) << where;
    EXPECT_EQ(a.references[i].items, b.references[i].items) << where;
    EXPECT_EQ(a.references[i].extra_attrs, b.references[i].extra_attrs) << where;
    EXPECT_EQ(a.references[i].extra_children_xml, b.references[i].extra_children_xml) << where;
  }
}

/// Every member a cache part carries, `cache_id` (workbook part) aside.
void ExpectSameCache(const pivot::PivotCache& a, const pivot::PivotCache& b, const std::string& label) {
  EXPECT_EQ(a.passthrough_attrs(), b.passthrough_attrs()) << label;
  EXPECT_EQ(a.save_data(), b.save_data()) << label;
  EXPECT_EQ(a.missing_items_limit(), b.missing_items_limit()) << label;
  EXPECT_EQ(a.refresh_on_load_attr(), b.refresh_on_load_attr()) << label;
  EXPECT_EQ(a.cache_source_attrs(), b.cache_source_attrs()) << label;
  EXPECT_EQ(a.cache_source_children_xml(), b.cache_source_children_xml()) << label;
  EXPECT_EQ(a.worksheet_source().present, b.worksheet_source().present) << label;
  EXPECT_EQ(a.worksheet_source().ref, b.worksheet_source().ref) << label;
  EXPECT_EQ(a.worksheet_source().sheet, b.worksheet_source().sheet) << label;
  EXPECT_EQ(a.worksheet_source().name, b.worksheet_source().name) << label;
  EXPECT_EQ(a.trailing_children_xml(), b.trailing_children_xml()) << label;
  EXPECT_EQ(a.trailing_children_after_calculated_xml(), b.trailing_children_after_calculated_xml()) << label;

  ASSERT_EQ(a.fields().size(), b.fields().size()) << label;
  for (std::size_t i = 0; i < a.fields().size(); ++i) {
    const pivot::PivotCacheField& fa = a.fields()[i];
    const pivot::PivotCacheField& fb = b.fields()[i];
    const std::string where = label + " field " + std::to_string(i);
    EXPECT_EQ(fa.name, fb.name) << where;
    EXPECT_EQ(fa.shared_items, fb.shared_items) << where;
    EXPECT_EQ(fa.shared_item_is_date, fb.shared_item_is_date) << where;
    EXPECT_EQ(fa.shared_item_is_calculated, fb.shared_item_is_calculated) << where;
    EXPECT_EQ(fa.shared_item_is_missing, fb.shared_item_is_missing) << where;
    ExpectSameHints(fa.shared_items_hints, fb.shared_items_hints, where);
    EXPECT_EQ(fa.is_database_field, fb.is_database_field) << where;
    EXPECT_EQ(fa.num_fmt_id, fb.num_fmt_id) << where;
    ASSERT_EQ(fa.field_group.has_value(), fb.field_group.has_value()) << where;
    if (fa.field_group) {
      ExpectSameGroup(*fa.field_group, *fb.field_group, where);
    }
    EXPECT_EQ(fa.formula, fb.formula) << where;
    EXPECT_EQ(fa.extra_attrs, fb.extra_attrs) << where;
    EXPECT_EQ(fa.trailing_children_xml, fb.trailing_children_xml) << where;
  }

  ASSERT_EQ(a.calculated_items().size(), b.calculated_items().size()) << label;
  for (std::size_t i = 0; i < a.calculated_items().size(); ++i) {
    const pivot::PivotCalculatedItem& ia = a.calculated_items()[i];
    const pivot::PivotCalculatedItem& ib = b.calculated_items()[i];
    const std::string where = label + " calculated item " + std::to_string(i);
    EXPECT_EQ(ia.cache_field_index, ib.cache_field_index) << where;
    EXPECT_EQ(ia.formula, ib.formula) << where;
    EXPECT_EQ(ia.has_area, ib.has_area) << where;
    EXPECT_EQ(ia.has_field_attr, ib.has_field_attr) << where;
    EXPECT_EQ(ia.extra_children_xml, ib.extra_children_xml) << where;
    ExpectSameArea(ia.area, ib.area, where);
  }

  ASSERT_EQ(a.records().size(), b.records().size()) << label;
  for (std::size_t i = 0; i < a.records().size(); ++i) {
    const std::string where = label + " record " + std::to_string(i);
    EXPECT_EQ(a.records()[i].cells, b.records()[i].cells) << where;
    EXPECT_EQ(a.records()[i].cell_is_index, b.records()[i].cell_is_index) << where;
    EXPECT_EQ(a.records()[i].cell_is_date, b.records()[i].cell_is_date) << where;
  }
}

// Reads an Excel-saved cache, writes it back to Excel's parts and matches the cache read from the xlsx twin.
/// Excel's cache definition part `definition` as a loaded cache is saved: a loaded cache is clean, so a part saved
/// before Excel wrote dataSourceClean gains it.
std::vector<std::uint8_t> CleanSaveOf(const std::vector<std::uint8_t>& definition, const std::string& label) {
  auto decoded = decode_pivot_cache_definition(SpanOf(definition));
  EXPECT_TRUE(decoded.has_value()) << label;
  if (!decoded.has_value()) {
    return {};
  }
  decoded.value().data_source_clean = std::uint8_t{1};
  return encode_pivot_cache_definition(decoded.value());
}

/// Holds the definition part `written` against Excel's `definition`, saved clean; see WithoutAutorefreshExcelPredates.
void ExpectExcelsDefinition(const std::vector<std::uint8_t>& written, const std::vector<std::uint8_t>& definition,
                            const std::string& label) {
  EXPECT_EQ(test::WithoutAutorefreshExcelPredates(written, definition), CleanSaveOf(definition, label)) << label;
}

void ExpectReadsWritesBackAndMatchesTheTwin(const CacheCase& c) {
  auto cache = pivot_cache_from_xlsb(SpanOf(c.definition), SpanOf(c.records), c.date1904);
  ASSERT_TRUE(cache.has_value()) << c.label << ": " << cache.error().message();

  auto parts = ToXlsb(cache.value(), c.date1904, RecordsRelId(c.definition));
  ASSERT_TRUE(parts.has_value()) << c.label << ": " << parts.error().message();
  ExpectExcelsDefinition(parts.value().definition, c.definition, c.label);
  EXPECT_EQ(parts.value().records, c.records) << c.label;

  auto twin = read_pivot_cache_definition(c.xlsx_definition, c.date1904);
  ASSERT_TRUE(twin.has_value()) << c.label << ": " << twin.error().message();
  ASSERT_TRUE(read_pivot_cache_records(c.xlsx_records, twin.value(), kMaxPivotCacheRecordCells, c.date1904).has_value())
      << c.label;
  ExpectSameCache(cache.value(), twin.value(), c.label);
}

TEST(XlsbPivotCacheBridge, CorpusReadsWritesBackAndMatchesTheXlsxTwin) {
  std::size_t caches = 0;
  std::vector<std::string> paths = pivot_twins::CorpusPaths();
  for (const std::string& path : ItemKindPaths()) {
    paths.push_back(path);
  }
  for (const std::string& path : paths) {
    for (const CacheCase& c : Cases(path)) {
      ++caches;
      ExpectReadsWritesBackAndMatchesTheTwin(c);
    }
  }
  EXPECT_GT(caches, 80U);
}

// Excel's xlsb and xlsx saves of caches whose records it keeps as rich: the xlsb cache reads as the xlsx one,
// with its invalid root and rich extensions, and both write Excel's xlsb parts.
TEST(XlsbPivotCacheBridge, RichCacheReadsWritesBackAndMatchesTheXlsxTwin) {
  const std::string root = std::string(FORMULON_FIXTURES_DIR) + "/excel/pivot_rich_records/";
  for (const char* stem :
       {"one_picture", "two_pictures", "picture_and_text", "seven_items", "numeric_field", "one_picture_autorefresh"}) {
    const std::string path = root + stem + ".xlsb";
    const std::vector<std::uint8_t> xlsb = ReadFixtureFile(path);
    const std::vector<std::uint8_t> xlsx = ReadFixtureFile(TwinOf(path));
    CacheCase c;
    c.label = path;
    c.definition = ZipEntry(xlsb, "xl/pivotCache/pivotCacheDefinition1.bin");
    c.records = ZipEntry(xlsb, "xl/pivotCache/pivotCacheRecords1.bin");
    c.xlsx_definition = ZipEntry(xlsx, "xl/pivotCache/pivotCacheDefinition1.xml");
    c.xlsx_records = ZipEntry(xlsx, "xl/pivotCache/richPivotRecords1.xml");
    ASSERT_FALSE(c.records.empty()) << path;
    ASSERT_FALSE(c.xlsx_records.empty()) << path;
    ExpectReadsWritesBackAndMatchesTheTwin(c);

    auto twin = read_pivot_cache_definition(c.xlsx_definition, false);
    ASSERT_TRUE(twin.has_value()) << path << ": " << twin.error().message();
    ASSERT_TRUE(read_pivot_cache_records(c.xlsx_records, twin.value(), kMaxPivotCacheRecordCells, false).has_value())
        << path;
    auto parts = ToXlsb(twin.value(), false, kPivotCacheRecordsRelId);
    ASSERT_TRUE(parts.has_value()) << path << ": " << parts.error().message();
    ExpectExcelsDefinition(parts.value().definition, c.definition, path);
    EXPECT_EQ(parts.value().records, c.records) << path;
  }
}

// One cache per calculated-field formula shape (xlsb_parity/pivot/calcfield/cf3_formula_shapes, Excel 16.115's saves
// of one book, cache N per case): a fraction, an integer past 16 bits and a negative number are PtgNum, a name with a
// space is quoted and a non-ASCII one is not, and functions and strings are Ptg tokens; each reads as its .xlsx
// formula and writes back Excel's records.
TEST(XlsbPivotCacheBridge, CalculatedFieldFormulaShapes) {
  const std::string path =
      std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsb_parity/pivot/calcfield/cf3_formula_shapes.xlsb";
  const std::vector<CacheCase> cases = Cases(path);
  const auto find = [&cases](int number) -> const CacheCase* {
    const std::string suffix = " xl/pivotCache/pivotCacheDefinition" + std::to_string(number) + ".bin";
    for (const CacheCase& c : cases) {
      if (c.label.size() > suffix.size() &&
          c.label.compare(c.label.size() - suffix.size(), suffix.size(), suffix) == 0) {
        return &c;
      }
    }
    ADD_FAILURE() << "no cache " << number;
    return nullptr;
  };
  const struct {
    int number;
    const char* formula;
  } kWritten[] = {{2, "IF(Qty>2,Amount,0)"}, {3, "IF(Qty>2,Amount)"}, {4, "IF(AND(Qty>1,Qty<5),Amount,0)"},
                  {5, "SUM(Amount,Qty)"},    {6, "ABS(Amount-100)"},  {7, "Amount*1.5"},
                  {8, "Amount*70000"},       {9, "Amount*-1"},        {10, "IF(Qty>2,\"x\",0)"},
                  {11, "'Amt Net'*2"},       {12, "数量*2"}};
  for (const auto& w : kWritten) {
    const CacheCase* c = find(w.number);
    ASSERT_NE(c, nullptr);
    SCOPED_TRACE(c->label);
    auto cache = pivot_cache_from_xlsb(SpanOf(c->definition), SpanOf(c->records), c->date1904);
    ASSERT_TRUE(cache.has_value()) << cache.error().message();
    ASSERT_TRUE(cache.value().fields().back().formula.has_value());
    EXPECT_EQ(*cache.value().fields().back().formula, w.formula);
    auto parts = ToXlsb(cache.value(), c->date1904, RecordsRelId(c->definition));
    ASSERT_TRUE(parts.has_value()) << parts.error().message();
    ExpectExcelsDefinition(parts.value().definition, c->definition, c->label);
    EXPECT_EQ(parts.value().records, c->records);
  }
}

TEST(XlsbPivotCacheBridge, CalculatedFieldWithoutFieldNamesHasNoNamesTable) {
  // `#NAME?+1` names no cache field, and Excel writes the field's formula with no BrtBeginPNames block.
  const std::vector<CacheCase> cases = Cases(Fixture("c4_calcfield_ref_renamed"));
  ASSERT_EQ(cases.size(), 1U);
  const CacheCase& c = cases.front();
  const pivot::PivotCache cache = FromXlsb(c);
  ASSERT_FALSE(cache.fields().empty());
  const pivot::PivotCacheField& qq = cache.fields().back();
  EXPECT_EQ(qq.name, "QQ");
  ASSERT_TRUE(qq.formula.has_value());
  EXPECT_EQ(*qq.formula, "#NAME?+1");
  auto parts = ToXlsb(cache, c.date1904, RecordsRelId(c.definition));
  ASSERT_TRUE(parts.has_value()) << parts.error().message();
  ExpectExcelsDefinition(parts.value().definition, c.definition, c.label);
}

TEST(XlsbPivotCacheBridge, MaterialisedGroupFieldsWriteBackExcelsRecords) {
  std::size_t grouped = 0;
  for (const std::string& path : pivot_twins::CorpusPaths()) {
    for (const CacheCase& c : Cases(path)) {
      auto cache = pivot_cache_from_xlsb(SpanOf(c.definition), SpanOf(c.records), c.date1904);
      ASSERT_TRUE(cache.has_value()) << c.label << ": " << cache.error().message();
      const auto& fields = cache.value().fields();
      if (std::all_of(fields.begin(), fields.end(),
                      [](const pivot::PivotCacheField& f) { return f.is_database_field; })) {
        continue;
      }
      ++grouped;
      pivot::materialize_group_fields(cache.value(), c.date1904);
      auto parts = ToXlsb(cache.value(), c.date1904, RecordsRelId(c.definition));
      ASSERT_TRUE(parts.has_value()) << c.label << ": " << parts.error().message();
      EXPECT_EQ(parts.value().records, c.records) << c.label;
    }
  }
  EXPECT_GT(grouped, 0U);
}

TEST(XlsbPivotCacheBridge, SeventeenDigitRangeHintWritesItsValue) {
  // Excel's .xlsx spells this cache's maxValue 8.8000000000000007, the double 8.8.
  const std::vector<std::uint8_t> xlsx =
      ReadFixtureFile(std::string(FORMULON_FIXTURES_DIR) + "/excel/pivot_show_as/S8_runR__sum.xlsx");
  auto cache = read_pivot_cache_definition(ZipEntry(xlsx, "xl/pivotCache/pivotCacheDefinition1.xml"));
  ASSERT_TRUE(cache.has_value()) << cache.error().message();
  ASSERT_TRUE(read_pivot_cache_records(ZipEntry(xlsx, "xl/pivotCache/pivotCacheRecords1.xml"), cache.value()));
  ASSERT_EQ(cache.value().fields()[2].shared_items_hints.max_value, "8.8000000000000007");
  auto parts = ToXlsb(cache.value(), false, "rId1");
  ASSERT_TRUE(parts.has_value()) << parts.error().message();
  auto back = pivot_cache_from_xlsb(SpanOf(parts.value().definition), SpanOf(parts.value().records), false);
  ASSERT_TRUE(back.has_value()) << back.error().message();
  double max = 0.0;
  ASSERT_TRUE(parse_xsd_double(back.value().fields()[2].shared_items_hints.max_value, &max));
  EXPECT_EQ(max, 8.8);
}

TEST(XlsbPivotCacheBridge, InlineErrorRecordCellReadsWritesBackAndMatchesTheXlsxRecords) {
  const std::string root = std::string(FORMULON_FIXTURES_DIR) + "/excel/pivot_show_as/";
  for (const char* stem : {"S8e_pctdiffPrevR__sum", "S8e_runR__sum"}) {
    const std::vector<CacheCase> cases = Cases(root + stem + ".xlsb");
    ASSERT_EQ(cases.size(), 1U) << stem;
    const CacheCase& c = cases.front();
    auto cache = pivot_cache_from_xlsb(SpanOf(c.definition), SpanOf(c.records), c.date1904);
    ASSERT_TRUE(cache.has_value()) << c.label << ": " << cache.error().message();
    ASSERT_EQ(cache.value().records().size(), 13U) << c.label;
    EXPECT_EQ(cache.value().records()[11].cells[2], Value::error(ErrorCode::NA)) << c.label;
    // Amt's range is its data's own extremes, not a sentinel.
    const pivot::SharedItemsHints& amt = cache.value().fields()[2].shared_items_hints;
    EXPECT_EQ(amt.min_value, "-1E+16") << c.label;
    EXPECT_EQ(amt.max_value, "1E+16") << c.label;

    auto parts = ToXlsb(cache.value(), c.date1904, RecordsRelId(c.definition));
    ASSERT_TRUE(parts.has_value()) << c.label << ": " << parts.error().message();
    EXPECT_EQ(test::WithoutAutorefreshExcelPredates(parts.value().definition, c.definition), c.definition) << c.label;
    EXPECT_EQ(parts.value().records, c.records) << c.label;

    auto twin = read_pivot_cache_definition(c.xlsx_definition, c.date1904);
    ASSERT_TRUE(twin.has_value()) << c.label << ": " << twin.error().message();
    ASSERT_TRUE(
        read_pivot_cache_records(c.xlsx_records, twin.value(), kMaxPivotCacheRecordCells, c.date1904).has_value())
        << c.label;
    // The .xlsx is the earlier source save: its definition has another refreshedDate and lacks the xlsb's
    // dataSourceClean extension, so only the records and the field ranges are held against it.
    ASSERT_EQ(twin.value().records().size(), cache.value().records().size()) << c.label;
    for (std::size_t r = 0; r < twin.value().records().size(); ++r) {
      EXPECT_EQ(twin.value().records()[r].cells, cache.value().records()[r].cells) << c.label << " row " << r;
    }
    EXPECT_EQ(twin.value().fields()[2].shared_items_hints.min_value, amt.min_value) << c.label;
    EXPECT_EQ(twin.value().fields()[2].shared_items_hints.max_value, amt.max_value) << c.label;

    auto from_twin = ToXlsb(twin.value(), c.date1904, RecordsRelId(c.definition));
    ASSERT_TRUE(from_twin.has_value()) << c.label << ": " << from_twin.error().message();
    EXPECT_EQ(from_twin.value().records, c.records) << c.label;
  }
}

TEST(XlsbPivotCacheBridge, InlineDateRecordCellIsASerial) {
  const pivot::PivotCache cache = FirstCache("B01_base");
  ASSERT_FALSE(cache.records().empty());
  const pivot::PivotCacheRecord& first = cache.records().front();
  ASSERT_EQ(first.cells.size(), 5U);
  EXPECT_EQ(first.cells[2], Value::number(45296.0));  // 2024-01-05
  ASSERT_EQ(first.cell_is_date.size(), 5U);
  EXPECT_TRUE(first.cell_is_date[2]);
  EXPECT_FALSE(first.cell_is_index[2]);
  EXPECT_EQ(first.cells[1], Value::text("Apple"));
}

TEST(XlsbPivotCacheBridge, WorksheetSourceIsKept) {
  const pivot::PivotCache cache = FirstCache("B01_base");
  EXPECT_TRUE(cache.worksheet_source().present);
  EXPECT_EQ(cache.worksheet_source().ref, "A1:E13");
  EXPECT_EQ(cache.worksheet_source().sheet, "Sheet1");
  const std::vector<std::pair<std::string, std::string>> attrs{{"type", "worksheet"}};
  EXPECT_EQ(cache.cache_source_attrs(), attrs);
}

TEST(XlsbPivotCacheBridge, NumberItemsAndUnusedMissingItem) {
  const pivot::PivotCache cache = FirstCache("A5_C9__sum");
  ASSERT_EQ(cache.fields().size(), 5U);
  const pivot::PivotCacheField& region = cache.fields()[0];
  ASSERT_EQ(region.shared_items.size(), 5U);
  EXPECT_EQ(region.shared_items[3], Value::blank());
  EXPECT_EQ(region.shared_item_is_missing, (std::vector<bool>{false, false, true, true, true}));
  EXPECT_TRUE(region.shared_items_hints.contains_blank);
  const pivot::PivotCacheField& q = cache.fields()[3];
  EXPECT_EQ(q.shared_items, (std::vector<Value>{Value::number(1.0), Value::number(2.0)}));
  EXPECT_EQ(q.shared_items_hints.min_value, "1");
  EXPECT_EQ(q.shared_items_hints.max_value, "2");
}

TEST(XlsbPivotCacheBridge, DateRunUsesExcelCalendar) {
  const pivot::PivotCache cache = FirstCache("pivot_days_end");
  ASSERT_EQ(cache.fields().size(), 3U);
  const pivot::PivotCacheField& d = cache.fields()[0];
  ASSERT_EQ(d.shared_items.size(), 71U);
  EXPECT_EQ(d.shared_items[0], Value::number(0.0));    // 1900-01-00
  EXPECT_EQ(d.shared_items[60], Value::number(60.0));  // 1900-02-29
  EXPECT_EQ(d.shared_items[70], Value::number(70.0));
  EXPECT_EQ(d.shared_item_is_date, std::vector<bool>(71U, true));
  EXPECT_EQ(d.shared_items_hints.min_date, "1899-12-30T00:00:00");
  EXPECT_EQ(d.shared_items_hints.max_date, "1900-03-11T00:00:00");
}

TEST(XlsbPivotCacheBridge, DaysGroupIsRead) {
  const pivot::PivotCache cache = FirstCache("pivot_days_end");
  ASSERT_EQ(cache.fields().size(), 3U);
  ASSERT_TRUE(cache.fields()[0].field_group.has_value());
  EXPECT_EQ(cache.fields()[0].field_group->par, std::optional<std::uint32_t>(2U));
  EXPECT_EQ(cache.fields()[0].field_group->kind, pivot::GroupKind::None);
  const pivot::PivotCacheField& days = cache.fields()[2];
  EXPECT_FALSE(days.is_database_field);
  ASSERT_TRUE(days.field_group.has_value());
  const pivot::FieldGroup& g = *days.field_group;
  EXPECT_EQ(g.base, std::optional<std::uint32_t>(0U));
  EXPECT_EQ(g.kind, pivot::GroupKind::Range);
  EXPECT_EQ(g.range.by, pivot::GroupBy::Days);
  EXPECT_EQ(g.range.start_date, "1899-12-30T00:00:00");
  EXPECT_EQ(g.range.end_date, "1900-02-28T00:00:00");
  EXPECT_TRUE(g.range.auto_start);
  EXPECT_FALSE(g.range.auto_end);
  EXPECT_EQ(g.range.interval, 7.0);
  ASSERT_EQ(g.group_items.size(), 11U);
  EXPECT_EQ(g.group_items.front(), Value::text("<1900/1/0"));
  ASSERT_FALSE(cache.records().empty());
  EXPECT_EQ(cache.records().front().cells[2], Value::blank());
}

// A stored days interval loads as read and saturates past INT32_MAX, as the xlsx reader does.
TEST(XlsbPivotCacheBridge, DaysIntervalLoadsAsReadAndSaturatesPastInt32Max) {
  const std::pair<double, double> kCases[] = {
      {0.0, 0.0}, {1.5, 1.5}, {32768.0, 32768.0}, {2147483647.0, 2147483647.0}, {4294967295.0, 2147483647.0},
  };
  for (const auto& [stored, loaded] : kCases) {
    pivot::PivotCache cache = FirstCache("pivot_days_end");
    cache.mutable_fields()[2].field_group->range.interval = stored;
    auto parts = ToXlsb(cache, false, "rId1");
    ASSERT_TRUE(parts.has_value()) << stored << ": " << parts.error().message();
    auto read = pivot_cache_from_xlsb(SpanOf(parts.value().definition), SpanOf(parts.value().records), false);
    ASSERT_TRUE(read.has_value()) << stored << ": " << read.error().message();
    EXPECT_EQ(read.value().fields()[2].field_group->range.interval, loaded) << stored;
  }
}

// Excel's xlsb of a hand-grouped field: Region2 groups Region's North, South and East by one index per base item.
TEST(XlsbPivotCacheBridge, DiscreteGroupIsRead) {
  const auto expect_group = [](const std::string& stem, const std::vector<std::uint32_t>& map,
                               const std::string& first_item) {
    SCOPED_TRACE(stem);
    const pivot::PivotCache cache = FirstCache(stem);
    ASSERT_EQ(cache.fields().size(), 5U);
    ASSERT_TRUE(cache.fields()[0].field_group.has_value());
    EXPECT_EQ(cache.fields()[0].field_group->par, std::optional<std::uint32_t>(4U));
    EXPECT_EQ(cache.fields()[0].field_group->kind, pivot::GroupKind::None);
    const pivot::PivotCacheField& region2 = cache.fields()[4];
    EXPECT_FALSE(region2.is_database_field);
    ASSERT_TRUE(region2.field_group.has_value());
    const pivot::FieldGroup& g = *region2.field_group;
    EXPECT_EQ(g.par, std::nullopt);
    EXPECT_EQ(g.base, std::optional<std::uint32_t>(0U));
    EXPECT_EQ(g.kind, pivot::GroupKind::Discrete);
    EXPECT_EQ(g.discrete_map, map);
    ASSERT_EQ(g.group_items.size(), 2U);
    EXPECT_EQ(g.group_items[0], Value::text(first_item));
    EXPECT_EQ(g.group_items[1],
              Value::text("\xEF\xBD\xB8\xEF\xBE\x9E\xEF\xBE\x99\xEF\xBD\xB0\xEF\xBE\x8C\xEF\xBE\x9F"
                          "1"));  // halfwidth "グループ1"
  };
  expect_group("G1_discrete_group", {1U, 0U, 1U}, "South");
  expect_group("G2_discrete_group_remapped", {0U, 1U, 1U}, "North");
}

// Only the measured discrete shape is written; every other one is refused with a reason naming it.
TEST(XlsbPivotCacheBridge, RefusesUnmeasuredDiscreteGroupShapes) {
  using Edit = void (*)(pivot::PivotCache&);
  const auto expect_refused = [](Edit edit, const char* reason) {
    SCOPED_TRACE(reason);
    pivot::PivotCache cache = FirstCache("G1_discrete_group");
    ASSERT_EQ(cache.fields().size(), 5U);
    ASSERT_TRUE(cache.fields()[4].field_group.has_value());
    edit(cache);
    auto parts = ToXlsb(cache, false, "rId1");
    ASSERT_FALSE(parts.has_value());
    EXPECT_EQ(parts.error().code, FormulonErrorCode::kIoFeatureNotWritable);
    EXPECT_NE(parts.error().message().find(reason), std::string::npos) << parts.error().message();
  };
  expect_refused([](pivot::PivotCache& c) { c.mutable_fields()[0].field_group->kind = pivot::GroupKind::Range; },
                 "a discrete group over a field that is itself a group");
  expect_refused([](pivot::PivotCache& c) { c.mutable_fields()[4].field_group->discrete_map = {0U, 1U}; },
                 "a discrete group whose map does not cover its base field's items");
  expect_refused([](pivot::PivotCache& c) { c.mutable_fields()[4].field_group->discrete_map = {0U, 1U, 2U}; },
                 "a discrete group mapping a base item to a group item it does not list");
}

// Excel writes four group items or more as one run, and gives a group of groups the first field as its base.
TEST(XlsbPivotCacheBridge, AGroupOfGroupsAndALongGroupListAreWrittenAndRead) {
  pivot::PivotCache cache = FirstCache("G1_discrete_group");
  ASSERT_EQ(cache.fields().size(), 5U);
  pivot::PivotCacheField outer = cache.fields()[4];
  outer.name = "Region3";
  outer.field_group->discrete_map = {1U, 0U, 1U};
  std::vector<Value>& items = cache.mutable_fields()[4].field_group->group_items;
  items.push_back(Value::text("c"));
  items.push_back(Value::text("d"));
  cache.mutable_fields()[4].field_group->par = 5U;
  cache.mutable_fields().push_back(outer);

  auto parts = ToXlsb(cache, false, "rId1");
  ASSERT_TRUE(parts.has_value()) << parts.error().message();
  auto read = pivot_cache_from_xlsb(SpanOf(parts.value().definition), SpanOf(parts.value().records), false);
  ASSERT_TRUE(read.has_value()) << read.error().message();
  ASSERT_EQ(read.value().fields().size(), 6U);
  const pivot::FieldGroup& inner = *read.value().fields()[4].field_group;
  EXPECT_EQ(inner.par, std::optional<std::uint32_t>(5U));
  EXPECT_EQ(inner.base, std::optional<std::uint32_t>(0U));
  ASSERT_EQ(inner.group_items.size(), 4U);
  EXPECT_EQ(inner.group_items[3], Value::text("d"));
  EXPECT_EQ(inner.discrete_map, cache.fields()[4].field_group->discrete_map);
  const pivot::FieldGroup& top = *read.value().fields()[5].field_group;
  EXPECT_EQ(top.par, std::nullopt);
  EXPECT_EQ(top.base, std::optional<std::uint32_t>(0U));
  EXPECT_EQ(top.group_items.size(), 2U);
  EXPECT_EQ(top.discrete_map, (std::vector<std::uint32_t>{1U, 0U, 1U}));
}

TEST(XlsbPivotCacheBridge, CalculatedItemAndItsFlaggedSharedItem) {
  const pivot::PivotCache cache = FirstCache("C13_calc_item");
  const pivot::PivotCacheField& region = cache.fields()[0];
  ASSERT_EQ(region.shared_items.size(), 4U);
  EXPECT_EQ(region.shared_items[3], Value::text("EW"));
  EXPECT_EQ(region.shared_item_is_calculated, (std::vector<bool>{false, false, false, true}));
  ASSERT_EQ(cache.calculated_items().size(), 1U);
  const pivot::PivotCalculatedItem& item = cache.calculated_items().front();
  EXPECT_EQ(item.formula, "Region[East]+Region[West]");
  EXPECT_EQ(item.cache_field_index, 0U);
  EXPECT_FALSE(item.has_field_attr);
  ASSERT_TRUE(item.has_area);
  EXPECT_EQ(item.area.cache_index, std::optional<bool>(true));
  ASSERT_EQ(item.area.references.size(), 1U);
  EXPECT_EQ(item.area.references[0].field, std::optional<std::uint32_t>(0U));
  EXPECT_EQ(item.area.references[0].items, std::vector<std::uint32_t>{3U});
}

// A name pair is the flags byte, then the field and the item: the second item names the second field's first item.
TEST(XlsbPivotCacheBridge, CalculatedItemOverTheSecondField) {
  const pivot::PivotCache cache = FirstCache("calc_items_column");
  ASSERT_EQ(cache.calculated_items().size(), 2U);
  EXPECT_EQ(cache.calculated_items()[0].formula, "Region[North]+Region[South]");
  EXPECT_EQ(cache.calculated_items()[0].cache_field_index, 0U);
  EXPECT_EQ(cache.calculated_items()[1].formula, "Product[A]*2");
  EXPECT_EQ(cache.calculated_items()[1].cache_field_index, 1U);
}

TEST(XlsbPivotCacheBridge, BareMissingItem) {
  const pivot::PivotCache cache = FirstCache("item_bare_m");
  const pivot::PivotCacheField& region = cache.fields()[0];
  ASSERT_EQ(region.shared_items.size(), 4U);
  EXPECT_EQ(region.shared_items[3], Value::blank());
  EXPECT_EQ(region.shared_item_is_missing, std::vector<bool>(4U, false));
  EXPECT_TRUE(region.shared_items_hints.contains_blank);
}

TEST(XlsbPivotCacheBridge, LoneDateAndStringItemsOfAMixedField) {
  const pivot::PivotCache cache = FirstCache("item_mixed_d");
  const pivot::PivotCacheField& date = cache.fields()[2];
  ASSERT_EQ(date.shared_items.size(), 12U);
  EXPECT_EQ(date.shared_items[0], Value::number(45296.0));  // 2024-01-05
  EXPECT_EQ(date.shared_items[2], Value::text("n/a"));
  EXPECT_EQ(date.shared_items[6], Value::text("pending"));
  EXPECT_EQ(date.shared_item_is_date,
            (std::vector<bool>{true, true, false, true, true, true, false, true, true, true, true, true}));
  const pivot::SharedItemsHints& h = date.shared_items_hints;
  EXPECT_TRUE(h.has_contains_mixed_types && h.contains_mixed_types);
  EXPECT_TRUE(h.has_contains_date && h.contains_date);
  EXPECT_FALSE(h.has_contains_string);
  EXPECT_EQ(h.min_date, "2024-01-05T00:00:00");
}

TEST(XlsbPivotCacheBridge, BooleanAndErrorItems) {
  const pivot::PivotCache cache = FirstCache("item_b_e");
  const pivot::PivotCacheField& product = cache.fields()[1];
  ASSERT_EQ(product.shared_items.size(), 7U);
  EXPECT_EQ(product.shared_items[0], Value::boolean(true));
  EXPECT_EQ(product.shared_items[1], Value::boolean(false));
  EXPECT_EQ(product.shared_items[2], Value::error(ErrorCode::NA));
  EXPECT_EQ(product.shared_items[3], Value::error(ErrorCode::Div0));
  EXPECT_EQ(product.shared_items[4], Value::text("Widget"));
}

TEST(XlsbPivotCacheBridge, InlineDateTimeRecordCell) {
  const pivot::PivotCache cache = FirstCache("inline_datetime");
  ASSERT_FALSE(cache.records().empty());
  const double expected = 45296.0 + (6.0 * 3600.0 + 14.0 * 60.0 + 22.0) / 86400.0;  // 2024-01-05T06:14:22
  EXPECT_EQ(cache.records().front().cells[2], Value::number(expected));
  EXPECT_TRUE(cache.records().front().cell_is_date[2]);
  EXPECT_EQ(cache.fields()[2].shared_items_hints.min_date, "2024-01-05T06:14:22");
  EXPECT_EQ(cache.fields()[2].num_fmt_id, std::optional<std::uint32_t>(176U));
}

/// The rgce of the first calculated item of a written definition part.
std::vector<std::uint8_t> WrittenFormula(const pivot::PivotCache& cache) {
  auto parts = ToXlsb(cache, false, "rId1");
  EXPECT_TRUE(parts.has_value());
  if (!parts) {
    return {};
  }
  auto doc = decode_pivot_cache_definition(SpanOf(parts.value().definition));
  EXPECT_TRUE(doc.has_value());
  if (!doc) {
    return {};
  }
  std::size_t pos = 0;
  auto items = pivot_calc::decode_calc_items(doc.value().calculated_items, &pos);
  EXPECT_TRUE(items.has_value());
  return items && !items.value().empty() ? items.value().front().rgce : std::vector<std::uint8_t>{};
}

void ExpectNotWritable(const pivot::PivotCache& cache) {
  auto parts = ToXlsb(cache, false, "rId1");
  ASSERT_FALSE(parts.has_value());
  EXPECT_EQ(parts.error().code, FormulonErrorCode::kIoFeatureNotWritable);
}

/// The rgce of each calculated item of an Excel-saved definition part.
std::vector<std::vector<std::uint8_t>> ExcelFormulas(const std::string& stem) {
  const std::vector<CacheCase> cases = Cases(Fixture(stem));
  std::vector<std::vector<std::uint8_t>> out;
  if (cases.empty()) {
    ADD_FAILURE() << stem;
    return out;
  }
  auto doc = decode_pivot_cache_definition(SpanOf(cases.front().definition));
  EXPECT_TRUE(doc.has_value());
  if (!doc) {
    return out;
  }
  std::size_t pos = 0;
  auto items = pivot_calc::decode_calc_items(doc.value().calculated_items, &pos);
  EXPECT_TRUE(items.has_value());
  if (items) {
    for (const pivot_calc::CalcItem& item : items.value()) {
      out.push_back(item.rgce);
    }
  }
  return out;
}

void ExpectFormulasCompileToExcelsTokens(const std::string& stem, const std::vector<std::string>& formulas) {
  const std::vector<std::vector<std::uint8_t>> excel = ExcelFormulas(stem);
  ASSERT_EQ(excel.size(), formulas.size()) << stem;
  pivot::PivotCache cache = FirstCache("C13_calc_item");
  ASSERT_EQ(cache.calculated_items().size(), 1U);
  for (std::size_t i = 0; i < excel.size(); ++i) {
    cache.mutable_calculated_items()[0].formula = formulas[i];
    EXPECT_EQ(WrittenFormula(cache), excel[i]) << formulas[i];
  }
}

TEST(XlsbPivotCacheBridge, CalculatedItemFormulasCompileToExcelsTokens) {
  ExpectFormulasCompileToExcelsTokens(
      "calc_items", {"-Region[East]", "(Region[East]+Region[West])*2", "Region[East]*3", "Region[West]/2",
                     "Region[North]^2", "Region[East]&Region[West]", "Region[East]>Region[West]"});
  ExpectFormulasCompileToExcelsTokens(
      "calc_items2", {"Region[East]-Region[West]", "Region[East]<Region[West]", "Region[East]=Region[West]",
                      "Region[East]<=Region[West]", "Region[East]>=Region[West]", "Region[East]<>Region[West]"});
}

TEST(XlsbPivotCacheBridge, RefusesUnmeasuredFormulaOperators) {
  pivot::PivotCache cache = FirstCache("C13_calc_item");
  for (const char* formula : {"Region[East] Region[West]", "Region[East],Region[West]", "Region[East]:Region[West]",
                              "Region[East]==Region[West]"}) {
    cache.mutable_calculated_items()[0].formula = formula;
    SCOPED_TRACE(formula);
    ExpectNotWritable(cache);
  }
}

TEST(XlsbPivotCacheBridge, CalculatedItemNumbersWriteAsPtgNum) {
  pivot::PivotCache cache = FirstCache("C13_calc_item");
  for (const char* formula : {"Region[East]*2.5", "Region[East]*70000"}) {
    cache.mutable_calculated_items()[0].formula = formula;
    SCOPED_TRACE(formula);
    auto parts = ToXlsb(cache, false, "rId1");
    ASSERT_TRUE(parts.has_value()) << parts.error().message();
    auto back = pivot_cache_from_xlsb(SpanOf(parts.value().definition), SpanOf(parts.value().records), false);
    ASSERT_TRUE(back.has_value()) << back.error().message();
    ASSERT_EQ(back.value().calculated_items().size(), 1U);
    EXPECT_EQ(back.value().calculated_items()[0].formula, formula);
  }
}

TEST(XlsbPivotCacheBridge, RefusesAFormulaNestedTooDeeplyToParse) {
  pivot::PivotCache cache = FirstCache("C13_calc_item");
  cache.mutable_calculated_items()[0].formula = std::string(300, '(') + "Region[East]" + std::string(300, ')');
  ExpectNotWritable(cache);
}

// Another spelling of a name, function or number writes the same tokens.
TEST(XlsbPivotCacheBridge, AFormulaIsWrittenHoweverItIsSpelled) {
  struct Spelling {
    const char* formula;
    const char* plain;
  };
  constexpr Spelling kSpellings[] = {
      {"Region[ East ]+Region['West']", "Region[East]+Region[West]"},
      {"region[east]+REGION[WEST]", "Region[East]+Region[West]"},
      {"Region[East]*02", "Region[East]*2"},
      {"Region[East]*1.50", "Region[East]*1.5"},
      {"abs(Region[East])", "ABS(Region[East])"},
  };
  pivot::PivotCache cache = FirstCache("C13_calc_item");
  for (const Spelling& s : kSpellings) {
    SCOPED_TRACE(s.formula);
    cache.mutable_calculated_items()[0].formula = s.plain;
    const std::vector<std::uint8_t> plain = WrittenFormula(cache);
    ASSERT_FALSE(plain.empty());
    cache.mutable_calculated_items()[0].formula = s.formula;
    EXPECT_EQ(WrittenFormula(cache), plain);
  }
}

// Spaces and line feeds between tokens are written as a cell formula's are, in the order Excel reads back.
TEST(XlsbPivotCacheBridge, WhitespaceInAFormulaIsKept) {
  pivot::PivotCache cache = FirstCache("C13_calc_item");
  using Bytes = std::vector<std::uint8_t>;
  const Bytes east = {0x18, 0x1D, 0, 0, 0, 0};
  const Bytes west = {0x18, 0x1D, 1, 0, 0, 0};
  const Bytes abs = {0x41, 0x18, 0x00};
  const Bytes add = {0x03};
  const Bytes space = {0x19, 0x40, 0x00, 0x01};
  const Bytes space_before_close = {0x19, 0x40, 0x04, 0x01};
  const Bytes line_feed = {0x19, 0x40, 0x01, 0x01};
  const auto join = [](std::initializer_list<Bytes> parts) {
    Bytes out;
    for (const Bytes& part : parts) {
      out.insert(out.end(), part.begin(), part.end());
    }
    return out;
  };
  cache.mutable_calculated_items()[0].formula = "Region[East] + ABS( Region[West] )";
  EXPECT_EQ(WrittenFormula(cache), join({east, space, west, space_before_close, space, abs, space, add}));
  cache.mutable_calculated_items()[0].formula = "Region[East]+\nABS(Region[West])";
  EXPECT_EQ(WrittenFormula(cache), join({east, west, line_feed, abs, add}));

  for (const char* formula :
       {"Region[East] + ABS( Region[West] )", "Region[East]+\nABS(Region[West])", "Region[East] * -2",
        "Region[East]  *  -2 + Region[West]", "( Region[East] + -1 ) * 2", "LEN( \"a b\" ) + ABS( -3 )"}) {
    SCOPED_TRACE(formula);
    cache.mutable_calculated_items()[0].formula = formula;
    auto parts = ToXlsb(cache, false, "rId1");
    ASSERT_TRUE(parts.has_value()) << parts.error().message();
    auto back = pivot_cache_from_xlsb(SpanOf(parts.value().definition), SpanOf(parts.value().records), false);
    ASSERT_TRUE(back.has_value()) << back.error().message();
    ASSERT_EQ(back.value().calculated_items().size(), 1U);
    EXPECT_EQ(back.value().calculated_items()[0].formula, formula);
  }
}

// IFERROR carries the jump attributes Excel writes in a calculated formula.
TEST(XlsbPivotCacheBridge, IfErrorInAFormulaKeepsItsJumps) {
  pivot::PivotCache cache = FirstCache("C13_calc_item");
  cache.mutable_calculated_items()[0].formula = "IFERROR(Region[East]/0,1)";
  EXPECT_EQ(WrittenFormula(cache),
            (std::vector<std::uint8_t>{0x18, 0x1D, 0,    0,    0,    0,    0x1E, 0,    0,    0x06, 0x19, 0x80,
                                       0x03, 0x00, 0x1E, 0x01, 0x00, 0x19, 0x08, 0x02, 0x00, 0x41, 0xE0, 0x01}));
}

// A function without an id is a token naming its `_xlfn.` record of the workbook; no other record is one.
TEST(XlsbPivotCacheBridge, ALaterFunctionIsNamedThroughTheWorkbook) {
  pivot::PivotCache cache = FirstCache("C13_calc_item");
  const std::string formula = "IFS(Region[East]>0,1,TRUE,0)";
  cache.mutable_calculated_items()[0].formula = formula;
  EXPECT_FALSE(ToXlsb(cache, false, "rId1").has_value());
  pivot::ParsedCacheFormulas formulas;
  Workbook::parse_pivot_cache_formulas(cache, &formulas);
  auto parts = pivot_cache_to_xlsb(cache, std::move(formulas), false, default_excel_profile().host, "rId1", nullptr,
                                   NameTable{{"_xlfn.IFS", 2U}});
  ASSERT_TRUE(parts.has_value()) << parts.error().message();
  const auto read = [&](std::string_view second) {
    std::vector<XlsbName> names(2U);
    names[0].name = "Amt";
    names[1].name = second;
    return pivot_cache_from_xlsb(SpanOf(parts.value().definition), SpanOf(parts.value().records), false,
                                 later_function_names(std::move(names)));
  };
  auto back = read("_xlfn.IFS");
  ASSERT_TRUE(back.has_value()) << back.error().message();
  ASSERT_EQ(back.value().calculated_items().size(), 1U);
  EXPECT_EQ(back.value().calculated_items()[0].formula, formula);
  EXPECT_FALSE(read("Rate").has_value());
}

// The records name an item by index; one that is not a plain word, or that reads as a position, is quoted in the text.
TEST(XlsbPivotCacheBridge, AnItemNameThatNeedsQuotesIsReadQuoted) {
  for (const auto& [item, formula] :
       {std::pair{"North East", "Region['North East']+Region[West]"}, std::pair{"2024", "Region['2024']+Region[West]"},
        std::pair{"O'Hara", "Region['O''Hara']+Region[West]"}}) {
    SCOPED_TRACE(formula);
    pivot::PivotCache cache = FirstCache("C13_calc_item");
    cache.mutable_fields()[0].shared_items[0] = Value::text(item);
    cache.mutable_calculated_items()[0].formula = formula;
    auto parts = ToXlsb(cache, false, "rId1");
    ASSERT_TRUE(parts.has_value()) << parts.error().message();
    auto back = pivot_cache_from_xlsb(SpanOf(parts.value().definition), SpanOf(parts.value().records), false);
    ASSERT_TRUE(back.has_value()) << back.error().message();
    ASSERT_EQ(back.value().calculated_items().size(), 1U);
    EXPECT_EQ(back.value().calculated_items()[0].formula, formula);
  }
}

TEST(XlsbPivotCacheBridge, RefusesANamedRangeSource) {
  pivot::PivotCache cache = FirstCache("B01_base");
  cache.mutable_worksheet_source().name = "Data";
  ExpectNotWritable(cache);
}

TEST(XlsbPivotCacheBridge, RefusesASharedDateItemWithAFractionOfASecond) {
  pivot::PivotCache cache = FirstCache("pivot_days_end");
  pivot::PivotCacheField& d = cache.mutable_fields()[0];
  d.shared_items[70] = Value::number(70.5);  // 1900-03-10T12:00:00 has a spelling.
  ASSERT_TRUE(ToXlsb(cache, false, "rId1").has_value());
  d.shared_items[70] = Value::number(70.5 + 0.5 / 86400.0);
  ExpectNotWritable(cache);
}

void AppendSharedItem(pivot::PivotCache& cache, std::size_t field_index, const Value& value) {
  pivot::PivotCacheField& field = cache.mutable_fields()[field_index];
  field.shared_items.push_back(value);
  field.shared_item_is_date.resize(field.shared_items.size(), false);
  field.shared_item_is_calculated.resize(field.shared_items.size(), false);
  field.shared_item_is_missing.resize(field.shared_items.size(), false);
}

/// The item table of field `field_index` of a written definition part.
ItemEntries WrittenItems(const pivot::PivotCache& cache, std::size_t field_index) {
  auto parts = ToXlsb(cache, false, "rId1");
  EXPECT_TRUE(parts.has_value());
  if (!parts) {
    return {};
  }
  auto doc = decode_pivot_cache_definition(SpanOf(parts.value().definition));
  EXPECT_TRUE(doc.has_value());
  if (!doc || !doc.value().fields[field_index].items) {
    return {};
  }
  return doc.value().fields[field_index].items->entries;
}

TEST(XlsbPivotCacheBridge, FourItemsInARowAreOneRun) {
  pivot::PivotCache strings = FirstCache("B01_base");
  strings.mutable_text_storage().emplace_back("South");
  AppendSharedItem(strings, 0, Value::text(strings.text_storage().back()));
  const ItemEntries four = WrittenItems(strings, 0);
  ASSERT_EQ(four.size(), 1U);
  EXPECT_TRUE(four[0].is_run);

  pivot::PivotCache numbers = FirstCache("A5_C9__sum");
  AppendSharedItem(numbers, 3, Value::number(3.0));
  const ItemEntries three = WrittenItems(numbers, 3);
  ASSERT_EQ(three.size(), 3U);
  EXPECT_FALSE(three[0].is_run);
}

// A time with no day, 1899-12-30T12:00:00 in the xlsx twin, is the date item 1900-01-00 12:00:00.
TEST(XlsbPivotCacheBridge, TimeWithoutADayIsAnItemOnTheZerothOfJanuary1900) {
  pivot::PivotCache cache = FirstCache("type_basic_rows");
  std::size_t time_index = cache.fields().size();
  for (std::size_t i = 0; i < cache.fields().size(); ++i) {
    if (cache.fields()[i].name == "Time") {
      time_index = i;
    }
  }
  ASSERT_LT(time_index, cache.fields().size());
  const pivot::PivotCacheField& time = cache.fields()[time_index];
  ASSERT_GE(time.shared_items.size(), 3U);
  EXPECT_EQ(time.shared_items[0], Value::number(0.5));
  EXPECT_EQ(time.shared_items[1], Value::number(0.25));
  EXPECT_EQ(time.shared_items[2], Value::number(0.75));

  const ItemEntries written = WrittenItems(cache, time_index);
  ASSERT_GE(written.size(), 1U);
  ASSERT_FALSE(written[0].is_run);
  const pivot_cache_definition::Date& d = written[0].item.date;
  EXPECT_EQ(d.year, 1900U);
  EXPECT_EQ(d.month, 1U);
  EXPECT_EQ(d.day, 0U);
  EXPECT_EQ(d.hour, 12U);

  pivot::PivotCacheField& edited = cache.mutable_fields()[time_index];
  edited.shared_items[0] = Value::number(0.5 + 0.5 / 86400.0);
  ExpectNotWritable(cache);
}

TEST(XlsbPivotCacheBridge, Date1904TimedRunItem) {
  const pivot::PivotCache cache = FirstCache("d1904_items");
  const pivot::PivotCacheField& date = cache.fields()[2];
  ASSERT_EQ(date.shared_items.size(), 12U);
  // 2024-02-05T03:07:11 as the xlsx reader computes it in the 1904 system.
  const double expected = (45327.0 + (3.0 * 3600.0 + 7.0 * 60.0 + 11.0) / 86400.0) - 1462.0;
  EXPECT_EQ(date.shared_items[1], Value::number(expected));
  EXPECT_TRUE(date.shared_item_is_date[1]);
}

TEST(XlsbPivotCacheBridge, RefusesRootAttributesThatWouldNotReadBack) {
  pivot::PivotCache without_uid = FirstCache("B01_base");
  auto& attrs = without_uid.mutable_passthrough_attrs();
  ASSERT_EQ(attrs.back().first, "xr:uid");
  attrs.pop_back();
  ExpectNotWritable(without_uid);

  pivot::PivotCache short_date = FirstCache("B01_base");
  for (auto& [name, value] : short_date.mutable_passthrough_attrs()) {
    if (name == "refreshedDate") {
      value = "46336.50";  // the same double, not its 17-digit spelling
    }
  }
  ExpectNotWritable(short_date);
}

// A cache built in memory carries what Excel's re-save of the xlsx writer's part holds: versions 8/8/3, a
// refreshedDate of 0, no refreshedBy, and the x14 and dataSourceClean extensions.
TEST(XlsbPivotCacheBridge, WritesACacheBuiltInMemoryWithExcelsDefaults) {
  pivot::PivotCache cache = FirstCache("B01_base");
  cache.mutable_passthrough_attrs().clear();
  cache.mutable_trailing_children_after_calculated_xml().clear();
  cache.mark_records_from_source();
  auto parts = ToXlsb(cache, false, "rId1");
  ASSERT_TRUE(parts.has_value()) << parts.error().message();
  auto doc = decode_pivot_cache_definition(SpanOf(parts.value().definition));
  ASSERT_TRUE(doc.has_value()) << doc.error().message();
  EXPECT_EQ(doc.value().created_version, 8U);
  EXPECT_EQ(doc.value().refreshed_version, 8U);
  EXPECT_EQ(doc.value().min_refreshable_version, 3U);
  EXPECT_EQ(doc.value().refreshed_date, 0.0);
  EXPECT_FALSE(doc.value().refreshed_by.has_value());
  EXPECT_EQ(doc.value().flags, pivot_cache_definition::kCacheSaveDataEnableRefresh);
  EXPECT_TRUE(doc.value().has_pcd14);
  EXPECT_EQ(doc.value().data_source_clean, std::optional<std::uint8_t>(1U));

  // Records filled by hand ask Excel to rebuild the cache on open, as the xlsx save does.
  pivot::PivotCache by_hand = FirstCache("B01_base");
  by_hand.mutable_passthrough_attrs().clear();
  by_hand.mutable_trailing_children_after_calculated_xml().clear();
  by_hand.mutable_records();
  auto hand_parts = ToXlsb(by_hand, false, "rId1");
  ASSERT_TRUE(hand_parts.has_value()) << hand_parts.error().message();
  auto hand_doc = decode_pivot_cache_definition(SpanOf(hand_parts.value().definition));
  ASSERT_TRUE(hand_doc.has_value());
  EXPECT_EQ(hand_doc.value().flags,
            pivot_cache_definition::kCacheSaveDataEnableRefresh | pivot_cache_definition::kCacheRefreshOnLoad);
}

// A cache Excel saved without refreshing names no refreshedBy; it is written and read back without one.
TEST(XlsbPivotCacheBridge, KeepsACacheWithoutRefreshedBy) {
  pivot::PivotCache cache = FirstCache("B01_base");
  auto& attrs = cache.mutable_passthrough_attrs();
  attrs.erase(std::remove_if(attrs.begin(), attrs.end(), [](const auto& a) { return a.first == "refreshedBy"; }),
              attrs.end());
  auto parts = ToXlsb(cache, false, "rId1");
  ASSERT_TRUE(parts.has_value()) << parts.error().message();
  auto doc = decode_pivot_cache_definition(SpanOf(parts.value().definition));
  ASSERT_TRUE(doc.has_value()) << doc.error().message();
  EXPECT_FALSE(doc.value().refreshed_by.has_value());
  auto back = pivot_cache_from_xlsb(SpanOf(parts.value().definition), SpanOf(parts.value().records), false);
  ASSERT_TRUE(back.has_value()) << back.error().message();
  EXPECT_EQ(back.value().passthrough_attrs(), cache.passthrough_attrs());
}

// A cache read without a refreshedDate, as the xlsx save of a cache built in memory has none before Excel saves it,
// is written with refreshedDate 0 and no refreshedBy, as Excel saves it without a refresh.
TEST(XlsbPivotCacheBridge, WritesACacheReadWithoutARefreshedDateAsZero) {
  pivot::PivotCache cache = FirstCache("B01_base");
  auto& attrs = cache.mutable_passthrough_attrs();
  attrs.erase(std::remove_if(attrs.begin(), attrs.end(),
                             [](const auto& a) { return a.first == "refreshedDate" || a.first == "refreshedBy"; }),
              attrs.end());
  auto parts = ToXlsb(cache, false, "rId1");
  ASSERT_TRUE(parts.has_value()) << parts.error().message();
  auto doc = decode_pivot_cache_definition(SpanOf(parts.value().definition));
  ASSERT_TRUE(doc.has_value()) << doc.error().message();
  EXPECT_EQ(doc.value().refreshed_date, 0.0);
  EXPECT_FALSE(doc.value().refreshed_by.has_value());
}

/// `part` with the double at `at` of every `type` record (each `size` bytes long, when `size` is non-zero) set to
/// `value`; `*patched` counts the records changed.
std::vector<std::uint8_t> WithDouble(const std::vector<std::uint8_t>& part, std::uint16_t type, std::size_t at,
                                     double value, std::size_t size, std::size_t* patched) {
  std::vector<std::uint8_t> out;
  for (const FramedRecord& rec : split_records(part)) {
    std::vector<std::uint8_t> payload(rec.payload.data, rec.payload.data + rec.payload.size);
    if (rec.type == type && payload.size() >= at + sizeof(double) && (size == 0U || payload.size() == size)) {
      std::memcpy(payload.data() + at, &value, sizeof(double));
      ++*patched;
    }
    emit_record(out, rec.type, ByteSpan{payload.data(), payload.size()});
  }
  return out;
}

// A cache number Excel never saves (NaN or an infinity) takes the path of any other unsampled cache state.
TEST(XlsbPivotCacheBridge, NonFiniteCacheNumbersAreOutsideTheModel) {
  const double kNaN = std::numeric_limits<double>::quiet_NaN();
  const double kInf = std::numeric_limits<double>::infinity();
  const auto expect_refused = [](const CacheCase& c, const std::vector<std::uint8_t>& definition,
                                 const std::vector<std::uint8_t>& records) {
    auto read = pivot_cache_from_xlsb(SpanOf(definition), SpanOf(records), c.date1904);
    ASSERT_FALSE(read.has_value());
    EXPECT_EQ(read.error().code, FormulonErrorCode::kIoXlsbUnknownRecord) << read.error().message();
  };
  const CacheCase sum = Cases(Fixture("A5_C9__sum")).front();
  FromXlsb(sum);
  for (const double bad : {kNaN, kInf}) {
    std::size_t patched = 0;
    expect_refused(sum, WithDouble(sum.definition, pivot_records::kPCDINumber, 0U, bad, 0U, &patched), sum.records);
    EXPECT_GE(patched, 1U);
    patched = 0;
    // BrtBeginPCDFAtbl: flags, count, then min and max.
    expect_refused(sum, WithDouble(sum.definition, pivot_records::kBeginPCDFAtbl, 6U, bad, 22U, &patched), sum.records);
    EXPECT_GE(patched, 1U);
    patched = 0;
    // A fixed row of four shared indexes, then the inline number.
    const std::vector<std::uint8_t> records =
        WithDouble(sum.records, pivot_records::kPCRRecord, 16U, bad, 24U, &patched);
    EXPECT_GE(patched, 1U);
    expect_refused(sum, sum.definition, records);
    auto kept = pivot_cache_keeping_unread_records(SpanOf(sum.definition), SpanOf(records), sum.date1904);
    ASSERT_TRUE(kept.has_value()) << kept.error().message();
    EXPECT_TRUE(kept.value().records_invalid());
  }
  const CacheCase days = Cases(Fixture("pivot_days_end")).front();
  FromXlsb(days);
  for (const std::size_t at : {2U, 10U, 18U}) {
    std::size_t patched = 0;
    expect_refused(days, WithDouble(days.definition, pivot_records::kBeginPCDFGRange, at, kNaN, 26U, &patched),
                   days.records);
    EXPECT_EQ(patched, 1U) << at;
  }
}

// The workbook holding such a cache loads with the cache unmodelled and saves a package it loads again.
TEST(XlsbPivotCacheBridge, ACacheWithANaNNumberLoadsUnmodelledAndResaves) {
  const std::string path = Fixture("A5_C9__sum");
  const std::vector<std::uint8_t> package = ReadFixtureFile(path);
  auto baseline = read_xlsb(SpanOf(package));
  ASSERT_TRUE(baseline.has_value()) << baseline.error().message();
  ASSERT_FALSE(baseline.value().workbook.pivot_caches().empty());
  const std::string name = "xl/pivotCache/pivotCacheDefinition1.bin";
  std::size_t patched = 0;
  const std::vector<std::uint8_t> definition = WithDouble(ZipEntry(package, name), pivot_records::kPCDINumber, 0U,
                                                          std::numeric_limits<double>::quiet_NaN(), 0U, &patched);
  ASSERT_GE(patched, 1U);
  auto loaded = read_xlsb(SpanOf(RepackWithEntries(package, {{name, definition}})));
  ASSERT_TRUE(loaded.has_value()) << loaded.error().message();
  EXPECT_EQ(loaded.value().workbook.pivot_caches().size(), baseline.value().workbook.pivot_caches().size() - 1U);
  EXPECT_GT(loaded.value().skipped_feature_count, baseline.value().skipped_feature_count);
  auto saved = write_xlsb(loaded.value().workbook);
  ASSERT_TRUE(saved.has_value()) << saved.error().message();
  auto reloaded = read_xlsb(SpanOf(saved.value()));
  ASSERT_TRUE(reloaded.has_value()) << reloaded.error().message();
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
