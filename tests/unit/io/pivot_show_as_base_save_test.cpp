//
// What a save writes for a data field whose "show values as" mode reads a base
// field or item the model leaves unset: the base its evaluation falls back to,
// so the reloaded report evaluates as the saved one did. With no base to fall
// back to, .xlsx leaves the attributes out and .xlsb, whose records always
// state a base, does not write the table.

#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <map>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "eval/eval_profile_scope.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "miniz.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_evaluator.h"
#include "pivot/pivot_locale.h"
#include "pivot/pivot_result.h"
#include "pivot/pivot_table.h"
#include "pivot/pivot_types.h"
#include "sheet.h"
#include "value.h"
#include "workbook.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace {

using pivot::ShowValuesAs;

std::vector<std::uint8_t> ReadFileBytes(const std::string& path) {
  std::vector<std::uint8_t> out;
  FILE* file = std::fopen(path.c_str(), "rb");
  if (file == nullptr) {
    ADD_FAILURE() << "could not open fixture: " << path;
    return out;
  }
  std::fseek(file, 0, SEEK_END);
  const long size = std::ftell(file);
  std::fseek(file, 0, SEEK_SET);
  if (size > 0) {
    out.resize(static_cast<std::size_t>(size));
    if (std::fread(out.data(), 1, out.size(), file) != out.size()) {
      out.clear();
    }
  }
  std::fclose(file);
  return out;
}

enum class Format { kXlsx, kXlsb };

const char* Extension(Format format) {
  return format == Format::kXlsx ? ".xlsx" : ".xlsb";
}

std::optional<Workbook> Read(const std::vector<std::uint8_t>& bytes, Format format) {
  const io::ByteSpan span{bytes.data(), bytes.size()};
  if (format == Format::kXlsx) {
    auto read_or = io::read_ooxml(span);
    EXPECT_TRUE(static_cast<bool>(read_or)) << (read_or ? "" : read_or.error().message);
    if (!read_or) {
      return std::nullopt;
    }
    return std::move(read_or.value().workbook);
  }
  auto read_or = io::xlsb::read_xlsb(span);
  EXPECT_TRUE(static_cast<bool>(read_or)) << (read_or ? "" : read_or.error().message);
  if (!read_or) {
    return std::nullopt;
  }
  return std::move(read_or.value().workbook);
}

/// The Excel-saved twin `<stem>.xlsx` or `<stem>.xlsb`.
std::optional<Workbook> LoadTwin(std::string_view stem, Format format) {
  const std::string path =
      std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsb_pivot_twins/" + std::string(stem) + Extension(format);
  return Read(ReadFileBytes(path), format);
}

/// Every entry of a saved package by part name.
std::map<std::string, std::string> Entries(const std::vector<std::uint8_t>& archive) {
  std::map<std::string, std::string> out;
  mz_zip_archive reader{};
  if (mz_zip_reader_init_mem(&reader, archive.data(), archive.size(), 0) == MZ_FALSE) {
    ADD_FAILURE() << "mz_zip_reader_init_mem failed";
    return out;
  }
  for (mz_uint i = 0; i < mz_zip_reader_get_num_files(&reader); ++i) {
    char name[512] = {};
    if (mz_zip_reader_get_filename(&reader, i, name, sizeof(name)) == 0) {
      continue;
    }
    std::size_t size = 0;
    void* body = mz_zip_reader_extract_to_heap(&reader, i, &size, 0);
    if (body != nullptr) {
      out[name].assign(static_cast<const char*>(body), size);
      mz_free(body);
    }
  }
  mz_zip_reader_end(&reader);
  return out;
}

/// A save in `format` and how many modelled features it left out.
struct Saved {
  std::vector<std::uint8_t> bytes;
  std::size_t deferred = 0;
};

std::optional<Saved> Save(const Workbook& wb, Format format) {
  if (format == Format::kXlsx) {
    auto bytes_or = io::write_ooxml(wb);
    EXPECT_TRUE(static_cast<bool>(bytes_or)) << (bytes_or ? "" : bytes_or.error().message);
    if (!bytes_or) {
      return std::nullopt;
    }
    return Saved{std::move(bytes_or.value()), 0U};
  }
  auto saved_or = io::xlsb::write_xlsb_with_result(wb);
  EXPECT_TRUE(static_cast<bool>(saved_or)) << (saved_or ? "" : saved_or.error().message);
  if (!saved_or) {
    return std::nullopt;
  }
  return Saved{std::move(saved_or.value().bytes), saved_or.value().diagnostics.deferred_feature_count};
}

bool HasPivotTablePart(const Saved& saved) {
  for (const auto& [name, body] : Entries(saved.bytes)) {
    if (name.rfind("xl/pivotTables/pivotTable", 0) == 0) {
      return true;
    }
  }
  return false;
}

pivot::PivotTable* FirstPivot(Workbook& wb) {
  for (std::size_t s = 0; s < wb.sheet_count(); ++s) {
    if (!wb.sheet(s).pivot_tables().empty()) {
      return wb.sheet(s).mutable_pivot_tables().front().get();
    }
  }
  return nullptr;
}

/// The first pivot's leaf values and grand totals, evaluated under the book's profile.
struct Report {
  std::vector<std::vector<std::vector<Value>>> values;
  std::vector<Value> grand_totals;
};

std::optional<Report> Evaluate(Workbook& wb) {
  const pivot::PivotTable* table = FirstPivot(wb);
  if (table == nullptr) {
    ADD_FAILURE() << "no pivot table";
    return std::nullopt;
  }
  const pivot::PivotCache* cache = wb.find_pivot_cache(table->pivot_cache_id());
  if (cache == nullptr) {
    ADD_FAILURE() << "no pivot cache";
    return std::nullopt;
  }
  const eval::ScopedEvalProfile scope(wb.excel_profile());
  auto result_or =
      pivot::evaluate(*table, *cache, pivot::pivot_layout_options_for(wb.excel_profile(), wb.text_index_unit()),
                      pivot::PivotFilterEnv{wb.pinned_now(), wb.date1904(), &wb.styles()});
  EXPECT_TRUE(static_cast<bool>(result_or)) << (result_or ? "" : result_or.error().message);
  if (!result_or) {
    return std::nullopt;
  }
  return Report{std::move(result_or.value().values), std::move(result_or.value().grand_totals)};
}

/// Data field 0 of every leaf, row by row: numbers, `_` for blank, `?` otherwise.
std::string Render(const Report& report) {
  std::string out;
  for (const auto& row : report.values) {
    out.append("[");
    for (const auto& cell : row) {
      if (cell.empty() || cell[0].is_blank()) {
        out.append("_ ");
        continue;
      }
      out.append(cell[0].is_number() ? std::to_string(cell[0].as_number()) : "?");
      out.append(" ");
    }
    out.append("]");
  }
  return out;
}

/// Sets data field 0 of the first pivot to `mode` with its base field and item unset.
pivot::PivotTable* SetUnsetBase(Workbook& wb, ShowValuesAs mode) {
  pivot::PivotTable* table = FirstPivot(wb);
  if (table == nullptr || table->data_fields().empty()) {
    ADD_FAILURE() << "no data field";
    return nullptr;
  }
  pivot::PivotDataField& df = table->mutable_data_fields()[0];
  df.show_as = mode;
  df.show_as_base_field.reset();
  df.show_as_base_item.reset();
  return table;
}

/// Saves `wb` in `format`, reloads it, and checks that data field 0 states `field` and `item` and that the
/// reloaded report evaluates as `wb`'s does.
void ExpectBaseSavedAs(Workbook& wb, Format format, std::uint32_t field, std::uint32_t item) {
  const std::optional<Report> before = Evaluate(wb);
  ASSERT_TRUE(before.has_value());
  const std::optional<Saved> saved = Save(wb, format);
  ASSERT_TRUE(saved.has_value());
  std::optional<Workbook> reloaded = Read(saved->bytes, format);
  ASSERT_TRUE(reloaded.has_value());
  const pivot::PivotTable* table = FirstPivot(*reloaded);
  ASSERT_NE(table, nullptr);
  ASSERT_FALSE(table->data_fields().empty());
  const pivot::PivotDataField& df = table->data_fields()[0];
  EXPECT_EQ(df.show_as_base_field, std::optional<std::uint32_t>(field));
  EXPECT_EQ(df.show_as_base_item, std::optional<std::uint32_t>(item));
  const std::optional<Report> after = Evaluate(*reloaded);
  ASSERT_TRUE(after.has_value());
  EXPECT_EQ(after->values, before->values);
  EXPECT_EQ(after->grand_totals, before->grand_totals);
}

constexpr Format kFormats[] = {Format::kXlsx, Format::kXlsb};

// One row field (0) and one column field (1) beside the values.
constexpr std::string_view kRowAndColumn = "D02_showas_running_total";
// One row field (0), several items, values on the columns.
constexpr std::string_view kLoneRowField = "B01_base";
// Values alone: no field on either axis.
constexpr std::string_view kValuesOnly = "A9_ja_d13_values_only";

TEST(PivotShowAsBaseSave, RunningTotalDownAColumnSavesTheRowField) {
  for (Format format : kFormats) {
    SCOPED_TRACE(Extension(format));
    std::optional<Workbook> wb = LoadTwin(kRowAndColumn, format);
    ASSERT_TRUE(wb.has_value());
    ASSERT_NE(SetUnsetBase(*wb, ShowValuesAs::RunningTotalInCol), nullptr);
    ExpectBaseSavedAs(*wb, format, 0U, 0U);
  }
}

TEST(PivotShowAsBaseSave, RunningTotalAlongARowSavesTheColumnField) {
  for (Format format : kFormats) {
    SCOPED_TRACE(Extension(format));
    std::optional<Workbook> wb = LoadTwin(kRowAndColumn, format);
    ASSERT_TRUE(wb.has_value());
    ASSERT_NE(SetUnsetBase(*wb, ShowValuesAs::RunningTotalInRow), nullptr);
    ExpectBaseSavedAs(*wb, format, 1U, 0U);
  }
}

// The modes that read a base item save an unset one as "(previous)"; the others save `0`, as Excel does.
struct ItemCase {
  ShowValuesAs mode;
  std::uint32_t item;
};

constexpr ItemCase kItemCases[] = {
    {ShowValuesAs::DifferenceFrom, pivot::kShowAsBasePrev},
    {ShowValuesAs::PercentDifferenceFrom, pivot::kShowAsBasePrev},
    {ShowValuesAs::PercentOf, pivot::kShowAsBasePrev},
    {ShowValuesAs::PercentOfRunningTotal, 0U},
    {ShowValuesAs::RankAscending, 0U},
    {ShowValuesAs::RankDescending, 0U},
    {ShowValuesAs::PercentOfParent, 0U},
};

TEST(PivotShowAsBaseSave, BaseModesOnALoneAxisSaveItsField) {
  for (const ItemCase& c : kItemCases) {
    for (Format format : kFormats) {
      SCOPED_TRACE(Extension(format));
      SCOPED_TRACE(static_cast<int>(c.mode));
      std::optional<Workbook> wb = LoadTwin(kLoneRowField, format);
      ASSERT_TRUE(wb.has_value());
      ASSERT_NE(SetUnsetBase(*wb, c.mode), nullptr);
      ExpectBaseSavedAs(*wb, format, 0U, c.item);
    }
  }
}

// A set base field with the item unset: the item follows the same per-mode rule.
TEST(PivotShowAsBaseSave, SetFieldWithUnsetItemSavesTheModesItem) {
  for (const ItemCase& c : kItemCases) {
    for (Format format : kFormats) {
      SCOPED_TRACE(Extension(format));
      SCOPED_TRACE(static_cast<int>(c.mode));
      std::optional<Workbook> wb = LoadTwin(kLoneRowField, format);
      ASSERT_TRUE(wb.has_value());
      pivot::PivotTable* table = SetUnsetBase(*wb, c.mode);
      ASSERT_NE(table, nullptr);
      table->mutable_data_fields()[0].show_as_base_field = 0U;
      ExpectBaseSavedAs(*wb, format, 0U, c.item);
    }
  }
}

/// Saves `wb`, whose first pivot's data field 0 reads a base it cannot resolve. .xlsb refuses the table, which
/// the same table in Normal mode does not; .xlsx leaves the base out and reads it back unset into `reloaded`.
void SaveUnresolvedBase(Workbook& wb, Format format, std::optional<Workbook>& reloaded) {
  pivot::PivotTable* table = FirstPivot(wb);
  ASSERT_NE(table, nullptr);
  const ShowValuesAs mode = table->data_fields()[0].show_as;
  const std::optional<Saved> saved = Save(wb, format);
  ASSERT_TRUE(saved.has_value());
  if (format == Format::kXlsb) {
    EXPECT_GE(saved->deferred, 1U);
    EXPECT_FALSE(HasPivotTablePart(*saved));
    table->mutable_data_fields()[0].show_as = ShowValuesAs::Normal;
    const std::optional<Saved> normal = Save(wb, format);
    ASSERT_TRUE(normal.has_value());
    EXPECT_TRUE(HasPivotTablePart(*normal));
    return;
  }
  const std::map<std::string, std::string> entries = Entries(saved->bytes);
  const auto part = entries.find("xl/pivotTables/pivotTable1.xml");
  ASSERT_NE(part, entries.end());
  const std::size_t first = part->second.find("<dataField ");
  ASSERT_NE(first, std::string::npos);
  const std::string head = part->second.substr(first, part->second.find('>', first) - first);
  EXPECT_EQ(head.find("baseField"), std::string::npos) << head;
  EXPECT_EQ(head.find("baseItem"), std::string::npos) << head;
  reloaded = Read(saved->bytes, format);
  ASSERT_TRUE(reloaded.has_value());
  const pivot::PivotTable* back = FirstPivot(*reloaded);
  ASSERT_NE(back, nullptr);
  // OOXML has one running-total mode; its direction comes from the base field.
  const ShowValuesAs read_mode = mode == ShowValuesAs::RunningTotalInCol ? ShowValuesAs::RunningTotalInRow : mode;
  EXPECT_EQ(back->data_fields()[0].show_as, read_mode);
  EXPECT_FALSE(back->data_fields()[0].show_as_base_field.has_value());
  EXPECT_FALSE(back->data_fields()[0].show_as_base_item.has_value());
}

/// `SaveUnresolvedBase`, and the .xlsx reload evaluates as `wb` did.
void ExpectUnresolvedBase(Workbook& wb, Format format) {
  const std::optional<Report> before = Evaluate(wb);
  ASSERT_TRUE(before.has_value());
  std::optional<Workbook> reloaded;
  SaveUnresolvedBase(wb, format, reloaded);
  if (format == Format::kXlsb) {
    return;
  }
  ASSERT_TRUE(reloaded.has_value());
  const std::optional<Report> after = Evaluate(*reloaded);
  ASSERT_TRUE(after.has_value());
  EXPECT_EQ(after->values, before->values) << "before " << Render(*before) << "\nafter  " << Render(*after);
  EXPECT_EQ(after->grand_totals, before->grand_totals);
}

// A lone axis showing one leaf gives the mode no base: as with no field at all.
TEST(PivotShowAsBaseSave, LoneAxisWithOneLeafIsUnresolvable) {
  for (Format format : kFormats) {
    SCOPED_TRACE(Extension(format));
    std::optional<Workbook> wb = LoadTwin(kLoneRowField, format);
    ASSERT_TRUE(wb.has_value());
    pivot::PivotTable* table = SetUnsetBase(*wb, ShowValuesAs::DifferenceFrom);
    ASSERT_NE(table, nullptr);
    std::size_t shown = 0;
    for (pivot::PivotItem& item : table->mutable_fields()[0].items) {
      if (item.has_cache_index) {
        item.visible = shown == 0;
        ++shown;
      }
    }
    ASSERT_GT(shown, 1U);
    table->mark_layout_dirty();
    const std::optional<Report> report = Evaluate(*wb);
    ASSERT_TRUE(report.has_value());
    ASSERT_EQ(report->values.size(), 1U);
    ExpectUnresolvedBase(*wb, format);
  }
}

TEST(PivotShowAsBaseSave, NoFieldOnAnyAxisOmitsTheBaseInXlsxAndRefusesXlsb) {
  for (ShowValuesAs mode :
       {ShowValuesAs::PercentDifferenceFrom, ShowValuesAs::RunningTotalInCol, ShowValuesAs::RunningTotalInRow}) {
    for (Format format : kFormats) {
      SCOPED_TRACE(Extension(format));
      SCOPED_TRACE(static_cast<int>(mode));
      std::optional<Workbook> wb = LoadTwin(kValuesOnly, format);
      ASSERT_TRUE(wb.has_value());
      ASSERT_NE(SetUnsetBase(*wb, mode), nullptr);
      ExpectUnresolvedBase(*wb, format);
    }
  }
}

// Known roundtrip difference: a running total down an empty row axis beside a column field. The file carries
// the direction only through the base field's axis, so the .xlsx reload reads a running total along the
// column field. The model draws blanks before the save; which of the two is right is unmeasured.
TEST(PivotShowAsBaseSave, RunningTotalOnAnEmptyAxisBesideAFieldReloadsAlongTheOtherAxis) {
  for (Format format : kFormats) {
    SCOPED_TRACE(Extension(format));
    std::optional<Workbook> wb = LoadTwin(kRowAndColumn, format);
    ASSERT_TRUE(wb.has_value());
    pivot::PivotTable* table = SetUnsetBase(*wb, ShowValuesAs::Normal);
    ASSERT_NE(table, nullptr);
    table->set_field_axis(0U, pivot::PivotAxis::None);
    table->mutable_row_field_order().clear();
    table->mark_layout_dirty();
    const std::optional<Report> sums = Evaluate(*wb);
    ASSERT_TRUE(sums.has_value());
    table->mutable_data_fields()[0].show_as = ShowValuesAs::RunningTotalInCol;
    const std::optional<Report> before = Evaluate(*wb);
    ASSERT_TRUE(before.has_value());
    ASSERT_EQ(before->values.size(), 1U);
    ASSERT_GT(before->values[0].size(), 1U);
    for (const auto& cell : before->values[0]) {
      EXPECT_TRUE(cell[0].is_blank()) << Render(*before);
    }
    std::optional<Workbook> reloaded;
    SaveUnresolvedBase(*wb, format, reloaded);
    if (format == Format::kXlsb) {
      continue;
    }
    ASSERT_TRUE(reloaded.has_value());
    const std::optional<Report> after = Evaluate(*reloaded);
    ASSERT_TRUE(after.has_value());
    ASSERT_EQ(after->values.size(), 1U);
    ASSERT_EQ(after->values[0].size(), sums->values[0].size());
    double running = 0.0;
    for (std::size_t c = 0; c < sums->values[0].size(); ++c) {
      ASSERT_TRUE(sums->values[0][c][0].is_number()) << Render(*sums);
      running += sums->values[0][c][0].as_number();
      ASSERT_TRUE(after->values[0][c][0].is_number()) << Render(*after);
      EXPECT_EQ(after->values[0][c][0].as_number(), running) << Render(*after);
    }
  }
}

// A mode that reads no base keeps Excel's `0` / `0` for unset values.
TEST(PivotShowAsBaseSave, NormalModeWritesZeroForAnUnsetBase) {
  std::optional<Workbook> wb = LoadTwin(kLoneRowField, Format::kXlsx);
  ASSERT_TRUE(wb.has_value());
  ASSERT_NE(SetUnsetBase(*wb, ShowValuesAs::Normal), nullptr);
  const std::optional<Saved> saved = Save(*wb, Format::kXlsx);
  ASSERT_TRUE(saved.has_value());
  const std::map<std::string, std::string> entries = Entries(saved->bytes);
  const auto part = entries.find("xl/pivotTables/pivotTable1.xml");
  ASSERT_NE(part, entries.end());
  const std::size_t first = part->second.find("<dataField ");
  ASSERT_NE(first, std::string::npos);
  const std::string head = part->second.substr(first, part->second.find('>', first) - first);
  EXPECT_NE(head.find(" baseField=\"0\" baseItem=\"0\""), std::string::npos) << head;
}

}  // namespace
}  // namespace formulon
