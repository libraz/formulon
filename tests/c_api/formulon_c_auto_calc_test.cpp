// C ABI reads recalculate a dirty workbook in Automatic mode and leave it
// pending in Manual mode, where formula entry evaluates the entered cell once;
// saves follow `calcOnSave` in Manual mode.

#include <cmath>
#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <functional>
#include <string>
#include <vector>

#include "c_api/formulon_c.h"
#include "formulon_c_evaluate_top_left.h"
#include "gtest/gtest.h"
#include "miniz.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace {

struct WorkbookGuard {
  fm_workbook_t* handle = nullptr;
  ~WorkbookGuard() { fm_workbook_destroy(handle); }
  WorkbookGuard() = default;
  WorkbookGuard(const WorkbookGuard&) = delete;
  WorkbookGuard& operator=(const WorkbookGuard&) = delete;
};

// A1 = 2, A2 = A1*10, left uncalculated, under calc mode `mode`.
void MakePending(WorkbookGuard* wb, int32_t mode) {
  ASSERT_EQ(fm_workbook_create_default(&wb->handle), 0);
  ASSERT_EQ(fm_workbook_set_calc_mode(wb->handle, mode), 0);
  ASSERT_EQ(fm_sheet_set_number(wb->handle, 0, 0, 0, 2.0), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb->handle, 0, 1, 0, "=A1*10"), 0);
}

bool HasDirty(const fm_workbook_t* wb) {
  int32_t dirty = -1;
  EXPECT_EQ(fm_workbook_has_dirty_cells(wb, &dirty), 0);
  return dirty == 1;
}

fm_value_t ValueAt(const fm_workbook_t* wb, uint32_t row, uint32_t col) {
  fm_value_t v{};
  EXPECT_EQ(fm_sheet_get_value(wb, 0, row, col, &v), 0);
  return v;
}

// One value-reading entry point, called on a workbook built by `MakePending`.
struct Reader {
  const char* name;
  std::function<fm_status_t(fm_workbook_t*)> read;
};

std::vector<Reader> Readers() {
  return {
      {"get_value",
       [](fm_workbook_t* wb) {
         fm_value_t v{};
         return fm_sheet_get_value(wb, 0, 1, 0, &v);
       }},
      {"get_cells_in_range",
       [](fm_workbook_t* wb) {
         const fm_cell_rect_t rect{0, 0, 1, 0};
         fm_cell_range_t* range = nullptr;
         const fm_status_t rc = fm_sheet_get_cells_in_range(wb, 0, &rect, 0, 0, &range);
         fm_cell_range_destroy(range);
         return rc;
       }},
      {"get_display_text",
       [](fm_workbook_t* wb) {
         const char* text = nullptr;
         int32_t status = 0;
         return fm_sheet_get_display_text(wb, 0, 1, 0, &text, &status);
       }},
      {"evaluate_formula",
       [](fm_workbook_t* wb) {
         fm_value_t v{};
         return evaluate_top_left(wb, 0, 5, 5, "=A2", &v);
       }},
      {"evaluate_formula_array",
       [](fm_workbook_t* wb) {
         fm_value_array_t* array = nullptr;
         const fm_status_t rc = fm_sheet_evaluate_formula_array(wb, 0, 5, 5, "=A2", &array);
         fm_value_array_destroy(array);
         return rc;
       }},
      {"evaluate_cf_formula",
       [](fm_workbook_t* wb) {
         fm_value_t v{};
         return fm_sheet_evaluate_cf_formula(wb, 0, 1, 0, 1, 0, "=A2=20", &v);
       }},
      {"evaluate_cf_range",
       [](fm_workbook_t* wb) {
         const fm_cell_rect_t rect{0, 0, 1, 0};
         fm_cf_results_t* results = nullptr;
         const fm_status_t rc = fm_sheet_evaluate_cf_range(wb, 0, &rect, nullptr, &results);
         fm_cf_results_destroy(results);
         return rc;
       }},
      {"get_cell_count",
       [](fm_workbook_t* wb) {
         size_t count = 0;
         return fm_sheet_get_cell_count(wb, 0, &count);
       }},
      {"get_cell_at",
       [](fm_workbook_t* wb) {
         uint32_t row = 0;
         uint32_t col = 0;
         const char* formula = nullptr;
         fm_value_t v{};
         return fm_sheet_get_cell_at(wb, 0, 0, &row, &col, &formula, &v);
       }},
      {"get_spill",
       [](fm_workbook_t* wb) {
         int32_t present = 0;
         fm_spill_info_t info = FM_STRUCT_INIT(fm_spill_info_t);
         return fm_sheet_get_spill(wb, 0, 1, 0, &present, &info);
       }},
      {"get_pagination",
       [](fm_workbook_t* wb) {
         fm_pagination_t* pagination = nullptr;
         const fm_status_t rc = fm_sheet_paginate(wb, 0, &pagination);
         fm_pagination_destroy(pagination);
         return rc;
       }},
      {"get_precedents",
       [](fm_workbook_t* wb) {
         fm_cell_nodes_t* nodes = nullptr;
         const fm_status_t rc = fm_sheet_get_precedents(wb, 0, 1, 0, 1, &nodes);
         fm_cell_nodes_destroy(nodes);
         return rc;
       }},
      {"get_dependents",
       [](fm_workbook_t* wb) {
         fm_cell_nodes_t* nodes = nullptr;
         const fm_status_t rc = fm_sheet_get_dependents(wb, 0, 0, 0, 1, &nodes);
         fm_cell_nodes_destroy(nodes);
         return rc;
       }},
      {"evaluate_auto_filter",
       [](fm_workbook_t* wb) {
         fm_auto_filter_t filter = FM_STRUCT_INIT(fm_auto_filter_t);
         filter.range = fm_cell_rect_t{0, 0, 1, 0};
         EXPECT_EQ(fm_sheet_set_auto_filter(wb, 0, &filter), 0);
         uint8_t flags[4] = {};
         size_t len = 0;
         uint32_t first_row = 0;
         return fm_sheet_evaluate_auto_filter(wb, 0, flags, sizeof(flags), &len, &first_row);
       }},
  };
}

TEST(FormulonCApiAutoCalc, AutomaticReadsComputePendingCells) {
  for (const int32_t mode :
       {static_cast<int32_t>(FM_CALC_MODE_AUTO), static_cast<int32_t>(FM_CALC_MODE_AUTO_NO_TABLE)}) {
    for (const Reader& reader : Readers()) {
      SCOPED_TRACE(std::string(reader.name) + " mode=" + std::to_string(mode));
      WorkbookGuard wb;
      MakePending(&wb, mode);
      ASSERT_TRUE(HasDirty(wb.handle));
      EXPECT_EQ(reader.read(wb.handle), 0);
      EXPECT_FALSE(HasDirty(wb.handle));
    }
  }
}

TEST(FormulonCApiAutoCalc, ManualReadsLeavePendingCells) {
  for (const Reader& reader : Readers()) {
    SCOPED_TRACE(reader.name);
    WorkbookGuard wb;
    MakePending(&wb, FM_CALC_MODE_MANUAL);
    EXPECT_EQ(reader.read(wb.handle), 0);
    EXPECT_TRUE(HasDirty(wb.handle));
  }
}

TEST(FormulonCApiAutoCalc, ReadAfterWriteSeesTheNewValue) {
  WorkbookGuard wb;
  MakePending(&wb, FM_CALC_MODE_AUTO);
  fm_value_t v = ValueAt(wb.handle, 1, 0);
  ASSERT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(v.u.number, 20.0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 3.0), 0);
  v = ValueAt(wb.handle, 1, 0);
  ASSERT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(v.u.number, 30.0);

  fm_value_t evaluated{};
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 4.0), 0);
  ASSERT_EQ(evaluate_top_left(wb.handle, 0, 5, 5, "=A2+1", &evaluated), 0);
  ASSERT_EQ(evaluated.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(evaluated.u.number, 41.0);
}

TEST(FormulonCApiAutoCalc, ManualReadsKeepTheCacheUntilRecalc) {
  WorkbookGuard wb;
  MakePending(&wb, FM_CALC_MODE_MANUAL);
  fm_value_t v = ValueAt(wb.handle, 1, 0);
  ASSERT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(v.u.number, 20.0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 3.0), 0);
  v = ValueAt(wb.handle, 1, 0);
  ASSERT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(v.u.number, 20.0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  EXPECT_EQ(ValueAt(wb.handle, 1, 0).u.number, 30.0);
}

double NumberAt(const fm_workbook_t* wb, uint32_t row, uint32_t col) {
  const fm_value_t v = ValueAt(wb, row, col);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
  return v.u.number;
}

TEST(FormulonCApiAutoCalc, ManualEntryEvaluatesTheEnteredCellOnly) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_MANUAL), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 2.0), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 1, "=A1*10"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 2, "=B1+1"), 0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 1), 20.0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 2), 21.0);

  // A value entry recalculates nothing; a formula entered now reads the held B1.
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 3.0), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 3, "=B1+1"), 0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 1), 20.0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 2), 21.0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 3), 21.0);

  // Re-entering the same text evaluates the cell again; its dependents keep their values.
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 1, "=A1*10"), 0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 1), 30.0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 2), 21.0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 3), 21.0);
  EXPECT_TRUE(HasDirty(wb.handle));

  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 1), 30.0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 2), 31.0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 3), 31.0);
}

TEST(FormulonCApiAutoCalc, ManualEntryHoldsAVolatileUntilRecalc) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_MANUAL), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=RAND()"), 0);
  const double entered = NumberAt(wb.handle, 0, 0);
  EXPECT_GE(entered, 0.0);
  EXPECT_LT(entered, 1.0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 1, 5.0), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 2, "=B1+1"), 0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 0), entered);
  EXPECT_EQ(NumberAt(wb.handle, 0, 2), 6.0);
}

// A reader of a volatile entered under manual calculation evaluates at entry and stays dirty for the next recalc.
// After that only a marked reader follows the volatile: =B4 does, =INDEX(B1:B4,{4}) holds.
TEST(FormulonCApiAutoCalc, ManualEntryOfAVolatileReaderFollowsItsMark) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_MANUAL), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 1, 1.0), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 1, 1, 2.0), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 2, 1, 3.0), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 3, 1, "=RAND()"), 0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 12, "=B4"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 2, 12, "=INDEX(B1:B4,{4})"), 0);
  const double held = NumberAt(wb.handle, 3, 1);
  EXPECT_EQ(NumberAt(wb.handle, 0, 12), held);
  EXPECT_EQ(NumberAt(wb.handle, 2, 12), held);

  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  const double first = NumberAt(wb.handle, 3, 1);
  ASSERT_NE(first, held);
  EXPECT_EQ(NumberAt(wb.handle, 0, 12), first);
  EXPECT_EQ(NumberAt(wb.handle, 2, 12), first);

  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  const double second = NumberAt(wb.handle, 3, 1);
  ASSERT_NE(second, first);
  EXPECT_EQ(NumberAt(wb.handle, 0, 12), second);
  EXPECT_EQ(NumberAt(wb.handle, 2, 12), first);
}

TEST(FormulonCApiAutoCalc, ManualEntrySpillsAtEntry) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_MANUAL), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=SEQUENCE(3)"), 0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 0), 1.0);
  EXPECT_EQ(NumberAt(wb.handle, 1, 0), 2.0);
  EXPECT_EQ(NumberAt(wb.handle, 2, 0), 3.0);
}

TEST(FormulonCApiAutoCalc, ManualEntryEvaluatesACycleMemberOnce) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_MANUAL), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 2, "=B1*1000"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 1, "=A1"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=A1/2+1"), 0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 2), 0.0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 1), 0.0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 0), 1.0);
}

TEST(FormulonCApiAutoCalc, ManualArrayFormulaEntryFillsItsBlock) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_workbook_set_calc_mode(wb.handle, FM_CALC_MODE_MANUAL), 0);
  ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 4.0), 0);
  const fm_cell_rect_t block{0, 1, 1, 1};
  ASSERT_EQ(fm_sheet_set_array_formula(wb.handle, 0, &block, "=A1*{1;2}"), 0);
  EXPECT_EQ(NumberAt(wb.handle, 0, 1), 4.0);
  EXPECT_EQ(NumberAt(wb.handle, 1, 1), 8.0);
}

TEST(FormulonCApiAutoCalc, SaveFollowsCalcOnSaveInManualMode) {
  struct Case {
    int32_t mode;
    int32_t calc_on_save;
    bool computed;
  };
  const Case cases[] = {
      {FM_CALC_MODE_AUTO, 1, true},
      {FM_CALC_MODE_AUTO, 0, true},
      {FM_CALC_MODE_MANUAL, 1, true},
      {FM_CALC_MODE_MANUAL, 0, false},
  };
  for (const Case& c : cases) {
    SCOPED_TRACE("mode=" + std::to_string(c.mode) + " calc_on_save=" + std::to_string(c.calc_on_save));
    WorkbookGuard wb;
    MakePending(&wb, c.mode);
    // Manual entry evaluated A2 to 20; this value leaves it pending at 30.
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, 0, 0, 3.0), 0);
    ASSERT_EQ(fm_workbook_set_calc_on_save(wb.handle, c.calc_on_save), 0);
    uint8_t* bytes = nullptr;
    size_t len = 0;
    ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &bytes, &len), 0);
    EXPECT_EQ(HasDirty(wb.handle), !c.computed);

    // The file carries the value the save computed, or the held one.
    WorkbookGuard loaded;
    ASSERT_EQ(fm_workbook_load(bytes, len, nullptr, &loaded.handle), 0);
    fm_buffer_destroy(bytes);
    ASSERT_EQ(fm_workbook_set_calc_mode(loaded.handle, FM_CALC_MODE_MANUAL), 0);
    const fm_value_t v = ValueAt(loaded.handle, 1, 0);
    ASSERT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
    EXPECT_EQ(v.u.number, c.computed ? 30.0 : 20.0);
  }
}

TEST(FormulonCApiAutoCalc, SaveVariantsComputePendingCells) {
  for (const int32_t which : {0, 1}) {
    SCOPED_TRACE(which == 0 ? "save_as" : "save_with_diagnostics");
    WorkbookGuard wb;
    MakePending(&wb, FM_CALC_MODE_AUTO);
    uint8_t* bytes = nullptr;
    size_t len = 0;
    if (which == 0) {
      ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSB, &bytes, &len), 0);
    } else {
      fm_save_diagnostics_info_t diagnostics = FM_STRUCT_INIT(fm_save_diagnostics_info_t);
      ASSERT_EQ(fm_workbook_save_with_diagnostics(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &bytes, &len, &diagnostics), 0);
      EXPECT_EQ(diagnostics.struct_size, sizeof(fm_save_diagnostics_info_t));
    }
    fm_buffer_destroy(bytes);
    EXPECT_FALSE(HasDirty(wb.handle));
  }
}

TEST(FormulonCApiAutoCalc, LoadedWorkbookKeepsItsCacheInManualMode) {
  WorkbookGuard source;
  MakePending(&source, FM_CALC_MODE_AUTO);
  uint8_t* bytes = nullptr;
  size_t len = 0;
  ASSERT_EQ(fm_workbook_save(source.handle, FM_WORKBOOK_FORMAT_XLSX, &bytes, &len), 0);

  WorkbookGuard automatic;
  ASSERT_EQ(fm_workbook_load(bytes, len, nullptr, &automatic.handle), 0);
  ASSERT_EQ(fm_sheet_set_number(automatic.handle, 0, 0, 0, 5.0), 0);
  EXPECT_EQ(ValueAt(automatic.handle, 1, 0).u.number, 50.0);

  // Manual right after load reads the file's cached values, edits or not.
  WorkbookGuard manual;
  ASSERT_EQ(fm_workbook_load(bytes, len, nullptr, &manual.handle), 0);
  fm_buffer_destroy(bytes);
  ASSERT_EQ(fm_workbook_set_calc_mode(manual.handle, FM_CALC_MODE_MANUAL), 0);
  ASSERT_EQ(fm_sheet_set_number(manual.handle, 0, 0, 0, 5.0), 0);
  const fm_value_t v = ValueAt(manual.handle, 1, 0);
  ASSERT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_EQ(v.u.number, 20.0);
}

std::vector<std::uint8_t> FixtureBytes(const char* relative) {
  std::vector<std::uint8_t> out;
  const std::string path = std::string(FORMULON_FIXTURES_DIR) + "/" + relative;
  FILE* f = std::fopen(path.c_str(), "rb");
  if (f == nullptr) {
    ADD_FAILURE() << "could not open fixture: " << path;
    return out;
  }
  std::fseek(f, 0, SEEK_END);
  const long size = std::ftell(f);
  std::fseek(f, 0, SEEK_SET);
  out.resize(size > 0 ? static_cast<std::size_t>(size) : 0U);
  if (std::fread(out.data(), 1, out.size(), f) != out.size()) {
    ADD_FAILURE() << "short read on fixture: " << path;
    out.clear();
  }
  std::fclose(f);
  return out;
}

std::string ZipEntry(const std::uint8_t* data, std::size_t len, const char* name) {
  mz_zip_archive zip{};
  if (mz_zip_reader_init_mem(&zip, data, len, 0) == MZ_FALSE) {
    ADD_FAILURE() << "not a zip package";
    return {};
  }
  std::size_t size = 0;
  void* entry = mz_zip_reader_extract_file_to_heap(&zip, name, &size, 0);
  std::string out = entry != nullptr ? std::string(static_cast<const char*>(entry), size) : std::string();
  mz_free(entry);
  mz_zip_reader_end(&zip);
  return out;
}

// The payload of the first BrtCalcProp (157) record of an xlsb workbook part.
std::string XlsbCalcProp(const std::string& part) {
  std::size_t at = 0;
  const auto varint = [&](int max_bytes) {
    std::uint32_t value = 0;
    for (int i = 0; i < max_bytes && at < part.size(); ++i) {
      const auto byte = static_cast<std::uint8_t>(part[at++]);
      value |= static_cast<std::uint32_t>(byte & 0x7FU) << (7 * i);
      if ((byte & 0x80U) == 0U) {
        break;
      }
    }
    return value;
  };
  while (at < part.size()) {
    const std::uint32_t type = varint(2);
    const std::uint32_t size = varint(4);
    if (type == 157U) {
      return part.substr(at, size);
    }
    at += size;
  }
  return {};
}

// A book whose calcId is the current engine's, with a fileVersion and the full calcFeatures list and no
// fullCalcOnLoad, so its cached values are trusted on open. A1 = 4, A2 = 3; B1 =A1*2 and C1 =B1+1 carry no cached
// value, nor does the array {=A1:A2*10} in D1:D2; F1 =A1+100 caches 999. A save computes the uncached formulas
// first and keeps F1's trusted cache, in both formats, and the calc properties stay as loaded.
TEST(FormulonCApiAutoCalc, TrustedCacheBookSavesItsUncachedFormulasComputed) {
  const std::vector<std::uint8_t> source = FixtureBytes("trusted_cache/uncached_formulas.xlsx");
  for (const int32_t format : {FM_WORKBOOK_FORMAT_XLSX, FM_WORKBOOK_FORMAT_XLSB}) {
    SCOPED_TRACE(format == FM_WORKBOOK_FORMAT_XLSX ? "xlsx" : "xlsb");
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_load(source.data(), source.size(), nullptr, &wb.handle), 0);
    uint8_t* bytes = nullptr;
    size_t len = 0;
    ASSERT_EQ(fm_workbook_save(wb.handle, format, &bytes, &len), 0);
    if (format == FM_WORKBOOK_FORMAT_XLSX) {
      const std::string book = ZipEntry(bytes, len, "xl/workbook.xml");
      EXPECT_NE(book.find("<calcPr calcId=\"191029\"/>"), std::string::npos) << book;
      EXPECT_EQ(book.find("fullCalcOnLoad"), std::string::npos) << book;
    } else {
      const std::string props = XlsbCalcProp(ZipEntry(bytes, len, "xl/workbook.bin"));
      ASSERT_GE(props.size(), 26U);
      EXPECT_EQ(props.substr(0U, 4U), std::string("\x35\xEA\x02\x00", 4));  // recalcID 191029
      EXPECT_EQ(static_cast<std::uint8_t>(props[24]) & 0x01U, 0U);          // fFullCalcOnLoad
    }
    WorkbookGuard loaded;
    ASSERT_EQ(fm_workbook_load(bytes, len, nullptr, &loaded.handle), 0);
    fm_buffer_destroy(bytes);
    ASSERT_EQ(fm_workbook_set_calc_mode(loaded.handle, FM_CALC_MODE_MANUAL), 0);
    const struct {
      uint32_t row;
      uint32_t col;
      double value;
    } expected[] = {{0U, 1U, 8.0}, {0U, 2U, 9.0}, {0U, 3U, 40.0}, {1U, 3U, 30.0}, {0U, 5U, 999.0}};
    for (const auto& e : expected) {
      const fm_value_t v = ValueAt(loaded.handle, e.row, e.col);
      ASSERT_EQ(v.kind, FM_VALUE_KIND_NUMBER) << e.row << "," << e.col;
      EXPECT_EQ(v.u.number, e.value) << e.row << "," << e.col;
    }
  }
}

// Statuses of the reads issued from inside an iterative progress callback.
struct ReentryProbe {
  fm_workbook_t* wb = nullptr;
  bool called = false;
  fm_status_t value_status = 0;
  fm_status_t evaluate_status = 0;
};

TEST(FormulonCApiAutoCalc, ReadFromAProgressCallbackIsReentrant) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 0, "=B1+1"), 0);
  ASSERT_EQ(fm_sheet_set_formula(wb.handle, 0, 0, 1, "=A1/2"), 0);
  fm_iterative_settings_patch_t patch = FM_STRUCT_INIT(fm_iterative_settings_patch_t);
  patch.enabled_op = FM_PATCH_OP_SET;
  patch.enabled = 1;
  patch.max_iterations_op = FM_PATCH_OP_SET;
  patch.max_iterations = 2;
  patch.max_change_op = FM_PATCH_OP_SET;
  patch.max_change = 0.001;
  ASSERT_EQ(fm_workbook_update_iterative(wb.handle, &patch), 0);

  ReentryProbe probe;
  probe.wb = wb.handle;
  ASSERT_EQ(fm_workbook_set_iterative_progress(
                wb.handle,
                [](uint32_t, double, uint32_t, void* data) -> int32_t {
                  auto& p = *static_cast<ReentryProbe*>(data);
                  if (!p.called) {
                    p.called = true;
                    fm_value_t v{};
                    p.value_status = fm_sheet_get_value(p.wb, 0, 0, 0, &v);
                    p.evaluate_status = evaluate_top_left(p.wb, 0, 3, 3, "=A1", &v);
                  }
                  return 1;
                },
                &probe),
            0);
  ASSERT_EQ(fm_workbook_recalc(wb.handle), 0);
  ASSERT_EQ(fm_workbook_set_iterative_progress(wb.handle, nullptr, nullptr), 0);
  ASSERT_TRUE(probe.called);
  EXPECT_EQ(probe.value_status, FM_STATUS_GRAPH_RECALC_REENTRANT);
  EXPECT_EQ(probe.evaluate_status, FM_STATUS_GRAPH_RECALC_REENTRANT);
}

}  // namespace
