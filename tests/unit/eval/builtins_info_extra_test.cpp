//
// Tests for the INFO(type_text) environment-string function. Formulon
// returns host-agnostic, build-time-stable strings except for "directory"
// (see `eval_info_lazy` in `src/eval/info_lazy.h`), so there is no oracle
// corpus for INFO - these unit tests are the only contract.

#include <string>
#include <string_view>
#include <utility>

#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "eval/tree_walker.h"
#include "eval/tree_walker_lazy_table.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/zip_reader.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "util/test_eval_helpers.h"
#include "utils/arena.h"
#include "value.h"
#include "version.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

using formulon::test::EvalSource;

TEST(BuiltinsInfoRegistry, InfoIsLazy) {
  EXPECT_NE(find_lazy_entry("INFO"), nullptr);
}

TEST(BuiltinsInfoExtra, Directory) {
  const Value v = EvalSource("=INFO(\"directory\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "/");
}

TEST(BuiltinsInfoExtra, NumFileIsOne) {
  const Value v = EvalSource("=INFO(\"numfile\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(BuiltinsInfoExtra, OsVersion) {
  const Value v = EvalSource("=INFO(\"osversion\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "Formulon");
}

TEST(BuiltinsInfoExtra, Recalc) {
  const Value v = EvalSource("=INFO(\"recalc\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "Automatic");
}

TEST(BuiltinsInfoExtra, RecalcFollowsTheCalcModeOfTheBook) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=INFO(\"recalc\")")));
  const struct {
    CalcMode mode;
    std::string_view text;
  } cases[] = {{CalcMode::kManual, "Manual"}, {CalcMode::kAutoNoTable, "Automatic"}, {CalcMode::kAuto, "Automatic"}};
  for (const auto& c : cases) {
    wb.set_calc_mode(c.mode);
    ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
    const Value v = wb.sheet(0).cell_at(0, 0)->cached_value;
    ASSERT_TRUE(v.is_text());
    EXPECT_EQ(v.as_text(), c.text);
  }
}

TEST(BuiltinsInfoExtra, Release) {
  const Value v = EvalSource("=INFO(\"release\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "Formulon " FORMULON_VERSION_STRING);
}

TEST(BuiltinsInfoExtra, SystemIsPcdos) {
  // Formulon always returns "pcdos"; Mac Excel ja-JP would return "mac".
  // See `eval_info_lazy` in `src/eval/info_lazy.h`.
  const Value v = EvalSource("=INFO(\"system\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "pcdos");
}

TEST(BuiltinsInfoExtra, CaseInsensitiveKey) {
  const Value v = EvalSource("=INFO(\"DIRECTORY\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "/");
}

TEST(BuiltinsInfoExtra, UnknownKeyIsValueError) {
  const Value v = EvalSource("=INFO(\"unknown\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// Mac Excel's current directory is the sandbox `.../Data/Documents/` of the container the book is saved in,
// not the book's folder.
TEST(BuiltinsInfoExtra, DirectoryIsTheContainerDocumentsFolder) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_location(WorkbookLocation{
      std::string("/Users/u/Library/Containers/com.microsoft.Excel/Data/loc_probe/a b"), "Book.xlsx"})));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=INFO(\"directory\")")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  const Value v = wb.sheet(0).cell_at(0, 0)->cached_value;
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "/Users/u/Library/Containers/com.microsoft.Excel/Data/Documents/");
}

TEST(BuiltinsInfoExtra, DirectoryOutsideTheContainerIsTheRoot) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_location(WorkbookLocation{std::string("/srv/books"), "Book.xlsx"})));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=INFO(\"directory\")")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  const Value v = wb.sheet(0).cell_at(0, 0)->cached_value;
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "/");
}

TEST(BuiltinsInfoExtra, NumericArgIsValueError) {
  // Numbers coerce to their shortest-text form (e.g. "5") which is not a
  // valid info_type.
  const Value v = EvalSource("=INFO(5)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsInfoExtra, RecalcIsTheWordOfTheProfileLocale) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=INFO(\"recalc\")")));
  const struct {
    ExcelLocale locale;
    CalcMode mode;
    std::string_view text;
  } cases[] = {
      {ExcelLocale::kJaJP, CalcMode::kAuto, "自動"},        {ExcelLocale::kJaJP, CalcMode::kManual, "手動"},
      {ExcelLocale::kEnUS, CalcMode::kAuto, "Automatic"},   {ExcelLocale::kFrFR, CalcMode::kManual, "Sur ordre"},
      {ExcelLocale::kNlNL, CalcMode::kManual, "Handmatig"},
  };
  for (const auto& c : cases) {
    wb.set_excel_profile(ExcelProfile{ExcelHost::kMac365, c.locale});
    wb.set_calc_mode(c.mode);
    ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
    const Value v = wb.sheet(0).cell_at(0, 0)->cached_value;
    ASSERT_TRUE(v.is_text());
    EXPECT_EQ(v.as_text(), c.text);
  }
}

TEST(BuiltinsInfoExtra, MemoryKeysAreNA) {
  for (const char* src : {"=INFO(\"memavail\")", "=INFO(\"memused\")", "=INFO(\"TOTMEM\")"}) {
    const Value v = EvalSource(src);
    ASSERT_TRUE(v.is_error()) << src;
    EXPECT_EQ(v.as_error(), ErrorCode::NA) << src;
  }
}

TEST(BuiltinsInfoExtra, OriginIsTheScrollOriginOfTheSheetOfTheFormula) {
  EXPECT_EQ(EvalSource("=INFO(\"origin\")").debug_to_string(), Value::text("$A:$A$1").debug_to_string());
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=INFO(\"origin\")")));
  const auto origin = [&wb]() {
    EXPECT_TRUE(static_cast<bool>(wb.recalc_full(default_registry())));
    return wb.sheet(0).cell_at(0, 0)->cached_value;
  };
  ASSERT_TRUE(origin().is_text());
  EXPECT_EQ(origin().as_text(), "$A:$A$1");
  // Another sheet's scrolled view does not count, active or not.
  wb.sheet(1).mutable_view().top_left_cell = "E7";
  wb.set_active_sheet(1U);
  ASSERT_TRUE(origin().is_text());
  EXPECT_EQ(origin().as_text(), "$A:$A$1");
  // Neither does the lower-right pane of a frozen view.
  wb.sheet(0).mutable_view().pane_top_left_cell = "D8";
  ASSERT_TRUE(origin().is_text());
  EXPECT_EQ(origin().as_text(), "$A:$A$1");
  wb.sheet(0).mutable_view().top_left_cell = "C5";
  ASSERT_TRUE(origin().is_text());
  EXPECT_EQ(origin().as_text(), "$A:$C$5");
}

// Mac Excel: after an entry or a full calculation INFO("origin") shows the view of the formula's sheet, after an
// application Calculate the view of the active sheet, whichever sheet holds the formula.
TEST(BuiltinsInfoExtra, OriginUnderCalculateIsTheActiveSheetsView) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Second");
  for (const std::size_t sheet : {0U, 1U}) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(sheet, 0, 0, "=INFO(\"origin\")")));
  }
  wb.sheet(0).mutable_view().top_left_cell = "D9";
  wb.sheet(1).mutable_view().top_left_cell = "G12";
  const auto expect_origins = [&wb](const char* step, const char* first, const char* second) {
    EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->cached_value.as_text(), first) << step;
    EXPECT_EQ(wb.sheet(1).cell_at(0, 0)->cached_value.as_text(), second) << step;
  };
  const auto enter = [&wb](double value) {
    ASSERT_TRUE(static_cast<bool>(wb.begin_cell_edit(default_registry(), EditSettle::kWhenCounting)));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 8, 7, Value::number(value))));
    ASSERT_TRUE(static_cast<bool>(wb.finish_cell_edit(default_registry(), EditPasses{1U, false}, true)));
  };
  const auto calculate = [&wb] { ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry()))); };
  const auto calculate_full = [&wb] { ASSERT_TRUE(static_cast<bool>(wb.recalc_full(default_registry()))); };

  calculate();
  expect_origins("calculate", "$A:$D$9", "$A:$D$9");
  enter(7.0);
  calculate();
  expect_origins("the calculation an entry owes", "$A:$D$9", "$A:$G$12");
  calculate();
  expect_origins("calculate again", "$A:$D$9", "$A:$D$9");
  calculate_full();
  expect_origins("full calculation", "$A:$D$9", "$A:$G$12");
  enter(7.5);
  wb.inject_calc_failures_for_testing(1U);
  ASSERT_FALSE(static_cast<bool>(wb.recalc(default_registry())));
  calculate();
  expect_origins("calculate after the entry's calculation failed", "$A:$D$9", "$A:$D$9");
  wb.set_active_sheet(1U);
  calculate();
  expect_origins("calculate on the second sheet", "$A:$G$12", "$A:$G$12");

  wb.set_calc_mode(CalcMode::kManual);
  calculate_full();
  expect_origins("full calculation, manual", "$A:$D$9", "$A:$G$12");
  enter(8.0);
  expect_origins("entry, manual", "$A:$D$9", "$A:$G$12");
  calculate();
  expect_origins("calculate after an entry, manual", "$A:$G$12", "$A:$G$12");
}

// Mac Excel: a book scrolled to C5 shows $A:$A$1 once open, cached value or not, and $A:$C$5 after an entry, a
// calculation or a full calculation.
TEST(BuiltinsInfoExtra, OriginInTheCalculationRunOnOpenIsA1) {
  Workbook source = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(source.set_cell_formula(0, 0, 0, "=INFO(\"origin\")")));
  source.sheet(0).mutable_view().top_left_cell = "C5";
  source.mutable_calc_options().full_calc_on_load = true;
  for (const bool cached : {false, true}) {
    SCOPED_TRACE(cached);
    if (cached) {
      ASSERT_TRUE(static_cast<bool>(source.recalc(default_registry())));
    }
    const auto saved = io::write_ooxml(source);
    ASSERT_TRUE(static_cast<bool>(saved));
    const auto load = [&saved] {
      auto loaded = io::read_ooxml(io::ByteSpan{saved.value().data(), saved.value().size()});
      EXPECT_TRUE(static_cast<bool>(loaded));
      return std::move(loaded.value().workbook);
    };
    const auto origin = [](const Workbook& wb) {
      return std::string(wb.sheet(0).cell_at(0, 0)->cached_value.as_text());
    };
    Workbook opened = load();
    ASSERT_TRUE(opened.opens_with_recalc());
    ASSERT_TRUE(static_cast<bool>(opened.recalc(default_registry())));
    EXPECT_EQ(origin(opened), "$A:$A$1");
    ASSERT_TRUE(static_cast<bool>(opened.recalc(default_registry())));
    EXPECT_EQ(origin(opened), "$A:$C$5");

    Workbook edited = load();
    ASSERT_TRUE(static_cast<bool>(edited.begin_cell_edit(default_registry(), EditSettle::kWhenCounting)));
    ASSERT_TRUE(static_cast<bool>(edited.set_cell_value(0, 8, 7, Value::number(7.0))));
    ASSERT_TRUE(static_cast<bool>(edited.finish_cell_edit(default_registry(), EditPasses{1U, false}, true)));
    ASSERT_TRUE(static_cast<bool>(edited.recalc(default_registry())));
    EXPECT_EQ(origin(edited), "$A:$C$5");

    Workbook full = load();
    ASSERT_TRUE(static_cast<bool>(full.recalc_full(default_registry())));
    EXPECT_EQ(origin(full), "$A:$C$5");
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
