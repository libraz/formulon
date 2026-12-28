//
// A whole column held by a defined name or a LET binding keeps its declared
// shape: `MyCol+0` (MyCol = L!$B:$B) is 1048576x1, a range-aware aggregate
// reads only the populated head of `MyCol`, and a derived whole column handed
// to an eager aggregate is expanded. A LET-bound external reference reads the
// external column and is a reference to the range-criteria functions.
//
// Sheet L: A1:A5 = "k1","k2","k3",(blank),"k5"; B1:B5 = 10..50; column C is
// empty. Formulas sit on sheet H. `Src.xlsx` is a closed-book cache of sheet
// S with the same layout (A4 not cached). Expected values are the Mac Excel
// 365 ja-JP results recorded in tests/oracle/cases/whole_axis_spill.yaml.

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "defined_name.h"
#include "eval/adhoc_eval.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "external_book.h"
#include "external_link.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

constexpr std::uint32_t kH = 0U;  // Sheet index of H.
constexpr std::uint32_t kL = 1U;  // Sheet index of L.
constexpr std::uint32_t kHCol = 7U;
constexpr std::uint32_t kLastRow = Sheet::kMaxRows - 1U;

// One grid column of `Value`s; a derived array built densely cannot come in
// under it.
constexpr std::size_t kWholeColumnBytes = static_cast<std::size_t>(Sheet::kMaxRows) * sizeof(Value);

ExternalLinkRecord SourceLink() {
  ExternalLinkRecord rec;
  rec.index = 1;
  rec.rel_id = "rId3";
  rec.part_path = "xl/externalLinks/externalLink1.xml";
  rec.body_rel_id = "rId1";
  rec.target = "Src.xlsx";
  rec.kind = ExternalLinkRecord::Kind::kExternalBook;
  ExternalBook& book = rec.book;
  book.sheet_names = {"S"};
  book.sheet_data = {true};
  const char* const keys[] = {"k1", "k2", "k3", nullptr, "k5"};
  for (std::uint32_t row = 0; row < 5U; ++row) {
    if (keys[row] != nullptr) {
      ExternalCell cell;
      cell.value = Value::text("");
      cell.text = keys[row];
      book.cells.emplace(ExternalBook::cell_key(0U, row, 0U), std::move(cell));
    }
    ExternalCell number;
    number.value = Value::number(10.0 * (row + 1U));
    book.cells.emplace(ExternalBook::cell_key(0U, row, 1U), std::move(number));
  }
  return rec;
}

class WholeAxisNames : public ::testing::Test {
 protected:
  WholeAxisNames() : wb_(Workbook::create()) {
    EXPECT_TRUE(static_cast<bool>(wb_.rename_sheet(0U, "H")));
    wb_.add_sheet("L");
    const char* const keys[] = {"k1", "k2", "k3", nullptr, "k5"};
    for (std::uint32_t r = 0; r < 5U; ++r) {
      if (keys[r] != nullptr) {
        EXPECT_TRUE(static_cast<bool>(wb_.set_cell_text(kL, r, 0U, keys[r])));
      }
      EXPECT_TRUE(static_cast<bool>(wb_.set_cell_value(kL, r, 1U, Value::number(10.0 * (r + 1U)))));
    }
    wb_.set_defined_names(
        {DefinedName{"MyCol", "L!$B:$B", -1, false, ""}, DefinedName{"MyCols", "L!$A:$C", -1, false, ""}});
    std::vector<ExternalLinkRecord> links;
    links.push_back(SourceLink());
    wb_.set_external_links(std::move(links));
  }

  // Stores `formula` at (`row`, `col`) of H and recalcs.
  void Put(std::uint32_t row, std::uint32_t col, const char* formula) {
    ASSERT_TRUE(static_cast<bool>(wb_.set_cell_formula(kH, row, col, formula)));
    ASSERT_TRUE(static_cast<bool>(wb_.recalc(default_registry())));
  }

  Value At(std::uint32_t row, std::uint32_t col) { return wb_.sheet(kH).resolve_cell_value(row, col); }

  // Read-only evaluation of `formula` anchored at H1, reporting the arena
  // bytes it used. The result reads from that arena, which lasts until the next call.
  Value Adhoc(const std::string& formula, std::size_t* out_bytes = nullptr) {
    Arena& arena = adhoc_arena_.emplace();
    const Value v = evaluate_formula_text_array(wb_, wb_.sheet(kH), 0U, kHCol, formula, arena, default_registry());
    if (out_bytes != nullptr) {
      *out_bytes = arena.bytes_used();
    }
    return v;
  }

  void ExpectNumber(const std::string& formula, double expected) {
    const Value v = Adhoc(formula);
    ASSERT_TRUE(v.is_number()) << formula << " -> " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), expected) << formula;
  }

  void ExpectError(const std::string& formula, ErrorCode expected) {
    const Value v = Adhoc(formula);
    ASSERT_TRUE(v.is_error()) << formula << " -> " << v.debug_to_string();
    EXPECT_EQ(v.as_error(), expected) << formula;
  }

  // `formula` at H1 spills 1048576x1 with B's values on top and 0 below.
  void ExpectColumnSpill(const char* formula) {
    Put(0U, kHCol, formula);
    const SpillRegion* region = wb_.sheet(kH).spill_region_at_anchor(0U, kHCol);
    ASSERT_NE(region, nullptr) << formula;
    EXPECT_EQ(region->rows, Sheet::kMaxRows) << formula;
    EXPECT_EQ(region->cols, 1U) << formula;
    EXPECT_EQ(At(0U, kHCol).as_number(), 10.0) << formula;
    EXPECT_EQ(At(4U, kHCol).as_number(), 50.0) << formula;
    EXPECT_EQ(At(5U, kHCol).as_number(), 0.0) << formula;
    EXPECT_EQ(At(kLastRow, kHCol).as_number(), 0.0) << formula;
  }

  Workbook wb_;
  std::optional<Arena> adhoc_arena_;
};

TEST_F(WholeAxisNames, AggregateOverAWholeColumnNameReadsItsCells) {
  ExpectNumber("=SUM(MyCol)", 150.0);
}

TEST_F(WholeAxisNames, AggregateOverAMultiColumnNameReadsItsCells) {
  ExpectNumber("=SUM(MyCols)", 150.0);
}

TEST_F(WholeAxisNames, NamePlusZeroSpillsDeclaredHeight) {
  ExpectColumnSpill("=MyCol+0");
}

TEST_F(WholeAxisNames, NamePlusZeroKeepsItsDeclaredRowCount) {
  ExpectNumber("=ROWS(MyCol+0)", 1048576.0);
}

TEST_F(WholeAxisNames, SumproductOverNamePlusZeroStaysProportionalToTheData) {
  std::size_t bytes = 0;
  const Value v = Adhoc("=SUMPRODUCT(MyCol+0)", &bytes);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 150.0);
  EXPECT_LT(bytes, std::size_t{1} << 20U);
  EXPECT_LT(bytes, kWholeColumnBytes);
}

TEST_F(WholeAxisNames, EagerAggregatesOverDerivedWholeColumns) {
  ExpectNumber("=SUM(L!B:B*1)", 150.0);
  ExpectNumber("=SUM((L!A:A=\"k2\")*L!B:B)", 20.0);
  ExpectNumber("=SUMPRODUCT((L!A:A=\"k2\")*L!B:B)", 20.0);
  ExpectNumber("=MAX(L!B:B-1)", 49.0);
  ExpectNumber("=COUNT(L!B:B+0)", 1048576.0);
  ExpectNumber("=AVERAGE(IF(L!B:B>15,L!B:B))", 35.0);
}

TEST_F(WholeAxisNames, LetBoundExternalColumnSpillsDeclaredHeight) {
  ExpectColumnSpill("=LET(x,[Src.xlsx]S!B:B,x)");
}

TEST_F(WholeAxisNames, LetBoundExternalRangeIsValueToRangeCriteriaFunctions) {
  // The binding stays a reference, so the #VALUE! below is the external-range
  // rule rather than COUNTIF rejecting a non-reference argument. ISREF is TRUE
  // for each form in Excel with the source workbook closed.
  for (const char* formula : {"=LET(x,[Src.xlsx]S!A1:A5,ISREF(x))", "=ISREF([Src.xlsx]S!A1:A5)",
                              "=ISREF([Src.xlsx]S!A1)", "=ISREF([Src.xlsx]S!A:A)"}) {
    const Value is_ref = Adhoc(formula);
    ASSERT_TRUE(is_ref.is_boolean()) << formula << " -> " << is_ref.debug_to_string();
    EXPECT_TRUE(is_ref.as_boolean()) << formula;
  }
  ExpectNumber("=LET(x,L!A1:A5,COUNTIF(x,\"k2\"))", 1.0);
  ExpectError("=LET(x,[Src.xlsx]S!A1:A5,COUNTIF(x,\"k2\"))", ErrorCode::Value);
  ExpectError("=LET(x,[Src.xlsx]S!A:A,COUNTIF(x,\"k2\"))", ErrorCode::Value);
  ExpectNumber("=LET(x,[Src.xlsx]S!A1:A5,COUNTBLANK(x))", 1.0);
  ExpectNumber("=LET(x,[Src.xlsx]S!A:A,COUNTBLANK(x))", 1048572.0);
  ExpectError("=LET(a,[Src.xlsx]S!A:A,b,[Src.xlsx]S!B:B,SUMIF(a,\"k2\",b))", ErrorCode::Value);
}

// The blank cells past a whole column's populated head each take a delimiter,
// which carries the joined text past the cap.
TEST_F(WholeAxisNames, TextJoinCountsWholeColumnBlanks) {
  ExpectError("=TEXTJOIN(\",\",FALSE,L!A:A)", ErrorCode::Calc);
  ExpectNumber("=LEN(TEXTJOIN(\",\",FALSE,L!A1:A20000))", 20007.0);
  // With no delimiter the whole sheet's blanks add nothing, and
  // must not be walked one by one.
  ExpectNumber("=LEN(TEXTJOIN(\"\",FALSE,L!A:XFD))", 18.0);
  for (const char* formula : {"=TEXTJOIN(\",\",TRUE,L!A:A)", "=CONCAT(L!A:A)"}) {
    const Value v = Adhoc(formula);
    ASSERT_TRUE(v.is_text()) << formula << " -> " << v.debug_to_string();
  }
  EXPECT_EQ(Adhoc("=TEXTJOIN(\",\",TRUE,L!A:A)").as_text(), "k1,k2,k3,k5");
  // A column a call returns joins as the written one, and an empty column is all empty texts.
  EXPECT_EQ(Adhoc("=TEXTJOIN(\",\",TRUE,INDIRECT(\"L!A:A\"))").as_text(), "k1,k2,k3,k5");
  ExpectError("=TEXTJOIN(\",\",FALSE,INDIRECT(\"L!A:A\"))", ErrorCode::Calc);
  for (const char* formula : {"=TEXTJOIN(\",\",TRUE,L!Z:Z)", "=TEXTJOIN(\",\",TRUE,INDIRECT(\"L!Z:Z\"))"}) {
    const Value v = Adhoc(formula);
    ASSERT_TRUE(v.is_text()) << formula << " -> " << v.debug_to_string();
    EXPECT_EQ(v.as_text(), "") << formula;
  }
  EXPECT_EQ(Adhoc("=CONCAT(L!A:A)").as_text(), "k1k2k3k5");
}

// An operator over a whole column keeps its declared size, so the derived
// empties take a delimiter each too (Mac Excel 365: #CALC!). The repeated tail
// is joined without being expanded.
TEST_F(WholeAxisNames, TextJoinCountsDerivedWholeAxisBlanks) {
  ExpectError("=TEXTJOIN(\",\",FALSE,L!A:A&\"\")", ErrorCode::Calc);
  ExpectError("=TEXTJOIN(\",\",FALSE,L!A:B&\"\")", ErrorCode::Calc);
  ExpectError("=TEXTJOIN(\",\",FALSE,-L!B:B)", ErrorCode::Calc);
  ExpectNumber("=LEN(TEXTJOIN(\",\",FALSE,L!1:1&\"\"))", 16387.0);
  ExpectNumber("=LEN(TEXTJOIN(\"\",FALSE,L!A:B&\"\"))", 18.0);
  std::size_t bytes = 0;
  const Value skipped = Adhoc("=TEXTJOIN(\",\",TRUE,L!A:B&\"\")", &bytes);
  ASSERT_TRUE(skipped.is_text()) << skipped.debug_to_string();
  EXPECT_EQ(skipped.as_text(), "k1,10,k2,20,k3,30,40,k5,50");
  EXPECT_LT(bytes, 1024U * 1024U);
}

}  // namespace
}  // namespace eval
}  // namespace formulon
