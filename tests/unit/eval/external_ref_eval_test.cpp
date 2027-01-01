//
// Evaluation of cross-workbook references written by book name, against
// the cache of the external link the name matches.
//
// The rules under test:
//   * a cached cell reads its value, an uncached one in a cached sheet blank;
//   * a sheet the link lists without cached data reads #REF!, as does a
//     sheet the link does not list;
//   * a name the link does not declare reads #NAME?, and a sheet-local
//     name matches only under its own sheet;
//   * 3-D, whole-column and whole-row forms evaluate like their local
//     counterparts: a whole axis has its declared shape and spill
//     footprint, while an aggregate reads it clipped to the cached extent;
//   * book and sheet names match without regard to ASCII case.

#include <cstdint>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/host_call.h"
#include "eval/host_functions.h"
#include "eval/recalc_engine.h"
#include "eval/tree_walker.h"
#include "external_book.h"
#include "external_link.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "parser/parser.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/formula_text.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

void Cache(ExternalBook& book, std::uint32_t sheet, std::uint32_t row, std::uint32_t col, double value) {
  ExternalCell cell;
  cell.value = Value::number(value);
  book.cells.emplace(ExternalBook::cell_key(sheet, row, col), std::move(cell));
}

eval::HostCallOutcome ReturnFive(eval::HostCall& call, void* calls) {
  if (calls != nullptr) {
    ++*static_cast<int*>(calls);
  }
  return call.set_result_value(Value::number(5.0)) ? eval::HostCallOutcome::kOk : eval::HostCallOutcome::kFailed;
}

void RegisterHostFunction(Workbook& workbook, std::string name, int* calls = nullptr) {
  eval::HostFunctionSpec spec;
  spec.name = std::move(name);
  spec.params.push_back(eval::HostParamSpec{"value", std::nullopt, eval::HostParamKind::kValue, false});
  spec.callback = &ReturnFive;
  spec.user_data = calls;
  const auto added = workbook.add_host_function(std::move(spec));
  ASSERT_TRUE(added.has_value()) << (added ? "" : added.error().message());
}

// `Src.xlsx` (absolute `/Users/x/Src.xlsx`) with sheets
//   Data   A1=10 A3=30 B2=5    (cached)
//   Mid    A1=100              (cached)
//   Last   A1=1000             (cached)
//   Empty                      (listed, no cached sheetData)
// and names Total (book scope, Data!A3), Local (local to Data, Data!B2),
// Block (book scope, Data!A1:A3).
ExternalLinkRecord SourceLink() {
  ExternalLinkRecord rec;
  rec.index = 1;
  rec.rel_id = "rId3";
  rec.part_path = "xl/externalLinks/externalLink1.xml";
  rec.body_rel_id = "rId1";
  rec.target = "Src.xlsx";
  rec.absolute_target = "/Users/x/Src.xlsx";
  rec.absolute_rel_id = "rId2";
  rec.kind = ExternalLinkRecord::Kind::kExternalBook;
  ExternalBook& book = rec.book;
  book.sheet_names = {"Data", "Mid", "Last", "Empty"};
  book.sheet_data = {true, true, true, false};
  Cache(book, 0, 0, 0, 10.0);
  Cache(book, 0, 2, 0, 30.0);
  Cache(book, 0, 1, 1, 5.0);
  Cache(book, 1, 0, 0, 100.0);
  Cache(book, 2, 0, 0, 1000.0);
  ExternalBookName total;
  total.name = "Total";
  total.sheet = 0;
  total.row = 2;
  total.row_end = 2;
  total.resolvable = true;
  book.names.push_back(total);
  ExternalBookName local;
  local.name = "Local";
  local.scope_sheet = 0;
  local.sheet = 0;
  local.row = 1;
  local.col = 1;
  local.row_end = 1;
  local.col_end = 1;
  local.resolvable = true;
  book.names.push_back(local);
  ExternalBookName block;
  block.name = "Block";
  block.sheet = 0;
  block.row_end = 2;
  block.is_range = true;
  block.resolvable = true;
  book.names.push_back(block);
  return rec;
}

template <typename Writer, typename Reader>
void ExpectFormulaTextRoundTrip(const Workbook& workbook, const std::string& formula, Writer writer, Reader reader) {
  auto saved = writer(workbook);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  auto loaded = reader(io::ByteSpan{saved.value().data(), saved.value().size()}, {});
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  const Cell* cell = loaded.value().workbook.sheet(0U).cell_at(0U, 0U);
  ASSERT_NE(cell, nullptr);
  EXPECT_EQ(cell->formula_text, formula);
}

class ExternalRefEval : public ::testing::Test {
 protected:
  void SetUp() override {
    wb_.add_sheet("Host");
    std::vector<ExternalLinkRecord> links;
    links.push_back(SourceLink());
    wb_.set_external_links(std::move(links));
  }

  Value Eval(const std::string& formula) { return EvalAt(0U, 0U, formula); }

  void ExpectNumber(const std::string& formula, double expected) {
    const Value v = Eval(formula);
    ASSERT_TRUE(v.is_number()) << formula << " -> " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), expected) << formula;
  }

  void ExpectError(const std::string& formula, ErrorCode expected) {
    const Value v = Eval(formula);
    ASSERT_TRUE(v.is_error()) << formula << " -> " << v.debug_to_string();
    EXPECT_EQ(v.as_error(), expected) << formula;
  }

  // Adds `Src2`, a book written without an extension, whose book-scope
  // names a load spells `[Src2]!Name`.
  void AddExtensionlessLink() {
    std::vector<ExternalLinkRecord> links = wb_.external_links();
    ExternalLinkRecord rec;
    rec.index = 2;
    rec.rel_id = "rId4";
    rec.part_path = "xl/externalLinks/externalLink2.xml";
    rec.target = "Src2";
    rec.kind = ExternalLinkRecord::Kind::kExternalBook;
    rec.book.sheet_names = {"Data"};
    rec.book.sheet_data = {true};
    Cache(rec.book, 0, 0, 0, 7.0);
    ExternalBookName name;
    name.name = "Name";
    name.sheet = 0;
    name.resolvable = true;
    rec.book.names.push_back(name);
    ExternalBookName absent;
    absent.name = "Gone";
    absent.exists = false;
    rec.book.names.push_back(absent);
    links.push_back(std::move(rec));
    wb_.set_external_links(std::move(links));
  }

  // Fills Data!A2 = 20, so the cached column A reads 10, 20, 30.
  void CacheColumnA() {
    std::vector<ExternalLinkRecord> links;
    links.push_back(SourceLink());
    Cache(links[0].book, 0, 1, 0, 20.0);
    wb_.set_external_links(std::move(links));
  }

  // Evaluates `formula` placed at (`row`, `col`) of the host sheet.
  Value EvalAt(std::uint32_t row, std::uint32_t col, const std::string& formula) {
    EXPECT_TRUE(static_cast<bool>(wb_.set_cell_formula(0, row, col, formula))) << formula;
    auto recalc_or = wb_.recalc(eval::default_registry());
    EXPECT_TRUE(static_cast<bool>(recalc_or)) << formula;
    const Cell* cell = wb_.sheet(0).cell_at(row, col);
    return cell == nullptr ? Value::blank() : cell->cached_value;
  }

  // Evaluates the parsed expression at column A of the requested row.
  Value EvalArrayAt(std::uint32_t row, const parser::AstNode& root, Arena& eval_arena) {
    eval::EvalState state;
    const eval::EvalContext base(wb_, wb_.sheet(0), state);
    return eval::evaluate(root, eval_arena, eval::default_registry(), base.with_formula_cell(row, 0U));
  }

  Value EvalArrayAt(std::uint32_t row, const std::string& formula, Arena& eval_arena) {
    Arena parse_arena;
    parser::Parser p(formula, parse_arena);
    const parser::AstNode* root = p.parse();
    EXPECT_NE(root, nullptr) << formula;
    return EvalArrayAt(row, *root, eval_arena);
  }

  Workbook wb_ = Workbook::create_empty();
};

TEST_F(ExternalRefEval, ACachedCellReadsItsValue) {
  ExpectNumber("=[Src.xlsx]Data!A1", 10.0);
  ExpectNumber("=[Src.xlsx]Data!$A$3", 30.0);
  ExpectNumber("='/Users/x/[Src.xlsx]Data'!A1", 10.0);
  ExpectNumber("=SUM([Src.xlsx]Data!A1:A3)", 40.0);
}

TEST_F(ExternalRefEval, AnUncachedCellInACachedSheetReadsZero) {
  ExpectNumber("=[Src.xlsx]Data!Z99", 0.0);
}

TEST_F(ExternalRefEval, ASheetWithoutCachedDataReadsRef) {
  ExpectError("=[Src.xlsx]Empty!A1", ErrorCode::Ref);
}

TEST_F(ExternalRefEval, AnUnlistedSheetReadsRef) {
  ExpectError("=[Src.xlsx]Nowhere!A1", ErrorCode::Ref);
}

TEST_F(ExternalRefEval, ANewlyLinkedBookReadsRef) {
  ExpectError("=[New.xlsx]Data!A1", ErrorCode::Ref);
  EXPECT_EQ(wb_.external_links().size(), 2U);
}

TEST_F(ExternalRefEval, AnAbsentNameReadsName) {
  ExpectError("=Src.xlsx!Nothing", ErrorCode::Name);
  ExpectError("=[Src.xlsx]Data!Nothing", ErrorCode::Name);
}

TEST_F(ExternalRefEval, AnExternalBookFunctionCallIsName) {
  for (const char* formula :
       {"=Src.xlsx!Total(1)", "=Src.xlsx!Block(1)", "=Src.xlsx!Nothing(1)", "='/Users/x/Src.xlsx'!Total(1)",
        "=Src.xlsx!Total(1/0)", "=Src.xlsx!Total(Src.xlsx!Block(1))", "=Src.xlsx!Total(1)(2)"}) {
    Arena parse_arena;
    EXPECT_NE(parser::parse_strict(strip_formula_prefix(formula), parse_arena), nullptr) << formula;
    ExpectError(formula, ErrorCode::Name);
  }

  AddExtensionlessLink();
  ExpectError("=[Src2]!Gone(1)", ErrorCode::Name);
  ExpectError("=[Src2]!Name(1)", ErrorCode::Name);

  EXPECT_EQ(EvalAt(0U, 0U, "=Src.xlsx!Total(A2)"), Value::error(ErrorCode::Name));
  ASSERT_TRUE(static_cast<bool>(wb_.set_cell_value(0U, 1U, 0U, Value::number(5.0))));
  EXPECT_TRUE(wb_.has_dirty_cells());
  ASSERT_TRUE(static_cast<bool>(wb_.recalc(eval::default_registry())));
  const Cell* cell = wb_.sheet(0U).cell_at(0U, 0U);
  ASSERT_NE(cell, nullptr);
  EXPECT_EQ(cell->cached_value, Value::error(ErrorCode::Name));
}

TEST_F(ExternalRefEval, AnExternalBookFunctionCallReachesTheHostFunction) {
  RegisterHostFunction(wb_, "Total");
  ExpectNumber("=Src.xlsx!Total(1)", 5.0);
  ExpectNumber("='/Users/x/Src.xlsx'!Total(1)", 5.0);

  AddExtensionlessLink();
  RegisterHostFunction(wb_, "Gone");
  ExpectNumber("=[Src2]!Gone(1)", 5.0);

  // A sheet-scoped name on another workbook is not callable: the formula does not parse and reads #NAME?.
  int local_calls = 0;
  RegisterHostFunction(wb_, "Local", &local_calls);
  Arena parse_arena;
  EXPECT_EQ(parser::parse_strict(strip_formula_prefix("=[Src.xlsx]Data!Local(1)"), parse_arena), nullptr);
  ExpectError("=[Src.xlsx]Data!Local(1)", ErrorCode::Name);
  EXPECT_EQ(local_calls, 0);
}

TEST_F(ExternalRefEval, EnteredExternalBookFunctionCallRoundTrips) {
  const std::string formula = "=Book.xla!SUM(1)";
  Arena arena;
  ASSERT_NE(parser::parse_strict(strip_formula_prefix(formula), arena), nullptr);
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, formula)));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const Cell* entered = wb.sheet(0U).cell_at(0U, 0U);
  ASSERT_NE(entered, nullptr);
  EXPECT_EQ(entered->formula_text, formula);
  EXPECT_EQ(entered->cached_value, Value::error(ErrorCode::Name));

  {
    SCOPED_TRACE("xlsx " + formula);
    ASSERT_NO_FATAL_FAILURE(ExpectFormulaTextRoundTrip(wb, formula, &io::write_ooxml, &io::read_ooxml));
  }
  {
    SCOPED_TRACE("xlsb " + formula);
    ASSERT_NO_FATAL_FAILURE(ExpectFormulaTextRoundTrip(wb, formula, &io::xlsb::write_xlsb, &io::xlsb::read_xlsb));
  }
}

TEST_F(ExternalRefEval, BookScopeNames) {
  ExpectNumber("=Src.xlsx!Total", 30.0);
  ExpectNumber("='/Users/x/Src.xlsx'!Total", 30.0);
  ExpectNumber("=SUM(Src.xlsx!Block)", 40.0);
  // A sheet-local name is not visible at book scope.
  ExpectError("=Src.xlsx!Local", ErrorCode::Name);
}

// `Total[]` is a table of the book, which a link never caches, not the defined name `Total`.
TEST_F(ExternalRefEval, AnEmptyTablePayloadIsATableNotAName) {
  ExpectError("=Src.xlsx!Total[]", ErrorCode::Ref);
  ExpectNumber("=Src.xlsx!Total", 30.0);
}

TEST_F(ExternalRefEval, SheetLocalNames) {
  ExpectNumber("=[Src.xlsx]Data!Local", 5.0);
  ExpectNumber("=[Src.xlsx]data!local", 5.0);
  // Local to another sheet, and a book-scope name under a sheet.
  ExpectError("=[Src.xlsx]Mid!Local", ErrorCode::Name);
  ExpectError("=[Src.xlsx]Data!Total", ErrorCode::Name);
}

TEST_F(ExternalRefEval, ThreeDSpansTheLinksSheetOrder) {
  ExpectNumber("=SUM([Src.xlsx]Data:Last!A1)", 1110.0);
  ExpectNumber("=SUM('[Src.xlsx]Mid:Last'!A1)", 1100.0);
  ExpectNumber("=SUM([Src.xlsx]Last:Data!A1)", 1110.0);
  ExpectNumber("=SUM([Src.xlsx]Data:Last!A1:A3)", 1140.0);
}

TEST_F(ExternalRefEval, ThreeDOverASheetWithoutDataReadsRef) {
  ExpectError("=SUM([Src.xlsx]Data:Empty!A1)", ErrorCode::Ref);
  ExpectError("=SUM([Src.xlsx]Data:Last!A1:XFD1048576)", ErrorCode::Calc);
  ExpectError("=SUM([Src.xlsx]Data:Nowhere!A1)", ErrorCode::Ref);
}

TEST_F(ExternalRefEval, ThreeDInScalarContextMatchesLocalThreeD) {
  // A local `Sheet1:Sheet2!A1` in scalar context is #REF!, whether or not
  // both endpoints name a sheet.
  ExpectError("=[Src.xlsx]Data:Last!A1", ErrorCode::Ref);
  ExpectError("=[Src.xlsx]Data:Nowhere!A1", ErrorCode::Ref);
}

TEST_F(ExternalRefEval, ThreeDScalarReadIsRef) {
  ExpectError("=[Src.xlsx]Data:Mid!A1", ErrorCode::Ref);
  ExpectError("=[Src.xlsx]Data:Mid!A1+1", ErrorCode::Ref);
  ExpectError("=@[Src.xlsx]Data:Mid!A1", ErrorCode::Ref);
  ExpectError("=[Src.xlsx]Data:Mid!A1:B2", ErrorCode::Ref);
  ExpectError("=-[Src.xlsx]Data:Mid!A1", ErrorCode::Ref);
}

TEST_F(ExternalRefEval, ThreeDScalarThroughIfOrChooseIsValue) {
  ExpectError("=IF(TRUE,[Src.xlsx]Data:Mid!A1)", ErrorCode::Value);
  ExpectError("=IF(TRUE,[Src.xlsx]Data:Mid!A1)+1", ErrorCode::Value);
  ExpectError("=CHOOSE(1,[Src.xlsx]Data:Mid!A1)", ErrorCode::Value);
  // A 2-D external arm reads as before.
  ExpectNumber("=IF(TRUE,[Src.xlsx]Data!A1)", 10.0);
  ExpectNumber("=CHOOSE(1,[Src.xlsx]Data!A1)", 10.0);
  for (const std::string arms : {"IF({TRUE,FALSE},[Src.xlsx]Data:Mid!A1,7)", "CHOOSE({1,2},[Src.xlsx]Data:Mid!A1,7)"}) {
    ExpectError("=INDEX(" + arms + ",1,1)", ErrorCode::Value);
    ExpectNumber("=INDEX(" + arms + ",1,2)", 7.0);
  }
}

TEST_F(ExternalRefEval, ThreeDScalarShapeFunctionsAreValue) {
  ExpectError("=ROWS([Src.xlsx]Data:Mid!A1:B2)", ErrorCode::Value);
  ExpectError("=COLUMNS([Src.xlsx]Data:Mid!A1)", ErrorCode::Value);
  ExpectError("=INDEX([Src.xlsx]Data:Mid!A1:B2,1,1)", ErrorCode::Value);
  ExpectError("=OFFSET([Src.xlsx]Data:Mid!A1,0,0)", ErrorCode::Value);
}

TEST_F(ExternalRefEval, ThreeDScalarErrorConsumers) {
  ExpectNumber("=SUM([Src.xlsx]Data:Mid!A1)", 110.0);
  const Value fallback = Eval("=IFERROR([Src.xlsx]Data:Mid!A1,\"x\")");
  ASSERT_TRUE(fallback.is_text()) << fallback.debug_to_string();
  EXPECT_EQ(fallback.as_text(), "x");
  const Value isref = Eval("=ISREF([Src.xlsx]Data:Mid!A1)");
  ASSERT_TRUE(isref.is_boolean()) << isref.debug_to_string();
  EXPECT_FALSE(isref.as_boolean());
  const Value iserror = Eval("=ISERROR([Src.xlsx]Data:Mid!A1)");
  ASSERT_TRUE(iserror.is_boolean()) << iserror.debug_to_string();
  EXPECT_TRUE(iserror.as_boolean());
  ExpectNumber("=ERROR.TYPE([Src.xlsx]Data:Mid!A1)", 4.0);
}

// One cell of another workbook is a range to an aggregator, as a local cell is: text and logicals in it are skipped.
TEST_F(ExternalRefEval, OneCellIsARangeToAnAggregator) {
  std::vector<ExternalLinkRecord> links;
  links.push_back(SourceLink());
  const auto cache = [&](std::uint32_t row, const Value& value) {
    ExternalCell cell;
    cell.value = value;
    cell.text = value.is_text() ? "5" : "";
    links[0].book.cells.emplace(ExternalBook::cell_key(0U, row, 3U), std::move(cell));
  };
  cache(0U, Value::text("5"));
  cache(1U, Value::boolean(true));
  wb_.set_external_links(std::move(links));
  ExpectNumber("=SUM([Src.xlsx]Data!D1,1)", 1.0);
  ExpectNumber("=SUM([Src.xlsx]Data!D2,1)", 1.0);
  ExpectNumber("=MAX([Src.xlsx]Data!D1,-1)", -1.0);
  ExpectNumber("=COUNT([Src.xlsx]Data!D1)", 0.0);
  ExpectNumber("=COUNT([Src.xlsx]Data!D2)", 0.0);
  ExpectNumber("=COUNT([Src.xlsx]Data!A1)", 1.0);
  ExpectNumber("=COUNTA([Src.xlsx]Data!Z99)", 0.0);
  ExpectError("=AND([Src.xlsx]Data!D1)", ErrorCode::Value);
}

TEST_F(ExternalRefEval, WholeColumnsAndRowsClipToTheCachedExtent) {
  ExpectNumber("=SUM([Src.xlsx]Data!A:A)", 40.0);
  ExpectNumber("=SUM([Src.xlsx]Data!A:B)", 45.0);
  ExpectNumber("=SUM([Src.xlsx]Data!2:2)", 5.0);
  ExpectNumber("=SUM([Src.xlsx]Data!1:3)", 45.0);
  ExpectError("=SUM([Src.xlsx]Empty!A:A)", ErrorCode::Ref);
}

TEST_F(ExternalRefEval, WholeAxisShapeIsTheDeclaredRectangle) {
  CacheColumnA();
  ExpectNumber("=ROWS([Src.xlsx]Data!A:A)", 1048576.0);
  ExpectNumber("=COLUMNS([Src.xlsx]Data!1:1)", 16384.0);
  ExpectNumber("=ROWS([Src.xlsx]Data!A1:A10)", 10.0);
  ExpectError("=ROWS([Src.xlsx]Empty!A:A)", ErrorCode::Ref);
  ExpectError("=ROWS([Src.xlsx]Nowhere!A:A)", ErrorCode::Ref);
}

TEST_F(ExternalRefEval, WholeAxisIndexReadsTheCache) {
  CacheColumnA();
  ExpectNumber("=INDEX([Src.xlsx]Data!A:A,2)", 20.0);
  // Past the cached extent: an uncached address reads blank, shown as 0.
  ExpectNumber("=INDEX([Src.xlsx]Data!A:A,5)", 0.0);
}

// Closed-book cache of sheet `S`: A1="k1" A2="k2" A3="k3" A5="k5" (A4 not
// cached) and B1:B5 = 10..50.
class ExternalRefBlank : public ExternalRefEval {
 protected:
  void SetUp() override {
    ExternalRefEval::SetUp();
    std::vector<ExternalLinkRecord> links;
    links.push_back(SourceLink());
    ExternalBook& book = links[0].book;
    book.sheet_names.push_back("S");
    book.sheet_data.push_back(true);
    const std::uint32_t sheet = 4;
    const char* const keys[] = {"k1", "k2", "k3", nullptr, "k5"};
    for (std::uint32_t row = 0; row < 5; ++row) {
      if (keys[row] != nullptr) {
        ExternalCell cell;
        cell.value = Value::text("");
        cell.text = keys[row];
        book.cells.emplace(ExternalBook::cell_key(sheet, row, 0), std::move(cell));
      }
      Cache(book, sheet, row, 1, 10.0 * (row + 1));
    }
    wb_.set_external_links(std::move(links));
  }

  void ExpectTailSpill(const std::string& formula, double head_first, double head_last, int caller_line) {
    const ::testing::ScopedTrace trace(__FILE__, caller_line, formula);
    Arena arena;
    const Value v = EvalArrayAt(0U, formula, arena);
    ASSERT_TRUE(v.is_array()) << v.debug_to_string();
    ASSERT_EQ(v.as_array_rows(), Sheet::kMaxRows);
    ASSERT_EQ(v.as_array_cols(), 1U);
    EXPECT_EQ(v.as_array_cells()[0].as_number(), head_first);
    EXPECT_EQ(v.as_array_cells()[4].as_number(), head_last);
    EXPECT_EQ(v.as_array_cells()[5].as_number(), 0.0);
    EXPECT_EQ(v.as_array_cells()[Sheet::kMaxRows - 1U].as_number(), 0.0);
  }
};

TEST_F(ExternalRefBlank, AnUncachedCellConcatenatesAsEmptyAndIsBlank) {
  const Value joined = Eval("=[Src.xlsx]S!A4&\"x\"");
  ASSERT_TRUE(joined.is_text()) << joined.debug_to_string();
  EXPECT_EQ(joined.as_text(), "x");
  const Value blank = Eval("=ISBLANK([Src.xlsx]S!A4)");
  ASSERT_TRUE(blank.is_boolean()) << blank.debug_to_string();
  EXPECT_TRUE(blank.as_boolean());
  ExpectNumber("=[Src.xlsx]S!A4", 0.0);
}

// As a blank cell: an uncached address counts for neither COUNTA nor COUNT, while a cached one does.
TEST_F(ExternalRefBlank, AnUncachedCellIsNotCounted) {
  ExpectNumber("=COUNTA([Src.xlsx]S!A4)", 0.0);
  ExpectNumber("=COUNT([Src.xlsx]S!A4)", 0.0);
  ExpectNumber("=COUNTA([Src.xlsx]S!A3)", 1.0);
  ExpectNumber("=COUNT([Src.xlsx]S!B4)", 1.0);
}

TEST_F(ExternalRefBlank, AWholeColumnSpillsAtItsDeclaredHeight) {
  ASSERT_NO_FATAL_FAILURE(ExpectTailSpill("=[Src.xlsx]S!B:B", 10.0, 50.0, __LINE__));
  ASSERT_NO_FATAL_FAILURE(ExpectTailSpill("=[Src.xlsx]S!B:B+0", 10.0, 50.0, __LINE__));
  ASSERT_NO_FATAL_FAILURE(ExpectTailSpill("=LET(x,[Src.xlsx]S!B:B,x)", 10.0, 50.0, __LINE__));
}

TEST_F(ExternalRefBlank, AWholeColumnNotAtTheTopIsASpillError) {
  const Value v = EvalAt(1, 0, "=[Src.xlsx]S!B:B");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Spill);
}

TEST_F(ExternalRefBlank, AWholeColumnKeepsItsDeclaredShapeInExpressions) {
  ExpectNumber("=ROWS([Src.xlsx]S!B:B+0)", 1048576.0);
  ExpectNumber("=SUM([Src.xlsx]S!B:B*1)", 150.0);
  ExpectNumber("=COUNT([Src.xlsx]S!B:B+0)", 1048576.0);
  ExpectNumber("=SUMPRODUCT(([Src.xlsx]S!A:A=\"\")*1)", 1048572.0);
}

TEST_F(ExternalRefBlank, RangeCriteriaFunctionsReadAClosedBookAsValue) {
  for (const std::string formula :
       {"=COUNTIF([Src.xlsx]S!A1:A5,\"k2\")", "=COUNTIFS([Src.xlsx]S!A1:A5,\"k2\")",
        "=SUMIF([Src.xlsx]S!A:A,\"k2\",[Src.xlsx]S!B:B)", "=SUMIFS([Src.xlsx]S!B:B,[Src.xlsx]S!A:A,\"k2\")",
        "=AVERAGEIF([Src.xlsx]S!A:A,\"k2\",[Src.xlsx]S!B:B)", "=MAXIFS([Src.xlsx]S!B:B,[Src.xlsx]S!A:A,\"k2\")"}) {
    ExpectError(formula, ErrorCode::Value);
  }
}

TEST_F(ExternalRefBlank, CountBlankCountsTheUncachedCellsOfTheDeclaredShape) {
  ExpectNumber("=COUNTBLANK([Src.xlsx]S!A1:A5)", 1.0);
  ExpectNumber("=COUNTBLANK([Src.xlsx]S!A:A)", 1048572.0);
}

TEST_F(ExternalRefBlank, LookupsOverAnExternalTableReadTheUncachedCellAsBlank) {
  const Value indexed = Eval("=INDEX([Src.xlsx]S!A1:A5,4)&\"x\"");
  ASSERT_TRUE(indexed.is_text()) << indexed.debug_to_string();
  EXPECT_EQ(indexed.as_text(), "x");
  const Value blank = Eval("=ISBLANK(INDEX([Src.xlsx]S!A:A,4))");
  ASSERT_TRUE(blank.is_boolean()) << blank.debug_to_string();
  EXPECT_TRUE(blank.as_boolean());
  ExpectNumber("=MATCH(\"k5\",[Src.xlsx]S!A1:A5,0)", 5.0);
  ExpectNumber("=MATCH(\"k5\",[Src.xlsx]S!A:A,0)", 5.0);
  ExpectNumber("=INDEX([Src.xlsx]S!B1:B5,MATCH(\"k2\",[Src.xlsx]S!A1:A5,0))", 20.0);
  ExpectError("=MATCH(\"k4\",[Src.xlsx]S!A1:A5,0)", ErrorCode::NA);
}

TEST_F(ExternalRefEval, WholeAxisAggregatesReadTheCachedCells) {
  CacheColumnA();
  ExpectNumber("=COUNTA([Src.xlsx]Data!A:A)", 3.0);
  ExpectNumber("=SUM([Src.xlsx]Data!A:A)", 60.0);
}

TEST_F(ExternalRefEval, WholeAxisSpillsLikeALocalWholeColumn) {
  CacheColumnA();
  // The recalc path commits the clipped array unless the declared footprint
  // is refused first, and records that footprint for the retry.
  const Value spilled = EvalAt(1, 0, "=[Src.xlsx]Data!A:A");
  ASSERT_TRUE(spilled.is_error()) << spilled.debug_to_string();
  EXPECT_EQ(spilled.as_error(), ErrorCode::Spill);
  bool recorded = false;
  for (const BlockedSpillFootprint& blocked : wb_.sheet(0).blocked_spill_footprints()) {
    recorded = recorded || (blocked.anchor_row == 1U && blocked.anchor_col == 0U && blocked.rows == Sheet::kMaxRows &&
                            blocked.cols == 1U);
  }
  EXPECT_TRUE(recorded);
  // Only the whole formula spills; an argument reads the cached cells.
  const Value summed = EvalAt(1, 1, "=SUM([Src.xlsx]Data!A:A)");
  ASSERT_TRUE(summed.is_number()) << summed.debug_to_string();
  EXPECT_EQ(summed.as_number(), 60.0);
}

TEST_F(ExternalRefEval, WholeAxisSpillsOnTheReadOnlyPath) {
  CacheColumnA();
  Arena parse_arena;
  Arena eval_arena;
  parser::Parser p("=[Src.xlsx]Data!A:A", parse_arena);
  const parser::AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  const Value spilled = EvalArrayAt(1U, *root, eval_arena);
  ASSERT_TRUE(spilled.is_error()) << spilled.debug_to_string();
  EXPECT_EQ(spilled.as_error(), ErrorCode::Spill);
}

TEST_F(ExternalRefEval, BookAndSheetMatchWithoutCase) {
  ExpectNumber("=[src.XLSX]data!A1", 10.0);
  ExpectNumber("=[SRC.xlsx]DATA!A3", 30.0);
  EXPECT_EQ(wb_.external_links().size(), 1U);
  EXPECT_EQ(wb_.external_links()[0].book.sheet_names.size(), 4U);
}

TEST(ExternalBook, SheetAndNameLookupsResolveThroughTheWideFold) {
  ExternalBook book;
  book.sheet_names = {"\xC3\x84rea",
                      "Stra\xC3\x9F"
                      "e"};
  EXPECT_EQ(book.sheet_index("\xC3\xA4REA"), 0U);
  // The one sheet equal under the wide fold, which expands \xC3\x9F to ss.
  EXPECT_EQ(book.sheet_index("STRASSE"), 1U);
  EXPECT_EQ(book.sheet_index("Other"), ExternalBook::kNoSheet);

  ExternalBookName name;
  name.name = "\xC3\x84rea";
  book.names.push_back(name);
  EXPECT_NE(book.find_name("\xC3\x84rea"), nullptr);
  EXPECT_EQ(book.find_name("\xC3\xA4rea"), book.find_name("\xC3\x84rea"));
  EXPECT_EQ(book.find_name("Other"), nullptr);
}

TEST_F(ExternalRefEval, CachedSheetQualifierUsesUnicodeSimpleFold) {
  std::vector<ExternalLinkRecord> links;
  links.push_back(SourceLink());
  links[0].book.sheet_names[0] = "\xC3\x84rea";
  wb_.set_external_links(std::move(links));

  ExpectNumber("=[Src.xlsx]\xC3\xA4REA!A1", 10.0);
}

TEST_F(ExternalRefEval, CachedSheetQualifierResolvesThroughTheWideFold) {
  std::vector<ExternalLinkRecord> links;
  links.push_back(SourceLink());
  links[0].book.sheet_names = {
      "Stra\xC3\x9F"
      "e"};
  links[0].book.sheet_data = {true};
  wb_.set_external_links(std::move(links));

  ExpectNumber("=[Src.xlsx]STRASSE!A1", 10.0);
}

TEST_F(ExternalRefEval, ADecimalBookIsANameNotALinkIndex) {
  ExpectError("=[1]Data!A1", ErrorCode::Ref);
  ASSERT_EQ(wb_.external_links().size(), 2U);
  EXPECT_EQ(wb_.external_links()[1].target, "1");
}

TEST_F(ExternalRefEval, ANameRecordedAsAbsentReadsName) {
  std::vector<ExternalLinkRecord> links;
  links.push_back(SourceLink());
  ExternalBookName absent;
  absent.name = "NoSuch";
  absent.exists = false;
  links[0].book.names.push_back(absent);
  wb_.set_external_links(std::move(links));
  ExpectError("=Src.xlsx!NoSuch", ErrorCode::Name);
  ExpectNumber("=Src.xlsx!Total", 30.0);
}

TEST_F(ExternalRefEval, ExtensionlessBookScopeNameReadsTheLink) {
  AddExtensionlessLink();
  ExpectNumber("=[Src2]!Name", 7.0);
  ExpectNumber("='[Src2]'!Name+1", 8.0);
  ExpectNumber("=[src2]!name", 7.0);
  ExpectError("=[Src2]!NoSuch", ErrorCode::Name);
  ExpectError("=[Src2]!Gone", ErrorCode::Name);
  // Stored text with a sheet qualifier names a sheet, never a book.
  ExpectError("=Src2!Name", ErrorCode::Name);
  EXPECT_EQ(wb_.external_links().size(), 2U);
}

TEST_F(ExternalRefEval, ExtensionlessBookScopeYieldsToALocalSheet) {
  AddExtensionlessLink();
  wb_.add_sheet("Src2");
  ASSERT_TRUE(static_cast<bool>(wb_.set_defined_name_scoped("Name", "3", 1)));
  ExpectNumber("='Src2'!Name", 3.0);
}

TEST_F(ExternalRefEval, ExtensionlessBookScopeWithoutALinkIsAnUnknownName) {
  // `Nope` is neither a sheet nor a linked book. Stored text binds no link:
  // its name is `#NAME?` and its cell `#REF!`.
  AddExtensionlessLink();
  ExpectError("=Nope!Name", ErrorCode::Name);
  ExpectError("=Nope!A1", ErrorCode::Ref);
  EXPECT_EQ(wb_.external_links().size(), 2U);
}

TEST_F(ExternalRefEval, TheSelfBookNameStillResolvesLocally) {
  ASSERT_TRUE(static_cast<bool>(wb_.set_defined_name("Rate", "7")));
  ExpectNumber("=[0]!Rate", 7.0);
  EXPECT_EQ(wb_.external_links().size(), 1U);
}

// ROW and COLUMN read an external reference's coordinates, not its cells, so a cached and an uncached cell alike
// give their row and column, and a rectangle spills its indices.
TEST_F(ExternalRefEval, RowAndColumnReadTheExternalReferenceCoordinates) {
  ExpectNumber("=ROW([Src.xlsx]Data!$A$3)", 3.0);
  ExpectNumber("=COLUMN([Src.xlsx]Data!B2)", 2.0);
  ExpectNumber("=ROW([Src.xlsx]Data!Z99)", 99.0);
  ExpectNumber("=SUM(ROW([Src.xlsx]Data!A1:A3))", 6.0);
  ExpectNumber("=SUM(COLUMN([Src.xlsx]Data!A1:C1))", 6.0);
  ExpectNumber("=ROWS([Src.xlsx]Data!A1:A3)", 3.0);
  // A whole column or row has every index of its axis.
  ExpectNumber("=MAX(ROW([Src.xlsx]Data!B:B))", 1048576.0);
  ExpectNumber("=ROWS(ROW([Src.xlsx]Data!B:C))", 1048576.0);
  ExpectNumber("=MAX(COLUMN([Src.xlsx]Data!3:3))", 16384.0);
  ExpectNumber("=MIN(COLUMN([Src.xlsx]Data!B:C))", 2.0);
}

// A link caches cells and defined names, never table definitions, so a table of the other book is #REF! wherever
// it is used, as a value and as a reference argument alike.
TEST_F(ExternalRefEval, ATableOfTheLinkedBookIsRef) {
  ExpectError("=Src.xlsx!Tbl[#Data]", ErrorCode::Ref);
  ExpectError("=Src.xlsx!Tbl[v]", ErrorCode::Ref);
  ExpectError("=ROWS(Src.xlsx!Tbl[#Data])", ErrorCode::Ref);
  ExpectError("=VLOOKUP(1,Src.xlsx!Tbl[#Data],2,0)", ErrorCode::Ref);
  ExpectError("=YEAR(Src.xlsx!Tbl[[#This Row],[D]])", ErrorCode::Ref);
  ExpectError("=SUMPRODUCT(Src.xlsx!Tbl[v])", ErrorCode::Ref);
  ExpectError("=SUM(Src.xlsx!Tbl[[A]:[B]])", ErrorCode::Ref);
  ExpectError("=Src.xlsx!Tbl[v]+1", ErrorCode::Ref);
}

TEST_F(ExternalRefEval, ATableOfTheLinkedBookIsNoReference) {
  const Value v = Eval("=ISREF(Src.xlsx!Tbl[v])");
  ASSERT_TRUE(v.is_boolean()) << v.debug_to_string();
  EXPECT_FALSE(v.as_boolean());
}

// A sheet whose cache Excel marked as a failed refresh: a reference to one cell it never cached is #REF!, a cached
// cell keeps its value, and inside a range the uncached cells are blank (Mac Excel 16.115). Without the mark an
// uncached cell is blank everywhere.
TEST_F(ExternalRefEval, ARefreshFailedSheetGivesRefForASingleUncachedCell) {
  std::vector<ExternalLinkRecord> links = wb_.external_links();
  links[0].book.refresh_error = {true};
  wb_.set_external_links(std::move(links));
  ExpectError("=[Src.xlsx]Data!A2", ErrorCode::Ref);
  ExpectError("=[Src.xlsx]Data!A2+0", ErrorCode::Ref);
  ExpectNumber("=[Src.xlsx]Data!A1", 10.0);
  ExpectNumber("=SUM([Src.xlsx]Data!A1:A3)", 40.0);
  ExpectNumber("=ROWS([Src.xlsx]Data!A1:A3)", 3.0);
  // Data's other cached cell is B2; Mid and Last are not marked.
  ExpectNumber("=[Src.xlsx]Data!B2", 5.0);
  ExpectNumber("=[Src.xlsx]Mid!A2", 0.0);
}

// A failed-refresh sheet that cached no cell is unreadable: a range over it is #REF! (Mac Excel 16.115, a reopened
// and recalculated book), as is a span whose ends are such sheets; the other read forms follow the same rule. The
// same sheet without the mark reads its uncached cells as blank.
TEST_F(ExternalRefEval, ARefreshFailedSheetWithoutCellsIsRefForEveryRead) {
  std::vector<ExternalLinkRecord> links = wb_.external_links();
  links[0].book.sheet_data = {true, true, true, true};
  wb_.set_external_links(links);
  ExpectNumber("=SUM([Src.xlsx]Empty!A1:B2)", 0.0);
  links[0].book.refresh_error = {false, false, false, true};
  wb_.set_external_links(std::move(links));
  ExpectError("=[Src.xlsx]Empty!A1", ErrorCode::Ref);
  ExpectError("=SUM([Src.xlsx]Empty!A1:B2)", ErrorCode::Ref);
  ExpectError("=SUM([Src.xlsx]Empty!A:A)", ErrorCode::Ref);
  ExpectError("=SUM([Src.xlsx]Last:Empty!A1)", ErrorCode::Ref);
  ExpectNumber("=SUM([Src.xlsx]Data:Last!A1)", 1110.0);
}

}  // namespace
}  // namespace formulon
