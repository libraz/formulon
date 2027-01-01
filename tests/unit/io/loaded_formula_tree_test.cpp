// A formula cell a reader loads may keep its parsed tree; a kept tree must be
// the parse of the cell's stored text, whatever the load rewrote afterwards.

#include <cstddef>
#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "eval/builtin_names.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "parser/ast.h"
#include "parser/ast_dump.h"
#include "sheet.h"
#include "support/roundtrip_symmetry.h"
#include "utils/arena.h"
#include "utils/formula_text.h"
#include "value.h"
#include "workbook.h"
#include "workbook_format.h"
#include "workbook_formula_index.h"

namespace formulon {
namespace {

Workbook FormulaBook() {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  for (std::uint32_t row = 0; row < 4U; ++row) {
    sheet.set_cell_value(row, 0U, Value::number(static_cast<double>(row + 1U)));
  }
  const char* formulas[] = {
      "=A1+1",        "=SUM(A1:A4)*2",  "=IF(A2>1,\"big\",\"small\")", "=A1:A3",
      "=SEQUENCE(2)", "=LET(x,A1,x*x)", "=INDEX(A1:A4,2)&\"!\"",       "=-A1%^2",
  };
  std::uint32_t row = 0;
  for (const char* formula : formulas) {
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row++, 2U, formula)));
  }
  return wb;
}

// Checks every kept tree of `wb` against a fresh parse of its cell's text and
// returns how many cells kept one.
std::size_t ExpectKeptTreesMatchText(const Workbook& wb) {
  std::size_t kept = 0;
  for (std::size_t index = 0; index < wb.sheet_count(); ++index) {
    const Sheet& sheet = wb.sheet(index);
    for (const CellAddress address : sheet.all_formula_cells()) {
      Sheet::CellRead read;
      sheet.read_formula_cell(address.row, address.col, read);
      const parser::AstNode* tree = read.tree_root();
      if (tree == nullptr) {
        continue;
      }
      ++kept;
      const std::string& text = sheet.cell_at(address.row, address.col)->formula_text;
      Arena arena;
      const parser::AstNode* fresh = eval::parse_formula_entry(strip_formula_prefix(text), arena);
      if (fresh == nullptr) {
        ADD_FAILURE() << "kept a tree for text that does not parse: " << text;
        continue;
      }
      EXPECT_EQ(parser::dump_sexpr(*tree), parser::dump_sexpr(*fresh)) << text;
    }
  }
  return kept;
}

TEST(LoadedFormulaTree, XlsxLoadKeepsOnlyTreesOfTheStoredText) {
  const Workbook source = FormulaBook();
  auto bytes = source.save();
  ASSERT_TRUE(static_cast<bool>(bytes)) << bytes.error().message();
  auto loaded = io::read_ooxml(test::span_of(bytes.value()));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  EXPECT_GT(ExpectKeptTreesMatchText(loaded.value().workbook), 0U);
}

TEST(LoadedFormulaTree, XlsbLoadKeepsOnlyTreesOfTheStoredText) {
  const Workbook source = FormulaBook();
  auto bytes = io::xlsb::write_xlsb(source);
  ASSERT_TRUE(static_cast<bool>(bytes)) << bytes.error().message();
  auto loaded = io::xlsb::read_xlsb(test::span_of(bytes.value()));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  EXPECT_GT(ExpectKeptTreesMatchText(loaded.value().workbook), 0U);
}

// A legacy formula (no dynamic-array mark) is respelled with `@` after the
// load; the respelled cell keeps the tree of its new text.
TEST(LoadedFormulaTree, LegacyIntersectionRewriteKeepsTheRewrittenTree) {
  Workbook source = FormulaBook();
  Sheet& sheet = source.sheet(0);
  ASSERT_TRUE(static_cast<bool>(source.set_cell_formula(0U, 8U, 2U, "=A1:A3+1")));
  sheet.set_cell_dynamic_array(8U, 2U, false);
  auto bytes = source.save();
  ASSERT_TRUE(static_cast<bool>(bytes)) << bytes.error().message();
  auto loaded = io::read_ooxml(test::span_of(bytes.value()));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  const Workbook& wb = loaded.value().workbook;
  const Cell* cell = wb.sheet(0).cell_at(8U, 2U);
  ASSERT_NE(cell, nullptr);
  ASSERT_EQ(cell->formula_text, "=@A1:A3+1");
  Sheet::CellRead read;
  wb.sheet(0).read_formula_cell(8U, 2U, read);
  EXPECT_NE(read.tree_root(), nullptr);
  EXPECT_GT(ExpectKeptTreesMatchText(wb), 0U);
}

Workbook LoadAs(WorkbookFormat format, const std::vector<std::uint8_t>& bytes) {
  if (format == WorkbookFormat::Xlsb) {
    auto loaded = io::xlsb::read_xlsb(test::span_of(bytes));
    EXPECT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
    return loaded ? std::move(loaded.value().workbook) : Workbook::create();
  }
  auto loaded = io::read_ooxml(test::span_of(bytes));
  EXPECT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  return loaded ? std::move(loaded.value().workbook) : Workbook::create();
}

// The load-time `@` pass reads a cell's kept tree where it has one; it marks the same sites as a parse of the
// text, the respelled cell keeps the tree of its new text, and a save of the untouched book loads back unchanged.
TEST(LoadedFormulaTree, LegacyIntersectionPassOverKeptTreesMatchesAParseOfTheText) {
  const char* legacy[] = {"=A1:A3+1", "=(A1:A3)*2+SUM(A1:A4)", "=IF(A1:A2>1,A1:A3,(((A2:A4))))", "=A1+1"};
  for (const WorkbookFormat format : {WorkbookFormat::Ooxml, WorkbookFormat::Xlsb}) {
    Workbook source = FormulaBook();
    std::uint32_t row = 8U;
    for (const char* formula : legacy) {
      ASSERT_TRUE(static_cast<bool>(source.set_cell_formula(0U, row, 2U, formula)));
      source.sheet(0).set_cell_dynamic_array(row++, 2U, false);
    }
    auto bytes = source.save_as(format);
    ASSERT_TRUE(static_cast<bool>(bytes)) << bytes.error().message();
    const Workbook wb = LoadAs(format, bytes.value());
    row = 8U;
    for (const char* formula : legacy) {
      const Cell* cell = wb.sheet(0).cell_at(row++, 2U);
      ASSERT_NE(cell, nullptr);
      EXPECT_EQ(cell->formula_text, source.with_legacy_intersections(formula, 0U)) << formula;
    }
    EXPECT_EQ(wb.sheet(0).cell_at(8U, 2U)->formula_text, "=@A1:A3+1");
    EXPECT_GT(ExpectKeptTreesMatchText(wb), 0U);
    auto resaved = wb.save_as(format);
    ASSERT_TRUE(static_cast<bool>(resaved)) << resaved.error().message();
    const Workbook again = LoadAs(format, resaved.value());
    row = 8U;
    for (std::size_t i = 0; i < sizeof(legacy) / sizeof(legacy[0]); ++i, ++row) {
      EXPECT_EQ(again.sheet(0).cell_at(row, 2U)->formula_text, wb.sheet(0).cell_at(row, 2U)->formula_text);
    }
    auto twice = again.save_as(format);
    ASSERT_TRUE(static_cast<bool>(twice)) << twice.error().message();
    EXPECT_EQ(twice.value(), resaved.value());
  }
}

// A formula text rewrite installs the parse of the new text.
TEST(LoadedFormulaTree, RewriteCellFormulaTextKeepsTheParseOfTheNewText) {
  Workbook wb = FormulaBook();
  Sheet& sheet = wb.sheet(0);
  rewrite_cell_formula_text(sheet, 0U, 2U, "=SUM(A1:A3)+@A1:A2", wb.kept_tree_ledger());
  ASSERT_EQ(sheet.cell_at(0U, 2U)->formula_text, "=SUM(A1:A3)+@A1:A2");
  Sheet::CellRead read;
  sheet.read_formula_cell(0U, 2U, read);
  EXPECT_NE(read.tree_root(), nullptr);
  EXPECT_GT(ExpectKeptTreesMatchText(wb), 0U);
}

// A loaded formula's dynamic-array mark is the file's, whatever entry would infer from the formula; a formula
// written after the load is marked by entry again.
TEST(LoadedFormulaTree, DynamicArrayMarkComesFromTheFile) {
  for (const WorkbookFormat format : {WorkbookFormat::Ooxml, WorkbookFormat::Xlsb}) {
    Workbook source = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(source.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(3)")));
    ASSERT_TRUE(static_cast<bool>(source.set_cell_formula(0U, 0U, 2U, "=SEQUENCE(2)")));
    source.sheet(0).set_cell_dynamic_array(0U, 2U, false);
    ASSERT_TRUE(static_cast<bool>(source.set_cell_formula(0U, 0U, 4U, "=1+1")));
    auto bytes = source.save_as(format);
    ASSERT_TRUE(static_cast<bool>(bytes)) << bytes.error().message();
    Workbook wb = Workbook::create();
    if (format == WorkbookFormat::Xlsb) {
      auto loaded = io::xlsb::read_xlsb(test::span_of(bytes.value()));
      ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
      wb = std::move(loaded.value().workbook);
    } else {
      auto loaded = io::read_ooxml(test::span_of(bytes.value()));
      ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
      wb = std::move(loaded.value().workbook);
    }
    const auto dynamic = [&](std::uint32_t col) {
      const Cell* cell = wb.sheet(0).cell_at(0U, col);
      return cell != nullptr && !cell->formula_text.empty() && cell->dynamic_array;
    };
    EXPECT_TRUE(dynamic(0U));
    EXPECT_FALSE(dynamic(2U));
    EXPECT_FALSE(dynamic(4U));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 5U, 0U, "=SEQUENCE(4)")));
    const Cell* entered = wb.sheet(0).cell_at(5U, 0U);
    ASSERT_NE(entered, nullptr);
    EXPECT_TRUE(entered->dynamic_array);
  }
}

}  // namespace
}  // namespace formulon
