// A formula cell a reader loads may keep its parsed tree; a kept tree must be
// the parse of the cell's stored text, whatever the load rewrote afterwards.

#include <cstddef>
#include <cstdint>
#include <string>
#include <utility>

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
  ASSERT_TRUE(static_cast<bool>(bytes)) << bytes.error().message;
  auto loaded = io::read_ooxml(test::span_of(bytes.value()));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  EXPECT_GT(ExpectKeptTreesMatchText(loaded.value().workbook), 0U);
}

TEST(LoadedFormulaTree, XlsbLoadKeepsOnlyTreesOfTheStoredText) {
  const Workbook source = FormulaBook();
  auto bytes = io::xlsb::write_xlsb(source);
  ASSERT_TRUE(static_cast<bool>(bytes)) << bytes.error().message;
  auto loaded = io::xlsb::read_xlsb(test::span_of(bytes.value()));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  EXPECT_GT(ExpectKeptTreesMatchText(loaded.value().workbook), 0U);
}

}  // namespace
}  // namespace formulon
