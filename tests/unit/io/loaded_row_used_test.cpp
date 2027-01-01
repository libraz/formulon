// Rows a loaded file records: Excel counts each as used in a whole-column database, whatever the row holds.

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/tree_walker.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "sheet.h"
#include "support/ooxml_package_fixture.h"
#include "support/roundtrip_symmetry.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

/// Loads a sheet with values in A1:B3, a criterion header in D1 and `rows` below, streamed or as a document.
Workbook Load(std::string_view rows, bool streamed) {
  std::string xml("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>");
  xml += "<row r=\"1\"><c r=\"A1\" t=\"str\"><v>n</v></c><c r=\"B1\" t=\"str\"><v>v</v></c>";
  xml += "<c r=\"D1\" t=\"str\"><v>n</v></c></row>";
  xml += "<row r=\"2\"><c r=\"A2\"><v>1</v></c><c r=\"B2\"><v>10</v></c></row>";
  xml += "<row r=\"3\"><c r=\"A3\"><v>2</v></c><c r=\"B3\"><v>20</v></c></row>";
  xml.append(rows);
  xml.append("</sheetData></worksheet>");
  const std::vector<std::uint8_t> pkg =
      test::BuildOoxmlPackage(test::OoxmlContentTypes(test::kXlsxWorkbookContentType), xml);
  const std::size_t threshold = streamed ? 0U : static_cast<std::size_t>(-1);
  auto read = io::internal::ReadOoxmlWithSaxThresholdForTesting(test::span_of(pkg), threshold);
  EXPECT_TRUE(static_cast<bool>(read)) << (read ? "" : read.error().message());
  return read ? std::move(read.value().workbook) : Workbook::create();
}

/// The records DCOUNT finds in A:B, one fewer than the last used row.
double Count(const Workbook& wb) {
  Arena parse_arena;
  Arena eval_arena;
  parser::Parser p("=DCOUNT(A:B,,D1:D2)", parse_arena);
  parser::AstNode* root = p.parse();
  eval::EvalState state;
  const eval::EvalContext ctx(wb, wb.sheet(0), state);
  const Value v = eval::evaluate(*root, eval_arena, eval::default_registry(), ctx);
  return v.is_number() ? v.as_number() : -1.0;
}

Workbook ReopenXlsx(const Workbook& wb) {
  auto saved = wb.save();
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message());
  auto read = io::read_ooxml(test::span_of(saved.value()));
  EXPECT_TRUE(static_cast<bool>(read)) << (read ? "" : read.error().message());
  return std::move(read.value().workbook);
}

Workbook ReopenXlsb(const Workbook& wb) {
  auto saved = io::xlsb::write_xlsb(wb);
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message());
  auto read = io::xlsb::read_xlsb(test::span_of(saved.value()));
  EXPECT_TRUE(static_cast<bool>(read)) << (read ? "" : read.error().message());
  return std::move(read.value().workbook);
}

TEST(LoadedRowUsed, AnXlsxRowElementIsUsedWhateverItHolds) {
  for (const bool streamed : {false, true}) {
    SCOPED_TRACE(streamed);
    EXPECT_EQ(Count(Load("", streamed)), 2.0);
    for (const char* row : {"<row r=\"40\"/>", "<row r=\"40\"><c r=\"A40\"/></row>", "<row r=\"40\" ht=\"15\"/>",
                            "<row r=\"40\" ht=\"30\"/>"}) {
      EXPECT_EQ(Count(Load(row, streamed)), 39.0) << row;
    }
    // A row number outside the grid is dropped.
    EXPECT_EQ(Count(Load("<row r=\"1048577\"/>", streamed)), 2.0);
  }
}

TEST(LoadedRowUsed, AnXlsbRowRecordIsUsed) {
  // An automatic height is no use of a row by itself, but keeps the row's record in the file.
  const Workbook source = Load("<row r=\"40\" ht=\"30\"/>", /*streamed=*/false);
  EXPECT_EQ(Count(ReopenXlsb(source)), 39.0);
}

TEST(LoadedRowUsed, AnEmptyRowIsNotSaved) {
  const Workbook wb = Load("<row r=\"40\"/>", /*streamed=*/false);
  EXPECT_EQ(Count(wb), 39.0);
  EXPECT_EQ(Count(ReopenXlsx(wb)), 2.0);
  EXPECT_EQ(Count(ReopenXlsb(wb)), 2.0);
}

}  // namespace
}  // namespace formulon
