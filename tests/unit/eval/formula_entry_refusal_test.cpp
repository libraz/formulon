// Entry refusals Mac Excel 16.118 applies to typed text only: a built-in callee
// that cannot return a reference, a built-in's name as a `:` endpoint, and a LET
// binding one name twice. A file holding the same text loads, evaluates and
// saves it back verbatim.

#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "eval/formula_entry.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "parser/parse_error.h"
#include "sheet.h"
#include "support/ooxml_package_fixture.h"
#include "support/roundtrip_symmetry.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

Workbook EntryBook() {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(2.0));
  return wb;
}

// A callee call refused at entry, located at the callee.
TEST(EntryRefusalCallee, ABuiltInThatCannotReturnAReferenceIsRefused) {
  Workbook wb = EntryBook();
  eval::EnteredSpellings spellings;
  struct Refused {
    const char* typed;
    std::uint32_t start;
    std::uint32_t end;
  };
  for (const Refused& r : {Refused{"=SUM(1)(1)", 1U, 7U}, Refused{"=IFERROR(A1,0)(1)", 1U, 14U},
                           Refused{"=IFNA(LAMBDA(x,x+1),0)(1)", 1U, 22U},
                           Refused{"=FILTER(A1:A2,{TRUE;TRUE})(1)", 1U, 26U}, Refused{"=1+ABS(1)(1)", 3U, 9U}}) {
    std::string stored;
    parser::ParseFailure failure;
    ASSERT_EQ(eval::enter_cell_formula(wb, spellings, 0, 9, 3, r.typed, &stored, &failure), eval::EntryResult::kRefused)
        << r.typed;
    EXPECT_EQ(failure.code, parser::ParseErrorCode::UnexpectedToken) << r.typed;
    EXPECT_EQ(failure.range.start, r.start) << r.typed;
    EXPECT_EQ(failure.range.end, r.end) << r.typed;
  }
  std::string stored;
  parser::ParseFailure failure;
  EXPECT_EQ(eval::enter_stored_formula(wb, spellings, "=IFERROR(A1,0)(1)", &stored, &failure),
            eval::EntryResult::kRefused);
  EXPECT_EQ(failure.code, parser::ParseErrorCode::UnexpectedToken);
}

// A parenthesised built-in spelling is not a callee: Excel refuses `(SUM)(1)` at
// entry. The refusal is located at the parenthesised name.
TEST(EntryRefusalCallee, AParenthesisedBuiltInNameIsRefused) {
  Workbook wb = EntryBook();
  eval::EnteredSpellings spellings;
  struct Refused {
    const char* typed;
    std::uint32_t start;
    std::uint32_t end;
  };
  for (const Refused& r :
       {Refused{"=(SUM)(1)", 1U, 6U}, Refused{"=(sum)(1)", 1U, 6U}, Refused{"=1+(ABS)(1)", 3U, 8U}}) {
    std::string stored;
    parser::ParseFailure failure;
    ASSERT_EQ(eval::enter_cell_formula(wb, spellings, 0, 9, 3, r.typed, &stored, &failure), eval::EntryResult::kRefused)
        << r.typed;
    EXPECT_EQ(failure.code, parser::ParseErrorCode::UnexpectedToken) << r.typed;
    EXPECT_EQ(failure.range.start, r.start) << r.typed;
    EXPECT_EQ(failure.range.end, r.end) << r.typed;
  }
  std::string stored;
  parser::ParseFailure failure;
  EXPECT_EQ(eval::enter_stored_formula(wb, spellings, "=(SUM)(1)", &stored, &failure), eval::EntryResult::kRefused);
  EXPECT_EQ(failure.code, parser::ParseErrorCode::UnexpectedToken);
}

// A parenthesised name a binding or a visible defined name takes stays a call.
TEST(EntryRefusalCallee, AParenthesisedBoundOrDefinedNameIsStored) {
  Workbook wb = EntryBook();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Fn", "=LAMBDA(x,x+1)")));
  eval::EnteredSpellings spellings;
  for (const char* typed :
       {"=(Fn)(1)", "=((Fn))(1)", "=LET(f,LAMBDA(x,x+1),(f)(1))", "=LET(ABS,LAMBDA(x,x),(ABS)(1))"}) {
    std::string stored;
    parser::ParseFailure failure;
    EXPECT_EQ(eval::enter_cell_formula(wb, spellings, 0, 9, 3, typed, &stored, &failure), eval::EntryResult::kStored)
        << typed << ": " << failure.message;
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("SUM", "=LAMBDA(x,x+1)")));
  std::string stored;
  parser::ParseFailure failure;
  EXPECT_EQ(eval::enter_cell_formula(wb, spellings, 0, 9, 3, "=(SUM)(1)", &stored, &failure),
            eval::EntryResult::kStored)
      << failure.message;
}

// The built-ins Excel takes as a callee are those that can return a reference;
// a LET result, a defined name and a lambda call are callees as well.
TEST(EntryRefusalCallee, AReferenceReturningCalleeIsStored) {
  Workbook wb = EntryBook();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Fn", "=LAMBDA(x,LAMBDA(y,x+y))")));
  eval::EnteredSpellings spellings;
  for (const char* typed :
       {"=IFS(TRUE,LAMBDA(x,x+1))(1)", "=SWITCH(1,1,LAMBDA(x,x+1))(1)", "=LET(f,LAMBDA(x,x+1),f)(1)",
        "=INDEX(LAMBDA(x,x+1),1)(1)", "=XLOOKUP(1,{1},A1:A1)(1)", "=IFS(TRUE,A1)(1)", "=SWITCH(1,1,A1)(1)",
        "=LET(x,A1,x)(1)", "=XLOOKUP(1,{1},{5})(1)", "=CHOOSE(1,LAMBDA(x,x+1))(1)", "=IF(TRUE,LAMBDA(x,x+1))(1)",
        "=DROP(A1:A2,1)(1)", "=TAKE(A1:A2,1)(1)", "=TAKE({1,2},1)(1)", "=DROP(LAMBDA(x,x+1),0)(1)",
        "=OFFSET(A1,0,0)(1)", "=Fn(1)(2)"}) {
    std::string stored;
    parser::ParseFailure failure;
    ASSERT_EQ(eval::enter_cell_formula(wb, spellings, 0, 9, 3, typed, &stored, &failure), eval::EntryResult::kStored)
        << typed << ": " << failure.message;
    EXPECT_EQ(stored, typed);
  }
  std::string stored;
  parser::ParseFailure failure;
  EXPECT_EQ(eval::enter_cell_formula(wb, spellings, 0, 9, 3, "=SINGLE(A1:A2)(1)", &stored, &failure),
            eval::EntryResult::kStored)
      << failure.message;
}

// A file keeps a callee text that entry refuses; a bare built-in name saves with its eta prefix.
TEST(EntryRefusalCallee, AFileKeepsARefusedCallee) {
  constexpr std::string_view kSheet =
      "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>"
      "<row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\"><f>SUM(1)(1)</f></c>"
      "<c r=\"C1\"><f>IFERROR(A1,0)(1)</f></c><c r=\"D1\"><f>(SUM)(1)</f></c></row></sheetData></worksheet>";
  const std::vector<std::uint8_t> bytes =
      test::BuildOoxmlPackage(test::OoxmlContentTypes(test::kXlsxWorkbookContentType), kSheet);
  auto loaded = io::read_ooxml(test::span_of(bytes));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  Workbook& wb = loaded.value().workbook;
  auto recalc = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(recalc)) << recalc.error().message();
  for (std::uint32_t col = 1; col < 3U; ++col) {
    EXPECT_TRUE(wb.sheet(0).resolve_cell_value(0U, col).is_error()) << col;
  }
  auto saved = wb.save();
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  std::string sheet;
  const ::testing::AssertionResult got_sheet =
      test::extract_part(test::span_of(saved.value()), "xl/worksheets/sheet1.xml", &sheet);
  ASSERT_TRUE(static_cast<bool>(got_sheet)) << got_sheet.message();
  for (const char* text : {">SUM(1)(1)<", ">IFERROR(A1,0)(1)<", "<f>(_xludf.SUM)(1)</f>"}) {
    EXPECT_NE(sheet.find(text), std::string::npos) << text << "\n" << sheet;
  }
}

// A built-in's bare name called as a value is saved the way Mac Excel resaves `(SUM)(1)`, as `(_xludf.SUM)(1)` with
// no `ca`, and the `_xleta.` form Excel answers with a repair prompt loads and saves in Excel's resaved form too.
TEST(EntryRefusalCallee, ACalledBuiltInNameSavesInTheFormExcelResaves) {
  for (const char* stored : {"<f>(SUM)(1)</f>", "<f ca=\"1\">(_xleta.SUM)(1)</f>"}) {
    const std::string sheet_xml =
        std::string(
            "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>"
            "<row r=\"1\"><c r=\"A1\">") +
        stored + "<v>1</v></c></row></sheetData></worksheet>";
    const std::vector<std::uint8_t> bytes =
        test::BuildOoxmlPackage(test::OoxmlContentTypes(test::kXlsxWorkbookContentType), sheet_xml);
    auto loaded = io::read_ooxml(test::span_of(bytes));
    ASSERT_TRUE(static_cast<bool>(loaded)) << stored << ": " << loaded.error().message();
    Workbook& wb = loaded.value().workbook;
    const Cell* cell = wb.sheet(0).cell_at(0U, 0U);
    ASSERT_NE(cell, nullptr) << stored;
    EXPECT_EQ(cell->formula_text, "=@(SUM)(1)") << stored;
    auto saved = wb.save();
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    std::string sheet;
    const ::testing::AssertionResult got_sheet =
        test::extract_part(test::span_of(saved.value()), "xl/worksheets/sheet1.xml", &sheet);
    ASSERT_TRUE(static_cast<bool>(got_sheet)) << got_sheet.message();
    EXPECT_NE(sheet.find("<f>(_xludf.SUM)(1)</f>"), std::string::npos) << stored << "\n" << sheet;
  }
}

// A built-in's bare name as a `:` endpoint is refused at entry, located at the
// name, in a cell and outside one.
TEST(EntryRefusalEndpoint, ABuiltInNameEndpointIsRefused) {
  Workbook wb = EntryBook();
  eval::EnteredSpellings spellings;
  struct Refused {
    const char* typed;
    std::uint32_t start;
    std::uint32_t end;
  };
  for (const Refused& r : {Refused{"=A1:ABS", 4U, 7U}, Refused{"=A1:abs", 4U, 7U}, Refused{"=ABS:A1", 1U, 4U},
                           Refused{"=A1:B1:ABS", 7U, 10U}, Refused{"=Sheet1!A1:ABS", 11U, 14U},
                           Refused{"=A1:SUM", 4U, 7U}, Refused{"=A1:INDEX", 4U, 9U}}) {
    std::string stored;
    parser::ParseFailure failure;
    ASSERT_EQ(eval::enter_cell_formula(wb, spellings, 0, 9, 3, r.typed, &stored, &failure), eval::EntryResult::kRefused)
        << r.typed;
    EXPECT_EQ(failure.code, parser::ParseErrorCode::InvalidRange) << r.typed;
    EXPECT_EQ(failure.range.start, r.start) << r.typed;
    EXPECT_EQ(failure.range.end, r.end) << r.typed;
  }
  std::string stored;
  parser::ParseFailure failure;
  EXPECT_EQ(eval::enter_cell_formula(wb, spellings, 0, 9, 3, "=A1:ABS(1)", &stored, &failure),
            eval::EntryResult::kRefused);
  EXPECT_EQ(eval::enter_stored_formula(wb, spellings, "=A1:ABS", &stored, &failure), eval::EntryResult::kRefused);
  EXPECT_EQ(failure.code, parser::ParseErrorCode::InvalidRange);
}

// A binding or a visible defined name takes the name; a call, an unknown name
// and a whole column are not names of a built-in.
TEST(EntryRefusalEndpoint, ABoundOrDefinedNameEndpointIsStored) {
  Workbook wb = EntryBook();
  eval::EnteredSpellings spellings;
  for (const char* typed : {"=LET(ABS,A1,A1:ABS)", "=A1:INDEX(B1:B2,1)", "=A1:Zzq", "=ABS:ABS"}) {
    std::string stored;
    parser::ParseFailure failure;
    EXPECT_EQ(eval::enter_cell_formula(wb, spellings, 0, 9, 3, typed, &stored, &failure), eval::EntryResult::kStored)
        << typed << ": " << failure.message;
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("SUM", "=Sheet1!$B$1", 0)));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("ABS", "=Sheet1!$B$1")));
  for (const char* typed : {"=A1:ABS", "=A1:SUM"}) {
    std::string stored;
    parser::ParseFailure failure;
    EXPECT_EQ(eval::enter_cell_formula(wb, spellings, 0, 9, 3, typed, &stored, &failure), eval::EntryResult::kStored)
        << typed << ": " << failure.message;
    EXPECT_EQ(stored, typed);
  }
  std::string stored;
  parser::ParseFailure failure;
  EXPECT_EQ(eval::enter_stored_formula(wb, spellings, "=A1:ABS", &stored, &failure), eval::EntryResult::kStored)
      << failure.message;
}

// A file keeps a built-in's name as an endpoint, which reads #NAME?; so does a
// cell whose defined name was deleted after entry.
TEST(EntryRefusalEndpoint, AnUndefinedNameEndpointKeepsItsTextAndReadsName) {
  Workbook wb = EntryBook();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("ABS", "=Sheet1!$B$1")));
  eval::EnteredSpellings spellings;
  std::string stored;
  parser::ParseFailure failure;
  ASSERT_EQ(eval::enter_cell_formula(wb, spellings, 0, 9, 5, "=A1:ABS", &stored, &failure), eval::EntryResult::kStored)
      << failure.message;
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 9, 5, stored)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 9, 6, "=A1:SUM")));
  wb.set_defined_names({});
  auto recalc = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(recalc)) << recalc.error().message();
  for (std::uint32_t col = 5; col < 7U; ++col) {
    EXPECT_EQ(wb.sheet(0).resolve_cell_value(9U, col), Value::error(ErrorCode::Name)) << col;
  }
  EXPECT_EQ(wb.sheet(0).cell_at(9U, 5U)->formula_text, "=A1:ABS");
}

// A LET that binds one name twice, under case folding beyond ASCII and width
// folding (Mac Excel 16.118 refuses LET(a-umlaut,1,A-umlaut,2,a-umlaut) and
// LET(full-width x,1,x,2,x)), is refused at entry, located at that LET, in a cell and outside one.
TEST(EntryRefusalLet, ANameBoundTwiceInOneLetIsRefused) {
  Workbook wb = EntryBook();
  eval::EnteredSpellings spellings;
  struct Refused {
    const char* typed;
    std::uint32_t start;
    std::uint32_t end;
  };
  for (const Refused& r :
       {Refused{"=LET(x,1,x,2,x)", 1U, 15U}, Refused{"=LET(x,1,X,2,x)", 1U, 15U},
        Refused{"=\"\xF0\x9F\x98\x80\"&LET(x,1,x,2,x)", 6U, 20U}, Refused{"=1+LET(a,1,LET(x,1,y,2,x,3,x))", 11U, 29U},
        Refused{"=LET(\xC3\xA4,1,\xC3\x84,2,\xC3\xA4)", 1U, 15U}, Refused{"=LET(\xEF\xBD\x98,1,x,2,x)", 1U, 15U}}) {
    std::string stored;
    parser::ParseFailure failure;
    ASSERT_EQ(eval::enter_cell_formula(wb, spellings, 0, 9, 3, r.typed, &stored, &failure), eval::EntryResult::kRefused)
        << r.typed;
    EXPECT_EQ(failure.code, parser::ParseErrorCode::LetInvalidName) << r.typed;
    EXPECT_EQ(failure.range.start, r.start) << r.typed;
    EXPECT_EQ(failure.range.end, r.end) << r.typed;
  }
  std::string stored;
  parser::ParseFailure failure;
  EXPECT_EQ(eval::enter_stored_formula(wb, spellings, "=LET(x,1,x,2,x)", &stored, &failure),
            eval::EntryResult::kRefused);
  EXPECT_EQ(failure.code, parser::ParseErrorCode::LetInvalidName);
  failure = parser::ParseFailure{};
  EXPECT_EQ(eval::enter_name_body(wb, spellings, "=LET(x,1,x,2,x)", &stored, &failure), eval::EntryResult::kRefused);
  EXPECT_EQ(failure.code, parser::ParseErrorCode::LetInvalidName);
}

// A LAMBDA declaring two parameters equal under case folding beyond ASCII or width folding is refused at entry,
// located at that LAMBDA, as Mac Excel 16.118 ja-JP leaves a cell holding 7 or =2+3 as it was on entering
// =LAMBDA(a-umlaut,A-umlaut,1)(1,2).
TEST(EntryRefusalLet, ALambdaDeclaringOneNameTwiceIsRefused) {
  Workbook wb = EntryBook();
  eval::EnteredSpellings spellings;
  for (const char* typed : {"=LAMBDA(\xC3\xA4,\xC3\x84,1)(1,2)", "=LAMBDA(\xEF\xBD\x98,x,1)(1,2)"}) {
    std::string stored;
    parser::ParseFailure failure;
    ASSERT_EQ(eval::enter_cell_formula(wb, spellings, 0, 9, 3, typed, &stored, &failure), eval::EntryResult::kRefused)
        << typed;
    EXPECT_EQ(failure.code, parser::ParseErrorCode::LambdaDuplicateParam) << typed;
    EXPECT_EQ(failure.range.start, 1U) << typed;
  }
  std::string stored;
  parser::ParseFailure failure;
  EXPECT_EQ(eval::enter_cell_formula(wb, spellings, 0, 9, 3, "=LAMBDA(\xC3\xA4,b,1)(1,2)", &stored, &failure),
            eval::EntryResult::kStored);
}

// Distinct names in one LET, and a name an inner LET binds again, are stored.
TEST(EntryRefusalLet, DistinctNamesAndAnInnerRebindingAreStored) {
  Workbook wb = EntryBook();
  eval::EnteredSpellings spellings;
  for (const char* typed : {"=LET(x,1,y,2,x+y)", "=LET(x,1,LET(x,2,x))"}) {
    std::string stored;
    parser::ParseFailure failure;
    EXPECT_EQ(eval::enter_cell_formula(wb, spellings, 0, 9, 3, typed, &stored, &failure), eval::EntryResult::kStored)
        << typed << ": " << failure.message;
  }
}

// A file keeps a LET that binds a name twice; the later binding is the one the body reads.
TEST(EntryRefusalLet, AFileKeepsANameBoundTwice) {
  constexpr std::string_view kSheet =
      "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>"
      "<row r=\"1\"><c r=\"A1\"><f>_xlfn.LET(_xlpm.x,1,_xlpm.x,2,_xlpm.x)</f></c></row></sheetData></worksheet>";
  const std::vector<std::uint8_t> bytes =
      test::BuildOoxmlPackage(test::OoxmlContentTypes(test::kXlsxWorkbookContentType), kSheet);
  auto loaded = io::read_ooxml(test::span_of(bytes));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  Workbook& wb = loaded.value().workbook;
  auto recalc = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(recalc)) << recalc.error().message();
  EXPECT_EQ(wb.sheet(0).resolve_cell_value(0U, 0U), Value::number(2.0));
  auto saved = wb.save();
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  std::string sheet;
  const ::testing::AssertionResult got_sheet =
      test::extract_part(test::span_of(saved.value()), "xl/worksheets/sheet1.xml", &sheet);
  ASSERT_TRUE(static_cast<bool>(got_sheet)) << got_sheet.message();
  EXPECT_NE(sheet.find("_xlfn.LET(_xlpm.x,1,_xlpm.x,2,_xlpm.x)"), std::string::npos) << sheet;
}

// Mac Excel 16.118 takes 9.99999999999999E+307 on entry and refuses 1.79769313486232E+308; a literal past that
// exponent is refused at entry, located at the literal, in a cell and outside one, array constants included.
TEST(EntryRefusalNumber, ALiteralPastTheEntryRangeIsRefused) {
  Workbook wb = EntryBook();
  eval::EnteredSpellings spellings;
  for (const char* typed : {"=1E+308", "=-1.5E+308", "=(1.5E+308)", "={1,1.5E+308}", "=1+1E+308"}) {
    std::string stored;
    parser::ParseFailure failure;
    ASSERT_EQ(eval::enter_cell_formula(wb, spellings, 0, 9, 3, typed, &stored, &failure), eval::EntryResult::kRefused)
        << typed;
    EXPECT_EQ(failure.code, parser::ParseErrorCode::LexerInvalidNumberLiteral) << typed;
  }
  std::string stored;
  parser::ParseFailure failure;
  ASSERT_EQ(eval::enter_cell_formula(wb, spellings, 0, 9, 3, "=1+1E+308", &stored, &failure),
            eval::EntryResult::kRefused);
  EXPECT_EQ(failure.range.start, 3U);
  EXPECT_EQ(failure.range.end, 9U);
  EXPECT_EQ(eval::enter_stored_formula(wb, spellings, "=1E+308", &stored, &failure), eval::EntryResult::kRefused);
  EXPECT_EQ(failure.code, parser::ParseErrorCode::LexerInvalidNumberLiteral);
  for (const char* typed : {"=9.99999999999999E+307", "=-9.99999999999999E+307"}) {
    ASSERT_EQ(eval::enter_cell_formula(wb, spellings, 0, 9, 3, typed, &stored, &failure), eval::EntryResult::kStored)
        << typed << " " << failure.message;
  }
}

// A stored formula keeps a finite number past the entry range, as an .xlsb formula holding 1.5E+308 opens in Mac
// Excel 16.118 with the value 1.5E+308; both signs evaluate to the number.
TEST(EntryRefusalNumber, AStoredFormulaKeepsAFiniteNumberPastTheEntryRange) {
  Workbook wb = EntryBook();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 9, 3, "=(1.5E+308)", Workbook::FormulaSource::kRendered)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 9, 4, "=-(1.5E+308)", Workbook::FormulaSource::kRendered)));
  ASSERT_TRUE(
      static_cast<bool>(wb.set_cell_formula(0, 9, 5, "=1.79769313486231E+308", Workbook::FormulaSource::kRendered)));
  auto recalc = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(recalc)) << recalc.error().message();
  ASSERT_TRUE(wb.sheet(0).resolve_cell_value(9U, 3U).is_number());
  EXPECT_DOUBLE_EQ(wb.sheet(0).resolve_cell_value(9U, 3U).as_number(), 1.5e308);
  ASSERT_TRUE(wb.sheet(0).resolve_cell_value(9U, 4U).is_number());
  EXPECT_DOUBLE_EQ(wb.sheet(0).resolve_cell_value(9U, 4U).as_number(), -1.5e308);
  ASSERT_TRUE(wb.sheet(0).resolve_cell_value(9U, 5U).is_number());
  EXPECT_DOUBLE_EQ(wb.sheet(0).resolve_cell_value(9U, 5U).as_number(), 1.79769313486231e308);
  EXPECT_EQ(wb.sheet(0).cell_at(9U, 3U)->formula_text, "=(1.5E+308)");
}

// WEBSERVICE is a built-in of Windows Excel only, so the space before its bracket is judged by the workbook's host.
TEST(EntryRefusalWhitespace, ASpaceBeforeABracketIsJudgedOnTheHostOfTheWorkbook) {
  Workbook wb = EntryBook();
  for (const ExcelHost host : {ExcelHost::kWin365, ExcelHost::kMac365}) {
    wb.set_excel_profile(ExcelProfile{host, ExcelLocale::kEnUS});
    EXPECT_TRUE(eval::refused_entry_whitespace(wb, "=ABS (A1)").has_value());
    EXPECT_TRUE(eval::refused_entry_whitespace(wb, "=ABS(\tA1)").has_value());
    EXPECT_FALSE(eval::refused_entry_whitespace(wb, "=ABS(A1)").has_value());
    EXPECT_EQ(eval::refused_entry_whitespace(wb, "=WEBSERVICE (A1)").has_value(), host == ExcelHost::kWin365);
  }
}

}  // namespace
}  // namespace formulon
