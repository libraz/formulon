//
// Happy-path golden tests for the Pratt parser. Each test parses a
// formula string and compares the S-expression dump of the resulting AST
// against an expected fixture. The dump format is the parser corpus
// contract (see `src/parser/ast_dump.h`).

#include "parser/parser.h"

#include <string>
#include <string_view>
#include <vector>

#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/ast_dump.h"
#include "parser/ast_format.h"
#include "parser/formula_prefix.h"
#include "parser/token.h"
#include "parser/tokenizer.h"
#include "utils/arena.h"

namespace formulon {
namespace parser {
namespace {

// Parses `src`, asserts a non-null root and zero errors, and returns the
// S-expression dump for comparison against an expected literal.
std::string ParseToSexpr(std::string_view src) {
  Arena a;
  Parser p(src, a);
  AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << "parse failed for: " << src;
  EXPECT_TRUE(p.errors().empty()) << "unexpected errors for: " << src;
  if (root == nullptr) {
    return "<null>";
  }
  return dump_sexpr(*root);
}

// ---------------------------------------------------------------------------
// Atoms
// ---------------------------------------------------------------------------

TEST(ParserAtoms, IntegerLiteral) {
  EXPECT_EQ(ParseToSexpr("=42"), "(num 42)");
}

TEST(ParserAtoms, NegativeInteger) {
  EXPECT_EQ(ParseToSexpr("=-7"), "(unary - (num 7))");
}

TEST(ParserAtoms, DecimalLiteral) {
  EXPECT_EQ(ParseToSexpr("=3.14"), "(num 3.14)");
}

TEST(ParserAtoms, TrailingDotLiteral) {
  // `1.` -- an empty fractional part -- is a valid Excel literal equal to 1.
  EXPECT_EQ(ParseToSexpr("=1."), "(num 1)");
  EXPECT_EQ(ParseToSexpr("=1.+2"), "(binary + (num 1) (num 2))");
}

TEST(ParserAtoms, BoolTrueUpperCase) {
  EXPECT_EQ(ParseToSexpr("=TRUE"), "(bool true)");
}

TEST(ParserAtoms, BoolTrueLowerCase) {
  EXPECT_EQ(ParseToSexpr("=true"), "(bool true)");
}

TEST(ParserAtoms, BoolFalse) {
  EXPECT_EQ(ParseToSexpr("=FALSE"), "(bool false)");
}

TEST(ParserAtoms, ErrorLiteralDiv0) {
  EXPECT_EQ(ParseToSexpr("=#DIV/0!"), "(err-lit #DIV/0!)");
}

TEST(ParserAtoms, ErrorLiteralName) {
  EXPECT_EQ(ParseToSexpr("=#NAME?"), "(err-lit #NAME?)");
}

TEST(ParserAtoms, ErrorLiteralNA) {
  EXPECT_EQ(ParseToSexpr("=#N/A"), "(err-lit #N/A)");
}

// Excel rewrites a reference through a deleted row/column/sheet as `#REF!`
// glued directly to whatever cell/range tail (`#REF!A1`, `#REF!A1:B2`) or
// preceding sheet qualifier (`Sheet1!#REF!`) survived. Each folds into a
// single `err-lit`, not `#NAME?` or a parse failure; the qualifier or tail
// is kept as the node's `RefErrorSite`, which the dump does not show.
TEST(ParserAtoms, ErrorLiteralRefWithGluedCellTail) {
  EXPECT_EQ(ParseToSexpr("=#REF!A1"), "(err-lit #REF!)");
}
TEST(ParserAtoms, ErrorLiteralRefWithGluedRangeTail) {
  EXPECT_EQ(ParseToSexpr("=SUM(#REF!A1:B2)"), "(call SUM (err-lit #REF!))");
}
TEST(ParserAtoms, ErrorLiteralRefAfterSheetQualifier) {
  EXPECT_EQ(ParseToSexpr("=Sheet1!#REF!"), "(err-lit #REF!)");
}
TEST(ParserAtoms, ErrorLiteralRefAfterSheetQualifierWithGluedCellTail) {
  EXPECT_EQ(ParseToSexpr("=Sheet1!#REF!A1"), "(err-lit #REF!)");
}
TEST(ParserAtoms, ErrorLiteralRefAfterExternalQualifier) {
  EXPECT_EQ(ParseToSexpr("=COUNTA([1]Sheet1!#REF!)"), "(call COUNTA (err-lit #REF!))");
  EXPECT_EQ(ParseToSexpr("='/x/[Book.xlsx]Data'!#REF!A1"), "(err-lit #REF!)");
}
TEST(ParserAtoms, ErrorLiteralNADoesNotConsumeGluedCellTail) {
  // The fold is specific to #REF! -- an unrelated error literal glued to a
  // reference-shaped run is not this finding's shape and stays as-is
  // (`#N/A` alone, with `A1` left for the parser to error on separately).
  Arena a;
  Parser p("=#N/AA1", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  ASSERT_EQ(root->kind(), NodeKind::ErrorLiteral);
  EXPECT_EQ(root->as_error_literal(), ErrorCode::NA);
}

// Parses `src` cleanly into `arena` and returns the root's `#REF!` site;
// null for a plain error literal or any other node.
const RefErrorSite* RefErrorSiteOf(std::string_view src, Arena& arena) {
  Parser p(src, arena);
  const AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << src;
  EXPECT_TRUE(p.errors().empty()) << src;
  if (root == nullptr || root->kind() != NodeKind::ErrorLiteral) {
    return nullptr;
  }
  EXPECT_EQ(root->as_error_literal(), ErrorCode::Ref) << src;
  return root->as_ref_error_site();
}

TEST(ParserRefErrorSite, PlainRefErrorHasNoSite) {
  Arena a;
  EXPECT_EQ(RefErrorSiteOf("=#REF!", a), nullptr);
}

TEST(ParserRefErrorSite, SheetQualifierIsKept) {
  const struct {
    const char* src;
    const char* sheet;
    bool quoted;
  } kCases[] = {
      {"=Sheet1!#REF!", "Sheet1", false},  {"='My Sheet'!#REF!", "My Sheet", true}, {"='Q1'!#REF!", "Q1", true},
      {"='データ'!#REF!", "データ", true}, {"=Sheet1!#REF!A1", "Sheet1", false},
  };
  for (const auto& c : kCases) {
    Arena a;
    const RefErrorSite* site = RefErrorSiteOf(c.src, a);
    ASSERT_NE(site, nullptr) << c.src;
    EXPECT_EQ(site->form, RefErrorSite::Form::kQualified) << c.src;
    EXPECT_EQ(site->sheet, c.sheet) << c.src;
    EXPECT_EQ(site->sheet_quoted, c.quoted) << c.src;
  }
}

TEST(ParserRefErrorSite, GluedCellTailIsADeadSheetAddress) {
  Arena a;
  const RefErrorSite* site = RefErrorSiteOf("=#REF!$A$1", a);
  ASSERT_NE(site, nullptr);
  EXPECT_EQ(site->form, RefErrorSite::Form::kDeadSheet);
  EXPECT_TRUE(site->has_address);
  EXPECT_FALSE(site->is_range);
  EXPECT_EQ(site->first.col, 0U);
  EXPECT_EQ(site->first.row, 0U);
  EXPECT_TRUE(site->first.col_abs);
  EXPECT_TRUE(site->first.row_abs);
  EXPECT_TRUE(site->first.sheet.empty());

  Arena b;
  const RefErrorSite* lower = RefErrorSiteOf("=#ref!a1", b);
  ASSERT_NE(lower, nullptr);
  EXPECT_EQ(lower->form, RefErrorSite::Form::kDeadSheet);
  EXPECT_FALSE(lower->first.col_abs);

  Arena c;
  const RefErrorSite* corner = RefErrorSiteOf("=#REF!XFD1048576", c);
  ASSERT_NE(corner, nullptr);
  EXPECT_EQ(corner->first.col, 16383U);
  EXPECT_EQ(corner->first.row, 1048575U);
}

TEST(ParserRefErrorSite, GluedRangeTailKeepsBothCorners) {
  Arena a;
  const RefErrorSite* site = RefErrorSiteOf("=#REF!A1:B2", a);
  ASSERT_NE(site, nullptr);
  EXPECT_EQ(site->form, RefErrorSite::Form::kDeadSheet);
  EXPECT_TRUE(site->is_range);
  EXPECT_EQ(site->last.col, 1U);
  EXPECT_EQ(site->last.row, 1U);
}

// A whole column or row tail decodes as the parser builds the bare token:
// one index is a single reference, two are a range.
TEST(ParserRefErrorSite, GluedWholeAxisTails) {
  Arena a;
  const RefErrorSite* col = RefErrorSiteOf("=#REF!A:A", a);
  ASSERT_NE(col, nullptr);
  EXPECT_EQ(col->form, RefErrorSite::Form::kDeadSheet);
  EXPECT_TRUE(col->first.is_full_col);
  EXPECT_FALSE(col->is_range);

  Arena b;
  const RefErrorSite* cols = RefErrorSiteOf("=#REF!$A:$B", b);
  ASSERT_NE(cols, nullptr);
  EXPECT_TRUE(cols->is_range);
  EXPECT_TRUE(cols->first.col_abs);
  EXPECT_TRUE(cols->last.is_full_col);
  EXPECT_EQ(cols->last.col, 1U);

  Arena c;
  const RefErrorSite* rows = RefErrorSiteOf("=#REF!1:3", c);
  ASSERT_NE(rows, nullptr);
  EXPECT_TRUE(rows->is_range);
  EXPECT_TRUE(rows->first.is_full_row);
  EXPECT_EQ(rows->first.row, 0U);
  EXPECT_EQ(rows->last.row, 2U);

  Arena d;
  const RefErrorSite* row = RefErrorSiteOf("=#REF!$1:$1", d);
  ASSERT_NE(row, nullptr);
  EXPECT_FALSE(row->is_range);
  EXPECT_TRUE(row->first.row_abs);

  EXPECT_EQ(ParseToSexpr("=SUM(#REF!A:A)"), "(call SUM (err-lit #REF!))");
}

TEST(ParserRefErrorSite, DoubleRefIsADeadSheetWithoutAddress) {
  Arena a;
  const RefErrorSite* site = RefErrorSiteOf("=#REF!#REF!", a);
  ASSERT_NE(site, nullptr);
  EXPECT_EQ(site->form, RefErrorSite::Form::kDeadSheet);
  EXPECT_FALSE(site->has_address);
}

// The tokenizer's error-literal run takes in digits, but only `#REF!` matches,
// so the row number of `#REF!1:3` arrives as its own Number token.
TEST(ParserRefErrorSite, RowTailIsSplitFromTheErrorLiteral) {
  Tokenizer t("#REF!1:3");
  const std::vector<Token>& tokens = t.tokens();
  ASSERT_EQ(tokens.size(), 5U);
  EXPECT_EQ(tokens[0].kind, TokenKind::ErrorLiteral);
  EXPECT_EQ(tokens[0].lexeme, "#REF!");
  EXPECT_EQ(tokens[1].kind, TokenKind::Number);
  EXPECT_EQ(tokens[1].lexeme, "1");
  EXPECT_EQ(tokens[2].kind, TokenKind::Colon);
  EXPECT_EQ(tokens[3].kind, TokenKind::Number);
  EXPECT_EQ(tokens[4].kind, TokenKind::Eof);
}

// Shapes that name no address, or a sheet span, stay unparseable.
TEST(ParserRefErrorSite, HalfTailsAndSpanQualifiersStayRejected) {
  for (const char* src : {"=#REF!A", "=#REF!1", "=#REF!XFE1", "=Sheet1:Sheet2!#REF!", "=!#REF!"}) {
    Arena a;
    Parser p(src, a);
    p.parse();
    EXPECT_FALSE(p.errors().empty()) << src;
  }
}

TEST(ParserAtoms, CellRefA1) {
  EXPECT_EQ(ParseToSexpr("=A1"), "(ref A1)");
}

TEST(ParserAtoms, CellRefAbsoluteBoth) {
  EXPECT_EQ(ParseToSexpr("=$A$1"), "(ref $A$1)");
}

TEST(ParserAtoms, CellRefAbsoluteCol) {
  EXPECT_EQ(ParseToSexpr("=$A1"), "(ref $A1)");
}

TEST(ParserAtoms, CellRefAbsoluteRow) {
  EXPECT_EQ(ParseToSexpr("=A$1"), "(ref A$1)");
}

TEST(ParserAtoms, CellRefMultiLetter) {
  EXPECT_EQ(ParseToSexpr("=AA10"), "(ref AA10)");
}

TEST(ParserAtoms, CellRefXfd1048576) {
  EXPECT_EQ(ParseToSexpr("=XFD1048576"), "(ref XFD1048576)");
}

// Mac Excel 365 enters any number of row digits as a cell while the row is
// on the grid: `=A00000001` is A1, `=A001048577` a name (#NAME?).
TEST(ParserAtoms, CellRefRowDigitsTakeLeadingZeros) {
  EXPECT_EQ(ParseToSexpr("=A00000001"), "(ref A1)");
  EXPECT_EQ(ParseToSexpr("=A0000000000000001"), "(ref A1)");
  EXPECT_EQ(ParseToSexpr("=$A$00000001"), "(ref $A$1)");
  EXPECT_EQ(ParseToSexpr("=XFD01"), "(ref XFD1)");
  EXPECT_EQ(ParseToSexpr("=A01048576"), "(ref A1048576)");
  EXPECT_EQ(ParseToSexpr("=A00000001:B02"), "(range (ref A1) (ref B2))");
  EXPECT_EQ(ParseToSexpr("=A001048577"), "(name A001048577)");
}

TEST(ParserAtoms, SheetQualifiedRef) {
  EXPECT_EQ(ParseToSexpr("=Sheet1!A1"), "(ref Sheet1!A1)");
}

TEST(ParserAtoms, SheetQualifiedRefAbsolute) {
  EXPECT_EQ(ParseToSexpr("=Sheet1!$A$1"), "(ref Sheet1!$A$1)");
}

TEST(ParserAtoms, QuotedSheetQualifiedRef) {
  EXPECT_EQ(ParseToSexpr("='Sheet 1'!A1"), "(ref 'Sheet 1'!A1)");
}

TEST(ParserAtoms, SheetQualifiedName) {
  EXPECT_EQ(ParseToSexpr("=Sheet1!MyName"), "(name Sheet1!MyName)");
  EXPECT_EQ(ParseToSexpr("='My Sheet'!MyName"), "(name 'My Sheet'!MyName)");
  EXPECT_EQ(ParseToSexpr("=Sheet1!MyName+1"), "(binary + (name Sheet1!MyName) (num 1))");
  EXPECT_EQ(ParseToSexpr("=SUM(Sheet1!Rng:B2)"), "(call SUM (range (name Sheet1!Rng) (ref B2)))");
}

// `Sheet1!Fn(args)` calls the name as seen from Sheet1's scope; the
// unqualified `Fn(args)` stays an ordinary call.
TEST(ParserAtoms, SheetQualifiedNameCall) {
  EXPECT_EQ(ParseToSexpr("=Sheet1!Fn(1,2)"), "(lambda-call (name Sheet1!Fn) (num 1) (num 2))");
  EXPECT_EQ(ParseToSexpr("='My Sheet'!Fn()"), "(lambda-call (name 'My Sheet'!Fn))");
  EXPECT_EQ(ParseToSexpr("=Sheet1!Fn(1)*2"), "(binary * (lambda-call (name Sheet1!Fn) (num 1)) (num 2))");
  EXPECT_EQ(ParseToSexpr("=Sheet1!Curry(1)(2)"), "(lambda-call (lambda-call (name Sheet1!Curry) (num 1)) (num 2))");
  EXPECT_EQ(ParseToSexpr("=Fn(1)"), "(call Fn (num 1))");
}

// A parenthesised name is a callee too: `(Fn)(1)` calls what Fn names.
TEST(ParserAtoms, ParenthesisedNameCall) {
  EXPECT_EQ(ParseToSexpr("=(Fn)(1)"), "(lambda-call (name Fn) (num 1))");
  EXPECT_EQ(ParseToSexpr("=((Fn))()"), "(lambda-call (name Fn))");
  EXPECT_EQ(ParseToSexpr("=(Curry)(1)(2)"), "(lambda-call (lambda-call (name Curry) (num 1)) (num 2))");
  EXPECT_EQ(ParseToSexpr("=(Fn)"), "(name Fn)");
}

TEST(ParserAtoms, SheetQualifiedNameCarriesScope) {
  Arena a;
  Parser p("='My Sheet'!Rate", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  ASSERT_TRUE(p.errors().empty());
  ASSERT_EQ(root->kind(), NodeKind::NameRef);
  EXPECT_EQ(root->as_name(), "Rate");
  EXPECT_EQ(root->as_name_sheet(), "My Sheet");
  EXPECT_TRUE(root->as_name_sheet_quoted());
  Parser bare("=Rate", a);
  AstNode* bare_root = bare.parse();
  ASSERT_NE(bare_root, nullptr);
  EXPECT_TRUE(bare_root->as_name_sheet().empty());
}

TEST(ParserAtoms, FullColumnRef) {
  EXPECT_EQ(ParseToSexpr("=A:A"), "(ref A:A)");
}

TEST(ParserAtoms, FullRowRef) {
  EXPECT_EQ(ParseToSexpr("=1:1"), "(ref 1:1)");
}

TEST(ParserAtoms, SheetQualifiedFullColumn) {
  EXPECT_EQ(ParseToSexpr("=Sheet1!A:A"), "(ref Sheet1!A:A)");
}

TEST(ParserAtoms, SheetQualifiedFullRow) {
  EXPECT_EQ(ParseToSexpr("=Sheet1!1:1"), "(ref Sheet1!1:1)");
}

TEST(ParserAtoms, AbsoluteFullColumnRef) {
  EXPECT_EQ(ParseToSexpr("=$A:$A"), "(ref $A:$A)");
}

TEST(ParserAtoms, AbsoluteFullRowRef) {
  EXPECT_EQ(ParseToSexpr("=$1:$1"), "(ref $1:$1)");
}

TEST(ParserAtoms, AbsoluteMultiColumnFullRange) {
  EXPECT_EQ(ParseToSexpr("=$A:$C"), "(range (ref $A:$A) spliced (ref $C:$C))");
}

TEST(ParserAtoms, AbsoluteMultiRowFullRange) {
  EXPECT_EQ(ParseToSexpr("=$1:$3"), "(range (ref $1:$1) spliced (ref $3:$3))");
}

TEST(ParserAtoms, SheetQualifiedAbsoluteMultiColumn) {
  EXPECT_EQ(ParseToSexpr("=Sheet1!$A:$C"), "(range (ref Sheet1!$A:$A) spliced (ref $C:$C))");
}

TEST(ParserAtoms, SheetQualifiedAbsoluteMultiRow) {
  EXPECT_EQ(ParseToSexpr("=Sheet1!$1:$3"), "(range (ref Sheet1!$1:$1) spliced (ref $3:$3))");
}

TEST(ParserAtoms, ThreeDSingleCell) {
  EXPECT_EQ(ParseToSexpr("=Sheet1:Sheet3!A1"), "(ref3d Sheet1:Sheet3 A1)");
}

TEST(ParserAtoms, ThreeDRangeTail) {
  EXPECT_EQ(ParseToSexpr("=Sheet1:Sheet3!A1:B2"), "(ref3d Sheet1:Sheet3 A1:B2)");
}

TEST(ParserAtoms, ThreeDRangeTailQuotedSheetSpan) {
  // A cell-ref-shaped sheet name (`S2`) forces Excel to quote the whole
  // span; the `:` inside the quotes is the sheet-range separator.
  EXPECT_EQ(ParseToSexpr("='Data:S2'!A1:B2"), "(ref3d Data:S2 A1:B2)");
}

TEST(ParserAtoms, ThreeDRangeTailAbsolute) {
  EXPECT_EQ(ParseToSexpr("=Sheet1:Sheet3!$A$1:$B$2"), "(ref3d Sheet1:Sheet3 $A$1:$B$2)");
}

TEST(ParserAtoms, ThreeDFullColumn) {
  EXPECT_EQ(ParseToSexpr("=Sheet1:Sheet3!A:A"), "(ref3d Sheet1:Sheet3 A:A)");
}

TEST(ParserAtoms, ThreeDFullRowRange) {
  EXPECT_EQ(ParseToSexpr("=Sheet1:Sheet3!1:3"), "(ref3d Sheet1:Sheet3 1:3)");
}

TEST(ParserAtoms, QuotedThreeDFullColumn) {
  EXPECT_EQ(ParseToSexpr("='First Sheet:Last Sheet'!A:A"), "(ref3d First Sheet:Last Sheet A:A)");
}

// A separately quoted second sheet is never a span: the `:` ranges the name
// `Data` with the qualified reference. A quoted first sheet before a bare
// second one, or one quoted span, is a span.
TEST(ParserSpan, RecognisesExcelSpanShapes) {
  const struct {
    const char* src;
    const char* sexpr;
  } kRows[] = {
      {"='My Sheet':Data!A1", "(ref3d My Sheet:Data A1)"},
      {"='Data':'My Sheet'!A1", "(range (name Data) (ref 'My Sheet'!A1))"},
      {"='Data':Mid!A1", "(ref3d Data:Mid A1)"},
      {"=Data:'Mid'!A1", "(range (name Data) (ref 'Mid'!A1))"},
      {"=SUM(Data:'My Sheet'!A1:A2)", "(call SUM (range (name Data) (ref 'My Sheet'!A1) (ref A2)))"},
      {"=SUM('Data:My Sheet'!A1:A2)", "(call SUM (ref3d Data:My Sheet A1:A2))"},
      {"=Data:Mid!A1", "(ref3d Data:Mid A1)"},
      {"=Data:'My Sheet'!A1", "(range (name Data) (ref 'My Sheet'!A1))"},
      {"='Data:My Sheet'!A1", "(ref3d Data:My Sheet A1)"},
      {"=SUM(Data:Mid!A1:A2)", "(call SUM (ref3d Data:Mid A1:A2))"},
      {"=SUM('Data':Mid!A1:A2)", "(call SUM (ref3d Data:Mid A1:A2))"},
  };
  for (const auto& row : kRows) {
    EXPECT_EQ(ParseToSexpr(row.src), row.sexpr) << row.src;
  }
}

// A quoted name before `:` needs a sheet-qualified reference after it;
// anything else after a quoted token without `!` stays an error.
TEST(ParserSpan, QuotedNameNeedsAQualifiedRightOperand) {
  EXPECT_EQ(ParseToSexpr("='My Sheet':'Mid'!A1"), "(range (name My Sheet) (ref 'Mid'!A1))");
  EXPECT_EQ(ParseToSexpr("='Data':'Mid'!A:A"), "(range (name Data) (ref 'Mid'!A:A))");
  EXPECT_EQ(ParseToSexpr("='Data':TRUE!A1"), "(ref3d Data:TRUE A1)");
  for (const char* src : {"='z'+1", "='Data':5", "='Data':A1", "='Data':Rate", "='Data':'Mid'", "='Data':"}) {
    Arena a;
    Parser p(src, a);
    p.parse();
    EXPECT_FALSE(p.errors().empty()) << src;
  }
}

// A bare `S1:S2!name` is the range operator over the name `S1` and the qualified name `S2!name`; a cell or axis tail
// stays a 3-D reference.
TEST(ParserSpan, ASpanBeforeANameIsARangeOperator) {
  const struct {
    const char* src;
    const char* sexpr;
  } kRows[] = {
      // `=SUM(Sheet1:Sheet2!nm)`, `=SUM(Sheet1:Sheet2!snm)` and `=ROWS(Sheet1:Sheet2!nmrng)`.
      {"=SUM(Sheet1:Sheet2!nm)", "(call SUM (range (name Sheet1) (name Sheet2!nm)))"},
      {"=SUM(Sheet1:Sheet2!snm)", "(call SUM (range (name Sheet1) (name Sheet2!snm)))"},
      {"=ROWS(Sheet1:Sheet2!nmrng)", "(call ROWS (range (name Sheet1) (name Sheet2!nmrng)))"},
      // `SUM(A1:Sheet2!nm)`, `SUM(Nope:Sheet9!nm)` and `SUM(sheet1:Sheet2!nm)`.
      {"=SUM(A1:Sheet2!nm)", "(call SUM (range (ref A1) (name Sheet2!nm)))"},
      {"=SUM(Nope:Sheet9!nm)", "(call SUM (range (name Nope) (name Sheet9!nm)))"},
      {"=SUM(sheet1:Sheet2!nm)", "(call SUM (range (name sheet1) (name Sheet2!nm)))"},
      // `SUM('My Sheet':Sheet2!nm)`, `SUM('Sheet1':Sheet2!nm)`, `SUM('Nope':Sheet2!nm)`.
      {"=SUM('My Sheet':Sheet2!nm)", "(call SUM (range (name My Sheet) (name Sheet2!nm)))"},
      {"=SUM('Sheet1':Sheet2!nm)", "(call SUM (range (name Sheet1) (name Sheet2!nm)))"},
      {"=SUM('Nope':Sheet2!nm)", "(call SUM (range (name Nope) (name Sheet2!nm)))"},
      // `SUM('Sheet1':'Sheet2'!nm)` and `SUM(Sheet1:'My Sheet'!nm)`.
      {"=SUM('Sheet1':'Sheet2'!nm)", "(call SUM (range (name Sheet1) (name 'Sheet2'!nm)))"},
      {"=SUM(Sheet1:'My Sheet'!nm)", "(call SUM (range (name Sheet1) (name 'My Sheet'!nm)))"},
      // The stored forms: `SUM(Sheet1:[0]!nm)`, `SUM('My Sheet':[0]!nm)`,
      // `SUM(A1:[0]!nm)`.
      {"=SUM(Sheet1:[0]!nm)", "(call SUM (range (name Sheet1) (external-ref [0] name nm)))"},
      {"=SUM('My Sheet':[0]!nm)", "(call SUM (range (name My Sheet) (external-ref [0] name nm)))"},
      {"=SUM(A1:[0]!nm)", "(call SUM (range (ref A1) (external-ref [0] name nm)))"},
      // `SUM('My Sheet':[Sheet9]!nm)`: a quoted name ranged with another book's name, as the bare form is.
      {"=SUM('My Sheet':[Sheet9]!nm)", "(call SUM (range (name My Sheet) (external-ref [Sheet9] name nm)))"},
      {"=SUM(Sheet1:[Sheet9]!nm)", "(call SUM (range (name Sheet1) (external-ref [Sheet9] name nm)))"},
      // `SUM(AB:CD!nm)` (a column-like pair before a name) and `SUM(A1:Sheet2!snm)`.
      {"=SUM(AB:CD!nm)", "(call SUM (range (name AB) (name CD!nm)))"},
      {"=SUM(A1:Sheet2!snm)", "(call SUM (range (ref A1) (name Sheet2!snm)))"},
      // Control: `SUM('My Sheet':Sheet2!A1)` stays a 3-D reference.
      {"=SUM('My Sheet':Sheet2!A1)", "(call SUM (ref3d My Sheet:Sheet2 A1))"},
  };
  for (const auto& row : kRows) {
    EXPECT_EQ(ParseToSexpr(row.src), row.sexpr) << row.src;
  }
}

// Excel refuses `SUM(Sheet1:TRUE!nm)` and `SUM(Sheet1:TRUE!A1.:A10)` (an empty readback);
// `TRUE!` names no sheet.
TEST(ParserSpan, ABoolSecondSheetIsRefused) {
  for (const char* src : {"=SUM(Sheet1:TRUE!nm)", "=SUM(Sheet1:TRUE!A1.:A10)"}) {
    Arena a;
    Parser p(src, a);
    p.parse();
    EXPECT_FALSE(p.errors().empty()) << src;
  }
}

// The operands span their own tokens: the quoted or bare first name, and `S2!name` from S2 to the name.
TEST(ParserSpan, ARangeOverNamesKeepsEachOperandsRange) {
  const struct {
    const char* src;
    std::uint32_t first_end;
    std::uint32_t second_start;
    std::uint32_t second_end;
  } kRows[] = {
      // `=SUM(Sheet1:Sheet2!nm)`: `Sheet1` is [5,11), `Sheet2!nm` is [12,21).
      {"=SUM(Sheet1:Sheet2!nm)", 11U, 12U, 21U},
      // `SUM('My Sheet':Sheet2!nm)`: the quoted token includes its quotes.
      {"=SUM('My Sheet':Sheet2!nm)", 15U, 16U, 25U},
      // The same shape as `SUM('My Sheet':Sheet2!nm)` with a non-BMP quoted name (two UTF-16 units).
      {"=SUM('\xF0\x9D\x92\xAE Sheet':Sheet2!nm)", 15U, 16U, 25U},
  };
  for (const auto& row : kRows) {
    Arena a;
    Parser p(row.src, a);
    const AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << row.src;
    ASSERT_TRUE(p.errors().empty()) << row.src;
    const AstNode& chain = root->as_call_arg(0);
    ASSERT_EQ(chain.kind(), NodeKind::RangeOp) << row.src;
    EXPECT_EQ(chain.as_range_operand(0).range().end, row.first_end) << row.src;
    EXPECT_EQ(chain.as_range_operand(1).range().start, row.second_start) << row.src;
    EXPECT_EQ(chain.as_range_operand(1).range().end, row.second_end) << row.src;
  }
}

TEST(ParserAtoms, FullRowOverflowDoesNotWrapToSmallRow) {
  // 2^64 + 1 == 18446744073709551617. Unguarded `std::uint64_t`
  // accumulation wraps this back to 1, so `18446744073709551617:1` used
  // to silently parse as the valid single-row ref `(ref 1:1)`. The
  // clamped digit-run decode must reject the out-of-range row instead.
  Arena a;
  Parser p("=18446744073709551617:1", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_NE(dump_sexpr(*root), "(ref 1:1)");
}

TEST(ParserAtoms, SheetQualifiedFullRowOverflowDoesNotWrapToSmallRow) {
  // Same wraparound hazard as above, through the sheet-qualified full-row
  // path (`Sheet1!<row>:<row>`).
  Arena a;
  Parser p("=Sheet1!18446744073709551617:1", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_NE(dump_sexpr(*root), "(ref Sheet1!1:1)");
}

TEST(ParserAtoms, NameRef) {
  EXPECT_EQ(ParseToSexpr("=foo"), "(name foo)");
}

TEST(ParserAtoms, NameRefMixedCase) {
  EXPECT_EQ(ParseToSexpr("=Foo_bar"), "(name Foo_bar)");
}

TEST(ParserAtoms, NameRefBackslashStart) {
  // Excel's name-manager rule accepts a letter, underscore, or backslash as
  // the first character of a defined name.
  EXPECT_EQ(ParseToSexpr("=\\foo"), "(name \\foo)");
}

// ---------------------------------------------------------------------------
// String literals
// ---------------------------------------------------------------------------

TEST(ParserStrings, PlainString) {
  EXPECT_EQ(ParseToSexpr("=\"hello\""), "(text \"hello\")");
}

TEST(ParserStrings, EmptyString) {
  EXPECT_EQ(ParseToSexpr("=\"\""), "(text \"\")");
}

TEST(ParserStrings, EscapedDoubleQuotes) {
  // Excel doubles `"` inside string literals; the tokenizer resolves the
  // escape so the payload contains a single `"`. The dumper then escapes
  // `"` as `\"` for unambiguous goldens.
  EXPECT_EQ(ParseToSexpr("=\"he said \"\"hi\"\"\""), "(text \"he said \\\"hi\\\"\")");
}

TEST(ParserStrings, ConcatTwoStrings) {
  EXPECT_EQ(ParseToSexpr("=\"a\"&\"b\""), "(binary & (text \"a\") (text \"b\"))");
}

TEST(ParserStrings, IfWithStringBranches) {
  EXPECT_EQ(ParseToSexpr("=IF(TRUE,\"yes\",\"no\")"), "(call IF (bool true) (text \"yes\") (text \"no\"))");
}

TEST(ParserStrings, LenOfString) {
  EXPECT_EQ(ParseToSexpr("=LEN(\"foo\")"), "(call LEN (text \"foo\"))");
}

// ---------------------------------------------------------------------------
// Optional leading `=` is consumed exactly once
// ---------------------------------------------------------------------------

TEST(ParserPrefix, EqualsOptional) {
  EXPECT_EQ(ParseToSexpr("1+2"), "(binary + (num 1) (num 2))");
  EXPECT_EQ(ParseToSexpr("=1+2"), "(binary + (num 1) (num 2))");
}

TEST(ParserPrefix, InternalEqualsIsComparison) {
  // Only the very first `=` is the formula prefix; `A1=B1` parses as Eq.
  EXPECT_EQ(ParseToSexpr("=A1=B1"), "(binary = (ref A1) (ref B1))");
}

// ---------------------------------------------------------------------------
// Parens
// ---------------------------------------------------------------------------

TEST(ParserParens, ParensOverridePrecedence) {
  EXPECT_EQ(ParseToSexpr("=(1+2)*3"), "(binary * (binary + (num 1) (num 2)) (num 3))");
}

TEST(ParserParens, RedundantParens) {
  EXPECT_EQ(ParseToSexpr("=((A1))"), "(ref A1)");
}

// ---------------------------------------------------------------------------
// Calls
// ---------------------------------------------------------------------------

TEST(ParserCalls, ThreeArgSum) {
  EXPECT_EQ(ParseToSexpr("=SUM(1,2,3)"), "(call SUM (num 1) (num 2) (num 3))");
}

TEST(ParserCalls, ZeroArgNow) {
  EXPECT_EQ(ParseToSexpr("=NOW()"), "(call NOW)");
}

TEST(ParserCalls, NestedIfWithRange) {
  EXPECT_EQ(ParseToSexpr("=IF(A1>0,SUM(B1:B10),0)"),
            "(call IF (binary > (ref A1) (num 0)) (call SUM (range (ref B1) (ref B10))) (num 0))");
}

TEST(ParserCalls, FunctionNameCasePreserved) {
  EXPECT_EQ(ParseToSexpr("=Sum(1)"), "(call Sum (num 1))");
}

TEST(ParserCalls, OneArg) {
  EXPECT_EQ(ParseToSexpr("=ABS(-1)"), "(call ABS (unary - (num 1)))");
}

// ---------------------------------------------------------------------------
// CellRef-to-call disambiguation
//
// Function names like `LOG10` lex as CellRef (column "LOG", row 10) because
// the tokenizer is grammar-agnostic. The parser's token-stream postprocess
// rewrites such a token to Ident when it is a function name followed by
// `(`, so it reaches the function-call dispatch path. Any other cell token
// followed by `(`, and every sheet-qualified one, is a cell invoked as a
// callee (`A1(1)`), which Excel accepts and evaluates to #REF!.
// ---------------------------------------------------------------------------

TEST(ParserCellRefCall, Log10WithArgIsCall) {
  EXPECT_EQ(ParseToSexpr("=LOG10(100)"), "(call LOG10 (num 100))");
}

TEST(ParserCellRefCall, Log10WithoutParenStaysCellRef) {
  EXPECT_EQ(ParseToSexpr("=LOG10"), "(ref LOG10)");
}

TEST(ParserCellRefCall, Log10WithSpaceBeforeParenIsCall) {
  // Whitespace is filtered before the postprocess loop, so a space between
  // the name and `(` does not block the rewrite.
  EXPECT_EQ(ParseToSexpr("=LOG10 (100)"), "(call LOG10 (num 100))");
}

TEST(ParserCellRefCall, SheetQualifiedLog10StaysCellRef) {
  // Bang-guard preserves sheet-qualified references.
  EXPECT_EQ(ParseToSexpr("=Sheet1!LOG10"), "(ref Sheet1!LOG10)");
}

TEST(ParserCellRefCall, RangeOfLog10IsRangeOfRefs) {
  // Neither side is followed by `(`, so the rewrite does not fire and both
  // operands remain CellRefs.
  EXPECT_EQ(ParseToSexpr("=LOG10:LOG10"), "(range (ref LOG10) (ref LOG10))");
}

TEST(ParserCellRefCall, Log10InArithmeticStaysCellRef) {
  EXPECT_EQ(ParseToSexpr("=LOG10+1"), "(binary + (ref LOG10) (num 1))");
}

TEST(ParserCellRefCall, Log10InsideSumArgsStaysCellRef) {
  // Inside SUM's arg list, LOG10 is not followed by `(`, so it remains a ref.
  EXPECT_EQ(ParseToSexpr("=SUM(LOG10)"), "(call SUM (ref LOG10))");
}

TEST(ParserCellRefCall, Log10EmptyCall) {
  EXPECT_EQ(ParseToSexpr("=LOG10()"), "(call LOG10)");
}

TEST(ParserCellRefCall, CellInvokedAsCallee) {
  EXPECT_EQ(ParseToSexpr("=A1(1)"), "(lambda-call (ref A1) (num 1))");
  EXPECT_EQ(ParseToSexpr("=Sheet1!A1(1)"), "(lambda-call (ref Sheet1!A1) (num 1))");
  EXPECT_EQ(ParseToSexpr("=Sheet1!LOG10(100)"), "(lambda-call (ref Sheet1!LOG10) (num 100))");
  EXPECT_EQ(ParseToSexpr("=(LOG10)(100)"), "(lambda-call (ref LOG10) (num 100))");
  EXPECT_EQ(ParseToSexpr("=(A1:A2)(1)"), "(lambda-call (range (ref A1) (ref A2)) (num 1))");
  // A cell:cell pair is one area token before the `(`, as Excel stores `C1:D2(1)`; a chain calls its last cell.
  EXPECT_EQ(ParseToSexpr("=A1:A2(1)"), "(lambda-call (range (ref A1) (ref A2)) (num 1))");
  EXPECT_EQ(ParseToSexpr("=A1:B2:C3(1)"), "(range (ref A1) (ref B2) (lambda-call (ref C3) (num 1)))");
  EXPECT_EQ(ParseToSexpr("=-A1(1)"), "(unary - (lambda-call (ref A1) (num 1)))");
  EXPECT_NE(ParseToSexpr("=(A1,B1)(1)").find("(lambda-call (union"), std::string::npos);
  EXPECT_NE(ParseToSexpr("=(A1:B2 B1:B3)(1)").find("(lambda-call (intersect"), std::string::npos);
}

// ---------------------------------------------------------------------------
// Range operator
// ---------------------------------------------------------------------------

TEST(ParserRange, BasicCellPairRange) {
  EXPECT_EQ(ParseToSexpr("=A1:B2"), "(range (ref A1) (ref B2))");
}

TEST(ParserRange, ChainedRangeIsLeftAssoc) {
  EXPECT_EQ(ParseToSexpr("=A1:B2:C3"), "(range (ref A1) (ref B2) (ref C3))");
}

TEST(ParserRange, RangeInsideSum) {
  EXPECT_EQ(ParseToSexpr("=SUM(A1:A10)"), "(call SUM (range (ref A1) (ref A10)))");
}

// A parenthesised intersection/union is itself reference-shaped and can
// close a `:` range -- the same shapes the space-intersection operand check
// already admits on both sides. The XLSB Ptg decoder can already build a
// PtgRange over a PtgIsect/PtgUnion operand with no equivalent restriction,
// so the text parser rejecting this AST on reparse would break
// format_formula's round-trip promise.
TEST(ParserRange, IntersectionEndpointIsAcceptedRangeLhs) {
  EXPECT_EQ(ParseToSexpr("=(A1 B1):C3"), "(range (intersect (ref A1) (ref B1)) (ref C3))");
}
TEST(ParserRange, IntersectionEndpointIsAcceptedRangeLhsOfIntersections) {
  EXPECT_EQ(ParseToSexpr("=(A1:B2 B1:C3):D4"),
            "(range (intersect (range (ref A1) (ref B2)) (range (ref B1) (ref C3))) (ref D4))");
}

// ---------------------------------------------------------------------------
// Space-as-intersection operator
// ---------------------------------------------------------------------------

TEST(ParserIntersect, BetweenTwoRanges) {
  EXPECT_EQ(ParseToSexpr("=A1:C3 B2:D4"), "(intersect (range (ref A1) (ref C3)) (range (ref B2) (ref D4)))");
}

TEST(ParserIntersect, ParenthesizedRightOperand) {
  EXPECT_EQ(ParseToSexpr("=SUM(A1:A3 (B1:D1))"),
            "(call SUM (intersect (range (ref A1) (ref A3)) (range (ref B1) (ref D1))))");
}

TEST(ParserIntersect, ParenthesizedBothOperands) {
  EXPECT_EQ(ParseToSexpr("=(A1:A5) (A3:C3)"), "(intersect (range (ref A1) (ref A5)) (range (ref A3) (ref C3)))");
}

TEST(ParserIntersect, QuotedSheetRightOperand) {
  EXPECT_EQ(ParseToSexpr("=A1:C3 'Sheet 2'!B1"), "(intersect (range (ref A1) (ref C3)) (ref 'Sheet 2'!B1))");
}

TEST(ParserIntersect, InsideAreasCall) {
  EXPECT_EQ(ParseToSexpr("=AREAS(A1:C3 B2:D4)"),
            "(call AREAS (intersect (range (ref A1) (ref C3)) (range (ref B2) (ref D4))))");
}

// Whitespace between non-reference operands must NOT promote to an
// intersection: `1 + 2` should still parse as plain arithmetic.
TEST(ParserIntersect, ArithmeticWithSpacesUnchanged) {
  EXPECT_EQ(ParseToSexpr("= 1 + 2"), "(binary + (num 1) (num 2))");
}

// Whitespace inside a function call's argument shouldn't be reinterpreted as
// the intersection operator -- `SUM(A1:A5)` must still produce a plain call.
TEST(ParserIntersect, FunctionCallNotAffected) {
  EXPECT_EQ(ParseToSexpr("=SUM(A1:A5)"), "(call SUM (range (ref A1) (ref A5)))");
}

// A bare cell reference in front of a spaced `(` is the left operand of the
// intersection operator, not a function name. Only a cell-shaped lexeme that
// is genuinely an Excel function name (`LOG10`) takes the call reading.
TEST(ParserIntersect, BareCellRefBeforeSpacedParenIsIntersect) {
  EXPECT_EQ(ParseToSexpr("=A1 (B1:C5)"), "(intersect (ref A1) (range (ref B1) (ref C5)))");
}

TEST(ParserIntersect, BareCellRefBeforeSpacedParenWithSingleOperand) {
  EXPECT_EQ(ParseToSexpr("=B2 (A1:C5)"), "(intersect (ref B2) (range (ref A1) (ref C5)))");
}

// A parenthesised comma list is a reference union, and a union is a legal
// intersection operand on either side.
TEST(ParserIntersect, BareCellRefBeforeSpacedUnion) {
  EXPECT_EQ(ParseToSexpr("=A1 (B1,C1)"), "(intersect (ref A1) (union (ref B1) (ref C1)))");
}

TEST(ParserIntersect, UnionLeftOperand) {
  EXPECT_EQ(ParseToSexpr("=(A1,B1) A1"), "(intersect (union (ref A1) (ref B1)) (ref A1))");
}

// The cell-shaped-name carve-out is case-insensitive and matches the whole
// lexeme, so a neighbouring cell reference is unaffected.
TEST(ParserIntersect, LowercaseLog10BeforeSpacedParenStaysCall) {
  EXPECT_EQ(ParseToSexpr("=log10 (100)"), "(call log10 (num 100))");
}

TEST(ParserIntersect, Log11BeforeSpacedParenIsIntersect) {
  EXPECT_EQ(ParseToSexpr("=LOG11 (B1:C5)"), "(intersect (ref LOG11) (range (ref B1) (ref C5)))");
}

// A trailing space before a closing paren/bracket can never start an
// intersection RHS (there is no expression left to parse), so it must
// degrade to plain layout on every path a reference can appear in: a bare
// call argument, a range endpoint, a parenthesised group, and a structured
// reference's table-name atom.
TEST(ParserIntersect, SpaceBeforeClosingParenAfterCellRefDegradesToLayout) {
  EXPECT_EQ(ParseToSexpr("=SUM(A1 )"), "(call SUM (ref A1))");
}
TEST(ParserIntersect, SpaceBeforeClosingParenAfterRangeDegradesToLayout) {
  EXPECT_EQ(ParseToSexpr("=SUM(A1:A10 )"), "(call SUM (range (ref A1) (ref A10)))");
}
TEST(ParserIntersect, SpaceBeforeClosingParenAfterParenthesisedRefDegradesToLayout) {
  EXPECT_EQ(ParseToSexpr("=(A1:B2 )"), "(range (ref A1) (ref B2))");
}
TEST(ParserIntersect, SpaceBeforeClosingParenAfterNestedCallDegradesToLayout) {
  EXPECT_EQ(ParseToSexpr("=SUM(INDEX(A:A,1) )"), "(call SUM (call INDEX (ref A:A) (num 1)))");
}
TEST(ParserIntersect, SpaceBeforeClosingParenAfterNameRefDegradesToLayout) {
  EXPECT_EQ(ParseToSexpr("=SUM(Name )"), "(call SUM (name Name))");
}

// ---------------------------------------------------------------------------
// Unary operators
// ---------------------------------------------------------------------------

TEST(ParserUnary, UnaryMinusInteger) {
  EXPECT_EQ(ParseToSexpr("=-1"), "(unary - (num 1))");
}

TEST(ParserUnary, UnaryPlusInteger) {
  EXPECT_EQ(ParseToSexpr("=+1"), "(unary + (num 1))");
}

TEST(ParserUnary, UnaryMinusOnRef) {
  EXPECT_EQ(ParseToSexpr("=-A1"), "(unary - (ref A1))");
}

TEST(ParserUnary, DoubleNegation) {
  EXPECT_EQ(ParseToSexpr("=--1"), "(unary - (unary - (num 1)))");
}

TEST(ParserUnary, PostfixPercentOnRef) {
  EXPECT_EQ(ParseToSexpr("=A1%"), "(unary % (ref A1))");
}

TEST(ParserUnary, PercentBindsTighterThanStar) {
  // `2*A1%` should parse as `2*(A1%)` (postfix `%` is tighter than `*`).
  EXPECT_EQ(ParseToSexpr("=2*A1%"), "(binary * (num 2) (unary % (ref A1)))");
}

TEST(ParserUnary, UnaryPrefixTighterThanPercent) {
  // `-2%` -> `(-2)%`: prefix unary binds tighter than postfix `%`, so the
  // postfix wraps the already-negated value.
  EXPECT_EQ(ParseToSexpr("=-2%"), "(unary % (unary - (num 2)))");
}

// ---------------------------------------------------------------------------
// Binary precedence
// ---------------------------------------------------------------------------

TEST(ParserBinary, MulBindsTighterThanAdd) {
  EXPECT_EQ(ParseToSexpr("=1+2*3"), "(binary + (num 1) (binary * (num 2) (num 3)))");
}

TEST(ParserBinary, AddIsLeftAssoc) {
  EXPECT_EQ(ParseToSexpr("=1+2+3"), "(binary + (num 1) (num 2) + (num 3))");
}

TEST(ParserBinary, PowIsLeftAssoc) {
  // Excel 365 evaluates a chain of `^` left-to-right: `2^3^4` is `(2^3)^4`,
  // not `2^(3^4)` (the latter is the mathematical / most-languages
  // convention, but not Excel's).
  EXPECT_EQ(ParseToSexpr("=2^3^4"), "(binary ^ (num 2) (num 3) ^ (num 4))");
}

TEST(ParserBinary, ComparisonChainsLeftAssoc) {
  EXPECT_EQ(ParseToSexpr("=1<2=TRUE"), "(binary < (num 1) (num 2) = (bool true))");
}

TEST(ParserBinary, ConcatRefs) {
  EXPECT_EQ(ParseToSexpr("=A1&B1"), "(binary & (ref A1) (ref B1))");
}

TEST(ParserBinary, AllSixComparisons) {
  EXPECT_EQ(ParseToSexpr("=1=2"), "(binary = (num 1) (num 2))");
  EXPECT_EQ(ParseToSexpr("=1<>2"), "(binary <> (num 1) (num 2))");
  EXPECT_EQ(ParseToSexpr("=1<2"), "(binary < (num 1) (num 2))");
  EXPECT_EQ(ParseToSexpr("=1<=2"), "(binary <= (num 1) (num 2))");
  EXPECT_EQ(ParseToSexpr("=1>2"), "(binary > (num 1) (num 2))");
  EXPECT_EQ(ParseToSexpr("=1>=2"), "(binary >= (num 1) (num 2))");
}

TEST(ParserBinary, CompareTighterThanConcat) {
  // `&` (bp 20) binds tighter than `=` (bp 10): so `A1&B1=C1` parses as
  // `(A1&B1)=C1`.
  EXPECT_EQ(ParseToSexpr("=A1&B1=C1"), "(binary = (binary & (ref A1) (ref B1)) (ref C1))");
}

TEST(ParserBinary, RangeBindsTighterThanArith) {
  EXPECT_EQ(ParseToSexpr("=A1:B2+C1"), "(binary + (range (ref A1) (ref B2)) (ref C1))");
}

// ---------------------------------------------------------------------------
// Implicit intersection
// ---------------------------------------------------------------------------

TEST(ParserAt, AtPrefixOnRef) {
  EXPECT_EQ(ParseToSexpr("=@A1"), "(at (ref A1))");
}

TEST(ParserAt, AtBindsTighterThanArithmetic) {
  // `@` binds to the reference, then the intersected scalar participates in
  // arithmetic: `=@A1+B1` is `(@A1)+B1`, matching Mac Excel 365.
  EXPECT_EQ(ParseToSexpr("=@A1+B1"), "(binary + (at (ref A1)) (ref B1))");
}

TEST(ParserAt, AtBindsRangeBeforeMultiply) {
  // `=@D3:D5*2` is `(@D3:D5)*2`: `@` first binds the whole range, then the
  // intersected scalar is multiplied.
  EXPECT_EQ(ParseToSexpr("=@D3:D5*2"), "(binary * (at (range (ref D3) (ref D5))) (num 2))");
}

TEST(ParserAt, AtBindsRange) {
  // `@` absorbs the range operator so `=@A1:A5` is `@(A1:A5)`.
  EXPECT_EQ(ParseToSexpr("=@A1:A5"), "(at (range (ref A1) (ref A5)))");
}

TEST(ParserAt, AtBeforeCall) {
  EXPECT_EQ(ParseToSexpr("=@SUM(A1:A10)"), "(at (call SUM (range (ref A1) (ref A10))))");
}

// ---------------------------------------------------------------------------
// Array literals
// ---------------------------------------------------------------------------

TEST(ParserArray, TwoByTwo) {
  EXPECT_EQ(ParseToSexpr("={1,2;3,4}"), "(array 2 2 (num 1) (num 2) (num 3) (num 4))");
}

TEST(ParserArray, OneByThree) {
  EXPECT_EQ(ParseToSexpr("={1,2,3}"), "(array 1 3 (num 1) (num 2) (num 3))");
}

TEST(ParserArray, ThreeByOne) {
  EXPECT_EQ(ParseToSexpr("={1;2;3}"), "(array 3 1 (num 1) (num 2) (num 3))");
}

TEST(ParserArray, BoolElements) {
  EXPECT_EQ(ParseToSexpr("={TRUE,FALSE}"), "(array 1 2 (bool true) (bool false))");
}

TEST(ParserArray, ErrorElement) {
  EXPECT_EQ(ParseToSexpr("={#DIV/0!}"), "(array 1 1 (err-lit #DIV/0!))");
}

TEST(ParserArray, UnaryMinusInElement) {
  EXPECT_EQ(ParseToSexpr("={-1,2}"), "(array 1 2 (num -1) (num 2))");
}

TEST(ParserArray, AcceptsString) {
  // Excel allows mixed scalar types inside `{...}`; downstream functions
  // (e.g. SMALL/LARGE) decide whether to ignore non-numeric elements.
  EXPECT_EQ(ParseToSexpr("={1,\"abc\",2}"), "(array 1 3 (num 1) (text \"abc\") (num 2))");
}

TEST(ParserArray, AcceptsAllTextRow) {
  EXPECT_EQ(ParseToSexpr("={\"a\",\"b\",\"c\"}"), "(array 1 3 (text \"a\") (text \"b\") (text \"c\"))");
}

// ---------------------------------------------------------------------------
// Composite formulas
// ---------------------------------------------------------------------------

TEST(ParserComposite, SumOverCount) {
  EXPECT_EQ(ParseToSexpr("=SUM(A1:A10)/COUNT(A1:A10)"),
            "(binary / (call SUM (range (ref A1) (ref A10))) (call COUNT (range (ref A1) (ref A10))))");
}

TEST(ParserComposite, IfWithSqrt) {
  EXPECT_EQ(ParseToSexpr("=IF(A1>=0, SQRT(A1), -SQRT(-A1))"),
            "(call IF (binary >= (ref A1) (num 0)) (call SQRT (ref A1)) "
            "(unary - (call SQRT (unary - (ref A1)))))");
}

TEST(ParserComposite, RoundExpression) {
  EXPECT_EQ(ParseToSexpr("=ROUND((A1+B1)*C1, 2)"),
            "(call ROUND (binary * (binary + (ref A1) (ref B1)) (ref C1)) (num 2))");
}

// A name may end in `?` (Excel's dialog form); it parses as any other name.
TEST(ParserComposite, DialogFormNames) {
  EXPECT_EQ(ParseToSexpr("=ABS?(1)"), "(call ABS? (num 1))");
  EXPECT_EQ(ParseToSexpr("=Zzq?\?()"), "(call Zzq?\?)");
  EXPECT_EQ(ParseToSexpr("=Zzq?"), "(name Zzq?)");
}

TEST(ParserComposite, NestedFunctions) {
  EXPECT_EQ(ParseToSexpr("=MAX(MIN(A1,B1),C1)"), "(call MAX (call MIN (ref A1) (ref B1)) (ref C1))");
}

// Knows XLOOKUP and FILTER only, standing in for `io::has_storage_prefix`.
bool KnownForTest(std::string_view name) {
  return name == "XLOOKUP" || name == "FILTER";
}

// Excel keeps `_xlfn.` on a name it does not know (`=_xlfn.FOOBAR(1)` in the
// formula bar and the file), so only a classified name loses the prefix;
// `_xlpm.` always goes.
TEST(StoragePrefix, ClassifierKeepsThePrefixOfAnUnknownName) {
  EXPECT_EQ(strip_storage_prefixes("=_xlfn.XLOOKUP(1,_xlfn.FOOBAR(2),_xlfn._xlws.FILTER(A1:A2,1))", &KnownForTest),
            "=XLOOKUP(1,_xlfn.FOOBAR(2),FILTER(A1:A2,1))");
  EXPECT_EQ(strip_storage_prefixes("=_xlfn.LAMBDA(_xlpm.x,_xlpm.x)", &KnownForTest), "=_xlfn.LAMBDA(x,x)");
  EXPECT_EQ(strip_storage_prefixes("=_xlfn.FOOBAR(1)"), "=FOOBAR(1)");
}

// A dialog-form name `X?` is a different name from `X`: `_xlfn.XLOOKUP?(1)` and
// `_xlfn._xlws.FILTER?(1)` keep their prefixes, as Excel keeps them in the file.
TEST(StoragePrefix, DialogFormNameKeepsItsPrefix) {
  EXPECT_EQ(strip_storage_prefixes("=_xlfn.XLOOKUP?(1)+_xlfn._xlws.FILTER?(1)", &KnownForTest),
            "=_xlfn.XLOOKUP?(1)+_xlfn._xlws.FILTER?(1)");
  EXPECT_EQ(strip_storage_prefixes("=_xlfn.LET(_xlpm.x?,1,_xlpm.x?)", &KnownForTest), "=_xlfn.LET(x?,1,x?)");
}

// ---------------------------------------------------------------------------
// Defined-name bodies: a top-level comma is the reference union
// ---------------------------------------------------------------------------

// The dump of `src` parsed as a name body, or "<error>" when it fails.
std::string NameBodySexpr(std::string_view src, ParserOptions opts = name_body_options()) {
  Arena a;
  Parser p(src, a, opts);
  AstNode* root = p.parse();
  if (root == nullptr || !p.errors().empty()) {
    return "<error>";
  }
  return dump_sexpr(*root);
}

TEST(ParserNameBody, TopLevelCommaIsTheUnionOfTheParenthesisedForm) {
  EXPECT_EQ(NameBodySexpr("Sheet1!$A$1,Sheet1!$B$1,Sheet1!$A$2"),
            ParseToSexpr("=(Sheet1!$A$1,Sheet1!$B$1,Sheet1!$A$2)"));
  EXPECT_EQ(NameBodySexpr("A1,B1"), "(union (ref A1) (ref B1))");
}

TEST(ParserNameBody, IntersectionBindsTighterThanUnion) {
  EXPECT_EQ(NameBodySexpr("A1:B2 B1:B3,A1"), ParseToSexpr("=(A1:B2 B1:B3,A1)"));
}

TEST(ParserNameBody, CommasInsideCallsAndArraysStaySeparators) {
  EXPECT_EQ(NameBodySexpr("SUM(A1,B1)"), ParseToSexpr("=SUM(A1,B1)"));
  EXPECT_EQ(NameBodySexpr("{1,2}"), ParseToSexpr("={1,2}"));
  EXPECT_EQ(NameBodySexpr("(A1,B1)"), ParseToSexpr("=(A1,B1)"));
}

TEST(ParserNameBody, EmptyOperandsAreErrors) {
  for (const char* src : {",A1", "A1,", "A1,,B1"}) {
    EXPECT_EQ(NameBodySexpr(src), "<error>") << src;
  }
}

TEST(ParserNameBody, CellFormulasKeepRefusingTheTopLevelComma) {
  EXPECT_EQ(NameBodySexpr("A1,B1", ParserOptions{}), "<error>");
}

TEST(ParserNameBody, BareUnionPrintsBareAndWrittenParenthesesStay) {
  for (const char* src : {"Sheet1!$A$1,Sheet1!$B$1", "(Sheet1!$A$1,Sheet1!$B$1)", "SUM((A1,B1))", "A1:B2 B1:B3,A1"}) {
    Arena a;
    Parser p(src, a, name_body_options());
    AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << src;
    ASSERT_TRUE(p.errors().empty()) << src;
    EXPECT_EQ(format_formula(*root), src);
  }
}

}  // namespace
}  // namespace parser
}  // namespace formulon
