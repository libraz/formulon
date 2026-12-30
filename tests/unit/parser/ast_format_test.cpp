//
// Round-trip golden tests for `format_formula`. Each case formats a
// hand-built or parsed AST, re-parses the result, and asserts that the
// `dump_sexpr` output matches the input. The contract is structural
// equivalence — byte-stable formatting is explicitly NOT required.

#include "parser/ast_format.h"

#include <cstdint>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "external_link.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/ast_dump.h"
#include "parser/ast_format_r1c1.h"
#include "parser/formula_prefix.h"
#include "parser/parser.h"
#include "parser/reference.h"
#include "utils/arena.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace parser {
namespace {

bool BindsNoBuiltin(ExcelHost /*host*/, std::string_view /*name*/) {
  return false;
}

const StorageBuiltinCallTest kNoBuiltinCalls{&BindsNoBuiltin, ExcelHost::kWin365};

// Parses `src` and returns the dump of the resulting AST. Asserts no parse
// errors so the test fails loudly when a round-trip produces bad text.
std::string ParseDump(std::string_view src, Arena& arena) {
  Parser p(src, arena);
  AstNode* root = p.parse();
  EXPECT_TRUE(p.errors().empty()) << "unexpected parse errors for: " << src;
  EXPECT_NE(root, nullptr);
  if (root == nullptr) {
    return "<null>";
  }
  return dump_sexpr(*root);
}

// Round-trips a parsed formula: parse, format, parse again, dump. Both
// dumps must match exactly.
void ExpectRoundTripsToSame(std::string_view src) {
  Arena a1;
  Parser p1(src, a1);
  AstNode* root1 = p1.parse();
  ASSERT_NE(root1, nullptr) << "first parse failed for: " << src;
  ASSERT_TRUE(p1.errors().empty()) << "first parse errored for: " << src;
  const std::string sexpr1 = dump_sexpr(*root1);
  const std::string formatted = format_formula(*root1);

  Arena a2;
  // Re-parse: the formatter never emits a leading `=`, so do not prepend one.
  const std::string sexpr2 = ParseDump(formatted, a2);
  EXPECT_EQ(sexpr2, sexpr1) << "round-trip diverged for: " << src << "\n  formatted = " << formatted;
}

const AstNode* MakeTooDeepAst(Arena& arena) {
  AstNode* node = make_literal(arena, Value::number(1));
  for (std::uint32_t depth = 1; depth <= kMaxFormulaAstDepth; ++depth) {
    node = make_unary_op(arena, UnaryOp::Plus, node);
  }
  return node;
}

TEST(AstFormat, RejectsAstDeeperThanSharedLimit) {
  Arena arena;
  const AstNode* root = MakeTooDeepAst(arena);
  ASSERT_NE(root, nullptr);
  EXPECT_FALSE(ast_depth_within_limit(*root, kMaxFormulaAstDepth));
  EXPECT_EQ(format_formula(*root), "#REF!");
}

// ---------------------------------------------------------------------------
// Literals
// ---------------------------------------------------------------------------

TEST(AstFormat, NumberInteger) {
  ExpectRoundTripsToSame("=42");
}
TEST(AstFormat, NumberDecimal) {
  ExpectRoundTripsToSame("=3.14");
}
TEST(AstFormat, NumberZero) {
  ExpectRoundTripsToSame("=0");
}

TEST(AstFormat, BoolTrue) {
  ExpectRoundTripsToSame("=TRUE");
}
TEST(AstFormat, BoolFalse) {
  ExpectRoundTripsToSame("=FALSE");
}

TEST(AstFormat, TextEmpty) {
  ExpectRoundTripsToSame("=\"\"");
}
TEST(AstFormat, TextSimple) {
  ExpectRoundTripsToSame("=\"hello\"");
}
TEST(AstFormat, TextEscapesEmbeddedQuote) {
  ExpectRoundTripsToSame("=\"he said \"\"hi\"\"\"");
}

TEST(AstFormat, OmittedCallArgumentsRoundTripAsOmittedSlots) {
  // Blank AST literals encode omitted arguments, not empty-text literals.
  // This form is rewritten during sheet-name and structural edits, so the
  // formatter must preserve the exact argument kind through a re-parse.
  ExpectRoundTripsToSame("=VLOOKUP(A1,B:C,2,)");
  ExpectRoundTripsToSame("=IF(,1,)");
}

TEST(AstFormat, ErrorLiteralDiv0) {
  ExpectRoundTripsToSame("=#DIV/0!");
}
TEST(AstFormat, ErrorLiteralRef) {
  ExpectRoundTripsToSame("=#REF!");
}
TEST(AstFormat, ErrorLiteralName) {
  ExpectRoundTripsToSame("=#NAME?");
}

// ---------------------------------------------------------------------------
// References
// ---------------------------------------------------------------------------

TEST(AstFormat, RefBareA1) {
  ExpectRoundTripsToSame("=A1");
}
TEST(AstFormat, RefAbsoluteBoth) {
  ExpectRoundTripsToSame("=$A$1");
}
TEST(AstFormat, RefAbsoluteCol) {
  ExpectRoundTripsToSame("=$A1");
}
TEST(AstFormat, RefAbsoluteRow) {
  ExpectRoundTripsToSame("=A$1");
}
TEST(AstFormat, RefSheetQualified) {
  ExpectRoundTripsToSame("=Sheet1!A1");
}
TEST(AstFormat, RefSheetQuoted) {
  ExpectRoundTripsToSame("='Sheet 1'!A1");
}
TEST(AstFormat, RefNumericSheetQuoted) {
  ExpectRoundTripsToSame("='2026'!A1");
}
TEST(AstFormat, RefFullColumn) {
  ExpectRoundTripsToSame("=A:A");
}
TEST(AstFormat, RefFullRow) {
  ExpectRoundTripsToSame("=1:1");
}
TEST(AstFormat, RefMultiColumnFullRange) {
  ExpectRoundTripsToSame("=A:C");
}
TEST(AstFormat, RefMultiRowFullRange) {
  ExpectRoundTripsToSame("=1:3");
}
TEST(AstFormat, RefAbsoluteFullColumn) {
  ExpectRoundTripsToSame("=$A:$A");
}
TEST(AstFormat, RefAbsoluteFullRow) {
  ExpectRoundTripsToSame("=$1:$1");
}
TEST(AstFormat, RefAbsoluteMultiColumnFullRange) {
  ExpectRoundTripsToSame("=$A:$C");
}
TEST(AstFormat, RefAbsoluteMultiRowFullRange) {
  ExpectRoundTripsToSame("=$1:$3");
}
TEST(AstFormat, ThreeDSingleCell) {
  ExpectRoundTripsToSame("=SUM(Sheet1:Sheet3!A1)");
}
TEST(AstFormat, ThreeDRangeTail) {
  ExpectRoundTripsToSame("=SUM(Sheet1:Sheet3!A1:B2)");
}
TEST(AstFormat, ThreeDRangeTailQuotedSpan) {
  ExpectRoundTripsToSame("=SUM('Data:S2'!A1:B2)");
}
// A sheet name opening with a digit is only writable in quoted form -- the
// tokenizer would otherwise read the leading run as a numeric literal.
TEST(AstFormat, ThreeDSpanWithDigitLeadingSheetName) {
  ExpectRoundTripsToSame("=SUM('3S1:Daa'!A1)");
}
TEST(AstFormat, RefWithDigitLeadingSheetName) {
  ExpectRoundTripsToSame("=SUM('3S1'!A1)");
}
TEST(AstFormat, ThreeDRangeTailAbsolute) {
  ExpectRoundTripsToSame("=SUM(Sheet1:Sheet3!$A$1:$B$2)");
}

// The `:` between an unqualified name and a qualified reference is no span,
// so the qualifier prints quoted even when its sheet needs no quotes.
TEST(AstFormat, NonSpanRangeKeepsQuotedRightOperand) {
  const auto canonical = [](std::string_view src) {
    Arena arena;
    Parser p(src, arena);
    const AstNode* root = p.parse();
    EXPECT_TRUE(p.errors().empty()) << src;
    return root == nullptr ? std::string("<null>") : format_formula(*root);
  };
  EXPECT_EQ(canonical("=Data:'Mid'!A1"), "Data:'Mid'!A1");
  EXPECT_EQ(canonical("='Data':'My Sheet'!A1"), "Data:'My Sheet'!A1");
  EXPECT_EQ(canonical("='My Sheet':'Mid'!A1"), "'My Sheet':'Mid'!A1");
  EXPECT_EQ(canonical("=SUM(Data:'My Sheet'!A1:A2)"), "SUM(Data:'My Sheet'!A1:A2)");
  EXPECT_EQ(canonical("='My Sheet':Data!A1"), "'My Sheet:Data'!A1");
  EXPECT_EQ(canonical("='Data':Mid!A1"), "Data:Mid!A1");
  for (const char* src : {"=Data:'Mid'!A1", "='Data':'My Sheet'!A1", "='My Sheet':'Mid'!A1", "='It''s':'Mid'!A:A",
                          "=SUM(Data:'My Sheet'!A1:A2)"}) {
    ExpectRoundTripsToSame(src);
  }

  // A rewritten qualifier carries no quoting hint; the printer supplies the quotes.
  Arena a;
  Reference r;
  r.sheet = "Mid2";
  AstNode* range = make_range_op(a, make_name_ref(a, "Data"), make_ref(a, r), /*spliced=*/false);
  ASSERT_NE(range, nullptr);
  EXPECT_EQ(format_formula(*range), "Data:'Mid2'!A1");
  EXPECT_EQ(format_formula_storage(
                *range, [](std::string_view n) { return std::string(n); }, kNoBuiltinCalls),
            "Data:'Mid2'!A1");
  AstNode* span = make_range_op(a, make_name_ref(a, "Data"), make_ref3d(a, "Mid", "End", Reference{}), false);
  ASSERT_NE(span, nullptr);
  EXPECT_EQ(format_formula(*span), "Data:'Mid:End'!A1");
  AstNode* name = make_range_op(a, make_name_ref(a, "Data"), make_sheet_name_ref(a, "Mid", "Rate", false), false);
  ASSERT_NE(name, nullptr);
  // A qualified name after a name is the range operator, not a span: `=SUM(Sheet1:Sheet2!snm)` is stored bare.
  EXPECT_EQ(format_formula(*name), "Data:Mid!Rate");
  EXPECT_EQ(format_formula_storage(
                *name, [](std::string_view n) { return std::string(n); }, kNoBuiltinCalls),
            "Data:Mid!Rate");
  AstNode* cell = make_range_op(a, make_ref(a, Reference{}), make_sheet_name_ref(a, "Sheet2", "snm", false), false);
  ASSERT_NE(cell, nullptr);
  // `=SUM(A1:Sheet2!snm)` stores the qualified name bare after a cell.
  EXPECT_EQ(format_formula_storage(
                *cell, [](std::string_view n) { return std::string(n); }, kNoBuiltinCalls),
            "A1:Sheet2!snm");
}

// A sheet renamed to TRUE/FALSE cannot be written as source text directly
// (the unquoted spelling *is* the bug), so this builds the Reference node
// the way a rename_sheet-driven re-serialise would and checks that
// formatting it produces text that re-parses to the same reference.
TEST(AstFormat, RefWithReservedWordSheetNameQuotesAndReparses) {
  Arena a1;
  Reference r;
  r.sheet = "TRUE";
  r.col = 0;
  r.row = 0;
  AstNode* root1 = make_ref(a1, r);
  ASSERT_NE(root1, nullptr);
  const std::string formatted = format_formula(*root1);
  EXPECT_EQ(formatted, "'TRUE'!A1");

  Arena a2;
  const std::string sexpr2 = ParseDump(formatted, a2);
  EXPECT_EQ(sexpr2, "(ref 'TRUE'!A1)");
}

// A cell spelled like a function on the left of an intersection keeps parentheses before a parenthesised right
// operand, or `LOG10 (A1:B2)` would re-parse as a call.
TEST(AstFormat, FunctionShapedCellBeforeAParenthesisedIntersectionOperandKeepsParens) {
  Arena a;
  Reference log10;
  log10.col = 8508;  // LOG
  log10.row = 9;
  Reference b2;
  b2.col = 1;
  b2.row = 1;
  AstNode* rhs = make_range_op(a, make_ref(a, Reference{}), make_ref(a, b2), /*spliced=*/false);
  ASSERT_NE(rhs, nullptr);
  rhs->set_paren_depth(1);
  AstNode* root = make_intersect_op(a, make_ref(a, log10), rhs);
  ASSERT_NE(root, nullptr);
  const std::string text = format_formula(*root);
  EXPECT_EQ(text, "(LOG10) (A1:B2)");
  Arena again;
  EXPECT_EQ(ParseDump("=" + text, again), ParseDump("=(LOG10) (A1:B2)", again));
  EXPECT_NE(ParseDump("=" + text, again).find("intersect"), std::string::npos);
  // A bare right operand needs none.
  rhs->set_paren_depth(0);
  EXPECT_EQ(format_formula(*root), "LOG10 A1:B2");
}

TEST(AstFormat, NameRef) {
  ExpectRoundTripsToSame("=foo");
}

TEST(AstFormat, SheetQualifiedNameRef) {
  ExpectRoundTripsToSame("=Sheet1!Rate");
  ExpectRoundTripsToSame("='My Sheet'!Rate*2");
  ExpectRoundTripsToSame("='It''s'!Rate");
  ExpectRoundTripsToSame("=SUM(Sheet2!Rng,Rng)");
  ExpectRoundTripsToSame("=Sheet2!Fn(3)");
  ExpectRoundTripsToSame("='My Sheet'!Fn(1,A1)+1");
}

// A qualified name whose text reads as a column still needs the parens that
// keep `Sheet1!AB:CD` from folding into a whole-column range.
TEST(AstFormat, SheetQualifiedColumnLikeNameInRangeKeepsParens) {
  Arena a;
  AstNode* lhs = make_sheet_name_ref(a, "Sheet1", "AB", false);
  AstNode* rhs = make_name_ref(a, "CD");
  ASSERT_NE(lhs, nullptr);
  ASSERT_NE(rhs, nullptr);
  AstNode* range = make_range_op(a, lhs, rhs, /*spliced=*/false);
  ASSERT_NE(range, nullptr);
  EXPECT_EQ(format_formula(*range), "Sheet1!AB:(CD)");
}

TEST(AstFormat, StorageFormNeverPrefixesSheetQualifiedName) {
  Arena a;
  Parser p("=LET(Rate,2,Rate*Sheet1!Rate)", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  ASSERT_TRUE(p.errors().empty());
  const std::string stored =
      format_formula_storage(*root, [](std::string_view n) { return std::string(n); }, kNoBuiltinCalls);
  EXPECT_NE(stored.find("_xlpm.Rate*Sheet1!Rate"), std::string::npos) << stored;
}

// `Src2` and `My Sheet` are links 1 and 2.
std::uint32_t ExtensionlessBooks(const void* /*ctx*/, std::string_view path, std::string_view book) {
  if (!path.empty()) {
    return 0U;
  }
  return book == "Src2" ? 1U : book == "My Sheet" ? 2U : 0U;
}

std::string StoreWith(std::string_view src, const ExternalBookIndexer* indexer) {
  Arena a;
  Parser p(src, a);
  AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << src;
  EXPECT_TRUE(p.errors().empty()) << src;
  if (root == nullptr) {
    return "<null>";
  }
  return format_formula_storage(
      *root, [](std::string_view n) { return std::string(n); }, kNoBuiltinCalls, nullptr, indexer);
}

// The book-scope name of a book with no workbook extension keeps its
// brackets; a sheet-qualified name stays a local sheet's.
TEST(AstFormat, ExtensionlessBookScopeNameStoresTheLinkIndex) {
  const ExternalBookIndexer indexer{&ExtensionlessBooks, nullptr};
  EXPECT_EQ(StoreWith("=[Src2]!Name", &indexer), "[1]!Name");
  EXPECT_EQ(StoreWith("=[Src2]!Name+1", &indexer), "[1]!Name+1");
  EXPECT_EQ(StoreWith("='[My Sheet]'!Name", &indexer), "[2]!Name");
  EXPECT_EQ(StoreWith("=SUM([Src2]!Name,Data!Name)", &indexer), "SUM([1]!Name,Data!Name)");
  EXPECT_EQ(StoreWith("=Src2!Name", &indexer), "'Src2'!Name");
  EXPECT_EQ(StoreWith("='My Sheet'!Name", &indexer), "'My Sheet'!Name");
}

// A book-scope name of a link after a `:` stores the link index: `SUM(Sheet1:[1]!nm)`,
// `SUM(A1:[1]!nm)` and `SUM(Nope:[1]!nm)`.
TEST(AstFormat, ExtensionlessBookScopeNameAfterAColonStoresTheLinkIndex) {
  const ExternalBookIndexer indexer{&ExtensionlessBooks, nullptr};
  EXPECT_EQ(StoreWith("=SUM(Sheet1:[Src2]!Name)", &indexer), "SUM(Sheet1:[1]!Name)");
  EXPECT_EQ(StoreWith("=SUM(A1:[Src2]!Name)", &indexer), "SUM(A1:[1]!Name)");
  EXPECT_EQ(StoreWith("=SUM(Nope:[Src2]!Name)", &indexer), "SUM(Nope:[1]!Name)");
}

TEST(AstFormat, ExtensionlessBookScopeNameDisplaysBracketed) {
  EXPECT_EQ(StoreWith("=[Src2]!Name", nullptr), "[Src2]!Name");
  EXPECT_EQ(StoreWith("='[My Sheet]'!Name", nullptr), "'[My Sheet]'!Name");
  EXPECT_EQ(StoreWith("='[It''s]'!Name", nullptr), "'[It''s]'!Name");
  EXPECT_EQ(StoreWith("=Book.xlsx!Name", nullptr), "Book.xlsx!Name");
  EXPECT_EQ(StoreWith("=[0]!Name", nullptr), "[0]!Name");
  for (const char* src : {"=[Src2]!Name", "='[My Sheet]'!Name", "=SUM([Src2]!Name,1)"}) {
    ExpectRoundTripsToSame(src);
  }
}

// The workbook's indexer maps the bracketed book to its link whatever local
// sheets exist; a sheet-qualified name is never a link's.
TEST(AstFormat, ExtensionlessBookScopeThroughTheWorkbookIndexer) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Data");
  std::vector<ExternalLinkRecord> links(1);
  links[0].index = 1;
  links[0].target = "Src2";
  links[0].kind = ExternalLinkRecord::Kind::kExternalBook;
  wb.set_external_links(std::move(links));

  const ExternalBookIndexer indexer = wb.external_book_indexer();
  EXPECT_EQ(StoreWith("=[Src2]!Name", &indexer), "[1]!Name");
  EXPECT_EQ(StoreWith("=[src2]!Name", &indexer), "[1]!Name");
  EXPECT_EQ(StoreWith("=Data!Name", &indexer), "Data!Name");

  wb.add_sheet("Src2");
  EXPECT_EQ(StoreWith("=[Src2]!Name", &indexer), "[1]!Name");
  EXPECT_EQ(StoreWith("=Src2!Name", &indexer), "'Src2'!Name");
}

// A cell callee prints bare unless it would re-read as the function it is
// spelled like.
TEST(AstFormat, UnqualifiedNameCalleeKeepsItsParentheses) {
  Arena a;
  const AstNode* const args[] = {make_literal(a, Value::number(1.0))};
  const AstNode* call = make_lambda_call(a, make_name_ref(a, "Fn"), args, 1U);
  const std::string formatted = format_formula(*call);
  EXPECT_EQ(formatted, "(Fn)(1)");
  const std::string source = "=" + formatted;
  Arena b;
  Parser p(source, b);
  const AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_EQ(root->kind(), NodeKind::LambdaCall);
}

TEST(AstFormat, CellReferenceCallee) {
  ExpectRoundTripsToSame("=A1(1)");
  ExpectRoundTripsToSame("=$A$1(1)");
  ExpectRoundTripsToSame("=Sheet1!A1(1)");
  ExpectRoundTripsToSame("=Sheet1!LOG10(100)");
  ExpectRoundTripsToSame("=(LOG10)(100)");
  ExpectRoundTripsToSame("=(Fn)(1)");
  ExpectRoundTripsToSame("=((Fn))(1)(2)");
  ExpectRoundTripsToSame("=(A1:A2)(1)");
  ExpectRoundTripsToSame("=A1:A2(1)");
  ExpectRoundTripsToSame("=A1:B2:C3(1)");
  for (const char* trimmed : {"A1:.B2(1)", "A1.:B2(1)", "A1.:.B2(1)", "Sheet1!A1.:B2(1)", "(A1.:B2)(1)"}) {
    ExpectRoundTripsToSame(std::string("=") + trimmed);
    Arena arena;
    const AstNode* root = parse_strict(trimmed, arena);
    ASSERT_NE(root, nullptr) << trimmed;
    EXPECT_EQ(format_formula(*root), trimmed);
  }
  ExpectRoundTripsToSame("=(A1,B1)(1)");
  ExpectRoundTripsToSame("=(A1:B2 B1:B3)(1)");
  ExpectRoundTripsToSame("=1:1(1)");
  ExpectRoundTripsToSame("=$1:$1(1)");
  ExpectRoundTripsToSame("=B:B(1)");
  ExpectRoundTripsToSame("=Sheet1!B:B(1)");
  ExpectRoundTripsToSame("=$A$1:$B$2(1)");
  // A column pair before `(` is a whole-column callee even when a side spells a function.
  ExpectRoundTripsToSame("=LE:NA(1)");
  ExpectRoundTripsToSame("=LE:NA()");
  ExpectRoundTripsToSame("=A:ABS(1)");
  ExpectRoundTripsToSame("=NA:NA(1)");
  ExpectRoundTripsToSame("=LOG:LOG(1)");
  ExpectRoundTripsToSame("=LOG10(100)");
}

TEST(AstFormat, SelfBookNameRef) {
  ExpectRoundTripsToSame("=[0]!Rate");
  ExpectRoundTripsToSame("=SUM([0]!Rng)");
  ExpectRoundTripsToSame("=[0]!Fn(3)");
  ExpectRoundTripsToSame("=Sheet1!A10:[0]!Rng");
  ExpectRoundTripsToSame("=[0]!Rng A1:A5");
  ExpectRoundTripsToSame("=A1:A5 [0]!Rng");
  ExpectRoundTripsToSame("=SUM([0]!Rng A1:A5)");
}

TEST(AstFormat, OtherBookNameCall) {
  ExpectRoundTripsToSame("='/p/a.xla'!f(1)");
  ExpectRoundTripsToSame("=[Src2]!f(1,2)");
  ExpectRoundTripsToSame("='/p/a.xla'!f(1)(2)");
  ExpectRoundTripsToSame("=('/p/a.xla'!f)(1)");

  Arena arena;
  const AstNode* parenthesised = parse_strict("('/p/a.xla'!f)(1)", arena);
  ASSERT_NE(parenthesised, nullptr);
  EXPECT_EQ(format_formula(*parenthesised), "('/p/a.xla'!f)(1)");

  const ExternalBookIndexer indexer{&ExtensionlessBooks, nullptr};
  EXPECT_EQ(StoreWith("=[Src2]!vaporpressure(E4,G4/100)", &indexer), "[1]!vaporpressure(E4,G4/100)");
}

TEST(AstFormat, StorageFormNeverPrefixesSelfBookName) {
  Arena a;
  Parser p("=LET(Rate,2,Rate*[0]!Rate)", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  ASSERT_TRUE(p.errors().empty());
  const std::string stored =
      format_formula_storage(*root, [](std::string_view n) { return std::string(n); }, kNoBuiltinCalls);
  EXPECT_NE(stored.find("_xlpm.Rate*[0]!Rate"), std::string::npos) << stored;
}

TEST(AstFormat, SpillRef) {
  ExpectRoundTripsToSame("=A1#");
}

TEST(AstFormat, SpillRefComputedAnchor) {
  // The anchor sub-expression prints in the operand's place, so the whole
  // spelling survives a parse / format round trip.
  ExpectRoundTripsToSame("=SUM(OFFSET(A1,1,0)#)");
  ExpectRoundTripsToSame("=SUM(INDIRECT(\"A1\")#)");
  ExpectRoundTripsToSame("=Anchor#");
}

TEST(AstFormat, StructuredRefRoundTripsColumn) {
  ExpectRoundTripsToSame("=Tbl[Region]");
}
TEST(AstFormat, StructuredRefRoundTripsAt) {
  ExpectRoundTripsToSame("=Tbl[@Region]");
}
TEST(AstFormat, StructuredRefRoundTripsAll) {
  ExpectRoundTripsToSame("=Tbl[#All]");
}
TEST(AstFormat, StructuredRefRoundTripsHeaderColumn) {
  ExpectRoundTripsToSame("=Tbl[[#Headers],[Region]]");
}
TEST(AstFormat, StructuredRefRoundTripsEscapedColumnNames) {
  ExpectRoundTripsToSame("=Table1['#Items]");
  ExpectRoundTripsToSame("=Table1[Col'[x']]");
  ExpectRoundTripsToSame("=Table1[[#This Row],[Bob''s]]");
  ExpectRoundTripsToSame("=SUM(Table1['#Items],'My Sheet'!A1)");
}

// ---------------------------------------------------------------------------
// Operator precedence and associativity
// ---------------------------------------------------------------------------

TEST(AstFormat, AddMulPrecedence) {
  ExpectRoundTripsToSame("=1+2*3");
}
TEST(AstFormat, ParenthesisedAddMul) {
  ExpectRoundTripsToSame("=(1+2)*3");
}
TEST(AstFormat, PowerChain) {
  ExpectRoundTripsToSame("=2^3^4");
}
TEST(AstFormat, PowerLhsParen) {
  ExpectRoundTripsToSame("=(2+1)^3");
}
TEST(AstFormat, ConcatBindsBelowAdd) {
  ExpectRoundTripsToSame("=A1&B1+C1");
}
TEST(AstFormat, ComparisonAtBottom) {
  ExpectRoundTripsToSame("=A1+1<B1*2");
}
TEST(AstFormat, UnaryMinusBindsTighterThanMul) {
  ExpectRoundTripsToSame("=-A1*B1");
}
TEST(AstFormat, PercentPostfix) {
  ExpectRoundTripsToSame("=A1%");
}

// ---------------------------------------------------------------------------
// Range / union / intersect / implicit intersection
// ---------------------------------------------------------------------------

TEST(AstFormat, RangeOp) {
  ExpectRoundTripsToSame("=A1:B2");
}
TEST(AstFormat, RangeOpInsideSum) {
  ExpectRoundTripsToSame("=SUM(A1:B2)");
}
TEST(AstFormat, UnionInsideSum) {
  ExpectRoundTripsToSame("=SUM((A1:B2,C1:D2))");
}
// `A:C` is two bare column identifiers joined by `:`, so a `:` endpoint that
// is a defined name or a LAMBDA parameter spelled like a column has to be
// held apart from its neighbour or the pair reads back as a whole-column
// range instead of two operands.
TEST(AstFormat, RangeBetweenColumnShapedNames) {
  ExpectRoundTripsToSame("=SUM((RO):(r))");
  Arena a;
  Parser p("=SUM((RO):(r))", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_EQ(format_formula(*root), "SUM((RO):(r))");
}
TEST(AstFormat, RangeFromColumnShapedNameToCall) {
  ExpectRoundTripsToSame("=LE:(NA())");
  Arena a;
  Parser p("=LE:(NA())", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_EQ(format_formula(*root), "(LE):(NA())");
}
// Ordinary ranges and a name that is too long to be a column keep the plain
// join.
TEST(AstFormat, RangeEndpointsThatCannotFoldStayBare) {
  ExpectRoundTripsToSame("=A1:B2");
  ExpectRoundTripsToSame("=A:C");
  ExpectRoundTripsToSame("=LAMBDA(x,x:B2)");
  ExpectRoundTripsToSame("=A1:OFFSET(A1,1,1)");
}

// The whole-axis splice turns `RangeOp(A:A, C:C)` into the compact `A:C`.
// It must not fire when both endpoints sit on the same axis: `A:A` reads
// back as one whole-column reference rather than as the pair, so the pair
// the source spelled out would be lost.
TEST(AstFormat, WholeAxisPairOnOneColumnKeepsBothEndpoints) {
  ExpectRoundTripsToSame("=A:A:A:A");
  ExpectRoundTripsToSame("=$A:$A:A:A");
  ExpectRoundTripsToSame("=A:A:A:A:A:A");
  Arena a;
  Parser p("=A:A:A:A", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_EQ(format_formula(*root), "A:A:A:A");
}
TEST(AstFormat, WholeAxisPairOnOneRowKeepsBothEndpoints) {
  ExpectRoundTripsToSame("=1:1:1:1");
  ExpectRoundTripsToSame("=1:1:$1:1");
  ExpectRoundTripsToSame("=1:1:1:1:3:3");
}
// A chain whose inner pair is a single axis is where the loss became visible
// in the emitted text: the inner pair compacted to one reference, and the
// enclosing range then compacted again on the next pass.
TEST(AstFormat, ChainedWholeAxisRangeIsStable) {
  ExpectRoundTripsToSame("=h:h:h:h:e:e");
  ExpectRoundTripsToSame("=SUM(h:h:h:h:e:e)");
  Arena a;
  Parser p("=h:h:h:h:e:e", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_EQ(format_formula(*root), "H:H:H:H:E:E");
}
// Endpoints on different axes still compact, which is the whole point of the
// splice: without it these would emit `A:A:C:C` and `1:1:3:3`.
TEST(AstFormat, WholeAxisPairOnDifferentAxesStillCompacts) {
  Arena a;
  Parser cols("=A:C", a);
  AstNode* cols_root = cols.parse();
  ASSERT_NE(cols_root, nullptr);
  EXPECT_EQ(format_formula(*cols_root), "A:C");
  Parser rows("=1:3", a);
  AstNode* rows_root = rows.parse();
  ASSERT_NE(rows_root, nullptr);
  EXPECT_EQ(format_formula(*rows_root), "1:3");
  Parser sheet("=Sheet1!A:C", a);
  AstNode* sheet_root = sheet.parse();
  ASSERT_NE(sheet_root, nullptr);
  EXPECT_EQ(format_formula(*sheet_root), "Sheet1!A:C");
}
// A round trip must not re-anchor a reference: the pair `$A:$A` with `A:A`
// widens under a one-column fill, the single `$A:$A` it used to compact to
// does not.
TEST(AstFormat, WholeAxisPairKeepsPerEndpointAnchoring) {
  Arena a;
  Parser p("=$A:$A:A:A", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  const std::string text = format_formula(*root);
  Arena b;
  Parser reparse(text, b);
  AstNode* reparsed = reparse.parse();
  ASSERT_NE(reparsed, nullptr);
  ASSERT_TRUE(reparse.errors().empty());
  EXPECT_EQ(dump_sexpr(*reparsed), "(range (ref $A:$A) (ref A:A))");
}
// One whole-axis token whose halves differ only in anchoring stays a pair,
// unqualified, sheet-qualified and 3-D alike: `$A:A` is not `$A:$A`.
TEST(AstFormat, OneAxisTokenWithMixedAnchoringKeepsBothFlags) {
  for (const char* src : {"=SUM($A:A)", "=SUM(A:$A)", "=SUM($1:1)", "=SUM(1:$1)", "=SUM(Sheet2!$A:A)",
                          "=SUM(Sheet1:Sheet2!$A:A)", "=SUM(Sheet1:Sheet2!1:$1)"}) {
    ExpectRoundTripsToSame(src);
    Arena a;
    Parser p(src, a);
    AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << src;
    EXPECT_EQ("=" + format_formula(*root), src);
  }
  Arena a;
  Parser p("=$A:A", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_EQ(dump_sexpr(*root), "(range (ref $A:$A) spliced (ref A:A))");
  Parser single("=$A:$A", a);
  AstNode* single_root = single.parse();
  ASSERT_NE(single_root, nullptr);
  EXPECT_EQ(dump_sexpr(*single_root), "(ref $A:$A)");
}

TEST(AstFormat, IntersectOp) {
  ExpectRoundTripsToSame("=A1:A10 A2:A20");
  ExpectRoundTripsToSame("=Rng A1:A5");
  ExpectRoundTripsToSame("=Sheet1!Rng A1:A5");
}
// A bare cell reference on the left of an intersection formats without any
// bracketing token between it and the right operand, so the re-parse has to
// read `A1 (...)` as an intersection rather than a call.
TEST(AstFormat, IntersectOpWithBareRefLhs) {
  ExpectRoundTripsToSame("=A1 (B1:C5)");
}
TEST(AstFormat, IntersectOpWithUnionRhs) {
  ExpectRoundTripsToSame("=A1 (B1,C1)");
}
TEST(AstFormat, IntersectOpWithUnionLhs) {
  ExpectRoundTripsToSame("=(A1,B1) C1:D1");
}
// An intersection/union can itself close a `:` range: the XLSB Ptg decoder
// can already build this AST shape (PtgRange over a PtgIsect/PtgUnion
// operand), so the text parser must accept it back on reparse too.
TEST(AstFormat, RangeWithIntersectionLhs) {
  ExpectRoundTripsToSame("=(A1 B1):C3");
}
TEST(AstFormat, RangeWithIntersectionOfRangesLhs) {
  ExpectRoundTripsToSame("=(A1:B2 B1:C3):D4");
}
TEST(AstFormat, ImplicitIntersection) {
  ExpectRoundTripsToSame("=@A1");
}

// ---------------------------------------------------------------------------
// Calls
// ---------------------------------------------------------------------------

TEST(AstFormat, CallZeroArg) {
  ExpectRoundTripsToSame("=NOW()");
}
TEST(AstFormat, CallOneArg) {
  ExpectRoundTripsToSame("=ABS(-1)");
}
TEST(AstFormat, CallSeveralArgs) {
  ExpectRoundTripsToSame("=SUM(1,2,3)");
}
TEST(AstFormat, NestedCalls) {
  ExpectRoundTripsToSame("=SUM(ABS(-1),MAX(1,2))");
}

// ---------------------------------------------------------------------------
// Array literals
// ---------------------------------------------------------------------------

TEST(AstFormat, ArrayLiteralRow) {
  ExpectRoundTripsToSame("={1,2,3}");
}
TEST(AstFormat, ArrayLiteralColumn) {
  ExpectRoundTripsToSame("={1;2;3}");
}
TEST(AstFormat, ArrayLiteralMatrix) {
  ExpectRoundTripsToSame("={1,2;3,4}");
}
TEST(AstFormat, ArrayLiteralWithText) {
  ExpectRoundTripsToSame("={\"a\",\"b\";\"c\",\"d\"}");
}
// The array parser folds a leading sign into the element value, and Excel's
// array-constant grammar has no room for the parenthesisation used in
// operator slots, so a negative element must come back out with a bare sign.
TEST(AstFormat, ArrayLiteralNegativeElements) {
  ExpectRoundTripsToSame("={-1,2}");
  ExpectRoundTripsToSame("={1,-2;3,-4}");
  ExpectRoundTripsToSame("={\"a\",-1}");
}

// ---------------------------------------------------------------------------
// Lambda / let / lambda call
// ---------------------------------------------------------------------------

TEST(AstFormat, LambdaTwoParams) {
  ExpectRoundTripsToSame("=LAMBDA(x,y,x+y)");
}
TEST(AstFormat, LambdaWithOptional) {
  ExpectRoundTripsToSame("=LAMBDA(x,[y],x+y)");
}
TEST(AstFormat, LambdaZeroParams) {
  ExpectRoundTripsToSame("=LAMBDA(42)");
}

TEST(AstFormat, LetSingle) {
  ExpectRoundTripsToSame("=LET(x,1,x+2)");
}
TEST(AstFormat, LetMultiple) {
  ExpectRoundTripsToSame("=LET(x,1,y,2,x+y)");
}

TEST(AstFormat, LambdaCallImmediate) {
  ExpectRoundTripsToSame("=LAMBDA(x,x+1)(5)");
}

// ---------------------------------------------------------------------------
// Composite shapes built from factories (covers ImplicitIntersection /
// non-default StructuredRef modifiers / external refs that the parser
// cannot itself produce in source form yet).
// ---------------------------------------------------------------------------

// Modifier-aware StructuredRef factories are not directly produced by the
// parser (the parser always packs the entire bracket payload into the
// `column` slot with modifier=None). The formatter still has to emit a
// surface form for hand-built ASTs; verify the output text directly
// rather than via round-trip.
TEST(AstFormat, AstStructuredRefWithDataModifier) {
  Arena a;
  AstNode* n = make_structured_ref(a, "Tbl", "Region", StructuredRefModifier::Data);
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(format_formula(*n), "Tbl[[#Data],[Region]]");
}

TEST(AstFormat, AstStructuredRefWithTotalsModifier) {
  Arena a;
  AstNode* n = make_structured_ref(a, "Tbl", "Region", StructuredRefModifier::Totals);
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(format_formula(*n), "Tbl[[#Totals],[Region]]");
}

TEST(AstFormat, AstStructuredRefWithAtModifier) {
  Arena a;
  AstNode* n = make_structured_ref(a, "Tbl", "Region", StructuredRefModifier::At);
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(format_formula(*n), "Tbl[@Region]");
}

TEST(AstFormat, AstStructuredRefBareAllModifier) {
  Arena a;
  AstNode* n = make_structured_ref(a, "Tbl", "", StructuredRefModifier::All);
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(format_formula(*n), "Tbl[#All]");
}

// ---------------------------------------------------------------------------
// The storage emitter and the canonical emitter must not drift apart.
// ---------------------------------------------------------------------------

// Spells every function name as written. `format_formula_storage` differs
// from `format_formula` only in how it spells calls and LET / LAMBDA
// binding names, so with this speller the two must agree on any formula
// whose call names carry no storage prefix.
std::string SpellVerbatim(std::string_view name) {
  return std::string(name);
}

TEST(AstFormat, StorageFormAgreesWithCanonicalFormOnReferenceSpellings) {
  // `format_formula_storage` is reached only from the OOXML writer, so a
  // divergence here changes saved bytes while every value-level test stays
  // green: `A:A:C:C` names the same rectangle as `A:C`.
  const char* kSpellings[] = {
      "A1",      "A:A", "A:C",   "1:1",     "1:3",   "A1:C3",    "$A:$C",    "$A:A",    "A:$C",
      "A:A:A:A", "B:D", "AA:AC", "1:1:3:3", "A:C^2", "SUM(A:C)", "SUM(1:3)", "A:C B:B", "SUM(A:C,E:G)",
  };
  for (const char* src : kSpellings) {
    Arena arena;
    Parser parser(src, arena);
    AstNode* root = parser.parse();
    ASSERT_NE(root, nullptr) << src;
    ASSERT_TRUE(parser.errors().empty()) << src;
    EXPECT_EQ(format_formula_storage(*root, &SpellVerbatim, kNoBuiltinCalls), format_formula(*root))
        << "storage form diverged for: " << src;
  }
}

// LET/LAMBDA parameter names resolve case-insensitively at eval time (Excel
// folds ASCII case on name resolution), so the storage form must recognise a
// differently-cased reference to a bound parameter as in-scope and give it
// the `_xlpm.` placeholder prefix, the same as an exact-case reference.
TEST(AstFormat, LetStorageFormMatchesParameterCaseInsensitively) {
  Arena arena;
  Parser parser("=LET(x,1,X+1)", arena);
  AstNode* root = parser.parse();
  ASSERT_NE(root, nullptr);
  ASSERT_TRUE(parser.errors().empty());
  EXPECT_EQ(format_formula_storage(*root, &SpellVerbatim, kNoBuiltinCalls), "LET(_xlpm.x,1,_xlpm.X+1)");
}

TEST(AstFormat, LambdaStorageFormMatchesParameterCaseInsensitively) {
  Arena arena;
  Parser parser("=LAMBDA(x,X+1)", arena);
  AstNode* root = parser.parse();
  ASSERT_NE(root, nullptr);
  ASSERT_TRUE(parser.errors().empty());
  EXPECT_EQ(format_formula_storage(*root, &SpellVerbatim, kNoBuiltinCalls), "LAMBDA(_xlpm.x,_xlpm.X+1)");
}

// A call the caller judges a built-in stays a function call inside the scope
// of a binding of the same spelling; other calls of a bound name are the binding's.
TEST(AstFormat, StorageCallOfABuiltInInScopeIsAFunctionCall) {
  Arena arena;
  Parser parser("=LET(Abs,LAMBDA(x,x+1),f,Abs,ABS(-5)+f(1))", arena);
  AstNode* root = parser.parse();
  ASSERT_NE(root, nullptr);
  ASSERT_TRUE(parser.errors().empty());
  const StorageBuiltinCallTest is_abs{[](ExcelHost, std::string_view name) { return name == "ABS" || name == "Abs"; },
                                      ExcelHost::kWin365};
  EXPECT_EQ(format_formula_storage(*root, &SpellVerbatim, is_abs),
            "LET(_xlpm.Abs,LAMBDA(_xlpm.x,_xlpm.x+1),_xlpm.f,_xlpm.Abs,ABS(-5)+_xlpm.f(1))");
  EXPECT_EQ(format_formula_storage(*root, &SpellVerbatim, kNoBuiltinCalls),
            "LET(_xlpm.Abs,LAMBDA(_xlpm.x,_xlpm.x+1),_xlpm.f,_xlpm.Abs,_xlpm.ABS(-5)+_xlpm.f(1))");
}

// A bound name left of `:` prints bare and stores with `_xlpm.`, as Excel 365
// displays and saves it; the text reads back as the same tree.
TEST(AstFormat, BoundNameLeftOfColonPrintsBare) {
  struct Case {
    const char* src;
    const char* stored;
  };
  for (const Case& c : {Case{"=LET(LE,5,LE:LE)", "LET(_xlpm.LE,5,_xlpm.LE:_xlpm.LE)"},
                        Case{"=LET(LE,5,LE:LE(1))", "LET(_xlpm.LE,5,_xlpm.LE:_xlpm.LE(1))"},
                        Case{"=LET(B,5,B:B)", "LET(_xlpm.B,5,_xlpm.B:_xlpm.B)"},
                        Case{"=LET(B,5,B:B(1))", "LET(_xlpm.B,5,_xlpm.B:_xlpm.B(1))"},
                        Case{"=LET(LE,5,LE:B)", "LET(_xlpm.LE,5,_xlpm.LE:B)"},
                        Case{"=LET(LE,5,LE:B(1))", "LET(_xlpm.LE,5,_xlpm.LE:B(1))"}}) {
    ExpectRoundTripsToSame(c.src);
    Arena arena;
    Parser parser(c.src, arena);
    AstNode* root = parser.parse();
    ASSERT_NE(root, nullptr) << c.src;
    EXPECT_EQ("=" + format_formula(*root), c.src);
    EXPECT_EQ(format_formula_storage(*root, &SpellVerbatim, kNoBuiltinCalls), c.stored);
  }
}

const AstNode* FindKind(const AstNode& node, NodeKind kind) {
  if (node.kind() == kind) {
    return &node;
  }
  for (std::uint32_t i = 0; i < detail::ast_child_count(node); ++i) {
    if (const AstNode* hit = FindKind(detail::ast_child_at(node, i), kind)) {
      return hit;
    }
  }
  return nullptr;
}

// A bound name left of `:` before a sheet-qualified reference stays that name, the same precedence the column pair
// takes; outside the binding's scope the same text is a 3-D span. A span whose first sheet is spelled like a name in
// scope prints quoted, so the text reads back as the same tree.
TEST(AstFormat, BoundNameLeftOfColonStopsTheSheetSpan) {
  struct Case {
    const char* src;
    bool span;
  };
  for (const Case& c :
       {Case{"=LAMBDA(x,SUM(x:Sheet1!D3))", false}, Case{"=LET(x,D1,SUM(x:Sheet1!D3))", false},
        Case{"=LAMBDA(x,SUM(X:Sheet1!D3))", false}, Case{"=LAMBDA(x,SUM(x:Sheet1!D3:E4))", false},
        Case{"=LAMBDA([x],SUM(x:Sheet1!D3))", false}, Case{"=LET(x,D1,LET(y,2,SUM(x:Sheet1!D3)))", false},
        Case{"=LET(Sheet2,1,SUM(Sheet2:Sheet3!A1))", false}, Case{"=SUM(x:Sheet1!D3)", true},
        Case{"=LET(x,D1,x)+SUM(x:Sheet1!D3)", true}, Case{"=LET(x,1,SUM('x':Sheet3!A1))", true},
        Case{"=LET(x,1,SUM('x:Sheet3'!A1))", true}}) {
    Arena arena;
    Parser parser(c.src, arena);
    AstNode* root = parser.parse();
    ASSERT_NE(root, nullptr) << c.src;
    EXPECT_EQ(FindKind(*root, NodeKind::Ref3D) != nullptr, c.span) << c.src;
    if (!c.span) {
      const AstNode* range = FindKind(*root, NodeKind::RangeOp);
      ASSERT_NE(range, nullptr) << c.src;
      EXPECT_EQ(range->as_range_operand(0).kind(), NodeKind::NameRef) << c.src;
    }
    const std::string shown = "=" + format_formula(*root);
    Arena arena2;
    Parser reparse(shown, arena2);
    AstNode* again = reparse.parse();
    ASSERT_NE(again, nullptr) << shown;
    EXPECT_EQ(FindKind(*again, NodeKind::Ref3D) != nullptr, c.span) << shown;
    EXPECT_EQ("=" + format_formula(*again), shown);
  }
  Arena arena;
  Parser bound("=LAMBDA(x,SUM(x:Sheet1!D3))", arena);
  const AstNode* root = bound.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_EQ(format_formula_storage(*root, &SpellVerbatim, kNoBuiltinCalls), "LAMBDA(_xlpm.x,SUM(_xlpm.x:'Sheet1'!D3))");
  Parser span("=LET(x,1,SUM('x':Sheet3!A1))", arena);
  root = span.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_EQ("=" + format_formula(*root), "=LET(x,1,SUM('x:Sheet3'!A1))");
  EXPECT_EQ(format_formula_storage(*root, &SpellVerbatim, kNoBuiltinCalls), "LET(_xlpm.x,1,SUM('x:Sheet3'!A1))");
}

// ---------------------------------------------------------------------------
// respell_storage_over_source
// ---------------------------------------------------------------------------

// Prefixes the future functions the cases below use, as the OOXML writer's
// speller does.
std::string SpellPrefixed(std::string_view name) {
  for (const std::string_view fn : {"MINIFS", "XLOOKUP", "CONCAT", "LET", "LAMBDA", "SINGLE", "ANCHORARRAY"}) {
    if (name == fn) {
      return std::string(kFnPrefix) + std::string(name);
    }
  }
  if (name == "SORT") {
    return "_xlfn._xlws." + std::string(name);
  }
  return std::string(name);
}

// `text` without whitespace outside string literals and quoted sheet names.
std::string StripUnquotedWhitespace(std::string_view text) {
  std::string out;
  char quote = '\0';
  for (const char c : text) {
    if (quote != '\0') {
      quote = c == quote ? '\0' : quote;
    } else if (c == '"' || c == '\'') {
      quote = c;
    } else if (c == ' ' || c == '\t' || c == '\r' || c == '\n') {
      continue;
    }
    out.push_back(c);
  }
  return out;
}

void CollectImplicitIntersections(const AstNode& node, std::vector<const AstNode*>& out) {
  if (node.kind() == NodeKind::ImplicitIntersection) {
    out.push_back(&node);
  }
  any_child_node(node, [&out](const AstNode& child) {
    CollectImplicitIntersections(child, out);
    return false;
  });
}

TEST(AstFormat, RespelledStorageKeepsSourceWhitespace) {
  struct Case {
    const char* src;
    bool omit_at;          // every `@` is a legacy formula's implied one
    const char* expected;  // null: falls back to the storage form
  };
  const Case kCases[] = {
      {"MINIFS(A1:A2, A1:A2, \">0\")", false, "_xlfn.MINIFS(A1:A2, A1:A2, \">0\")"},
      {"XLOOKUP(1, A1:A3,\tB1:B3)", false, "_xlfn.XLOOKUP(1, A1:A3,\tB1:B3)"},
      {"CONCAT(\"a b\", \" @x \")", false, "_xlfn.CONCAT(\"a b\", \" @x \")"},
      {"IF(A1=1,\nMINIFS(A1:A2,A1:A2,1))", false, "IF(A1=1,\n_xlfn.MINIFS(A1:A2,A1:A2,1))"},
      {"SUM(\r\n  CONCAT(A1, XLOOKUP(1,A1:A2,B1:B2)))", false,
       "SUM(\r\n  _xlfn.CONCAT(A1, _xlfn.XLOOKUP(1,A1:A2,B1:B2)))"},
      {"SORT(A1:A3, 1, -1)", false, "_xlfn._xlws.SORT(A1:A3, 1, -1)"},
      {"MINIFS('My Sheet'!A1:A2, 'My Sheet'!A1:A2, 1)", false, "_xlfn.MINIFS('My Sheet'!A1:A2, 'My Sheet'!A1:A2, 1)"},
      {"MINIFS(A1:B2 B1:C3, A1:A2, 1)", false, "_xlfn.MINIFS(A1:B2 B1:C3, A1:A2, 1)"},
      {"LET(x, 1, x + 1)", false, "_xlfn.LET(_xlpm.x, 1, _xlpm.x + 1)"},
      // A use equal to its parameter under case and width fold is that parameter.
      {"LET(ä, 1, Ä + 1)", false, "_xlfn.LET(_xlpm.ä, 1, _xlpm.Ä + 1)"},
      {"LET(ｘ, 1, x + 1)", false, "_xlfn.LET(_xlpm.ｘ, 1, _xlpm.x + 1)"},
      {"LAMBDA(a, b,\n  a * b)(2, 3)", false, "_xlfn.LAMBDA(_xlpm.a, _xlpm.b,\n  _xlpm.a * _xlpm.b)(2, 3)"},
      {"LAMBDA(a, [b], a + b)(1, 2)", false, "_xlfn.LAMBDA(_xlpm.a, _xlop.b, _xlpm.a + _xlpm.b)(1, 2)"},
      {"@INDEX(A1:A2, MATCH(1,A1:A2,0))", true, "INDEX(A1:A2, MATCH(1,A1:A2,0))"},
      {"IF(A1, @A1:A2,\n MINIFS(A1:A2, A1:A2, 1))", true, "IF(A1, A1:A2,\n _xlfn.MINIFS(A1:A2, A1:A2, 1))"},
      {"SUM(A1, A2)", false, "SUM(A1, A2)"},
      // `_xlfn.SINGLE(...)` and `_xlfn.ANCHORARRAY(...)` are no in-place edits.
      {"@A1:A2 + 1", false, nullptr},
      {"SUM( A1# )", false, nullptr},
  };
  for (const Case& c : kCases) {
    Arena arena;
    Parser parser(c.src, arena);
    AstNode* root = parser.parse();
    ASSERT_NE(root, nullptr) << c.src;
    ASSERT_TRUE(parser.errors().empty()) << c.src;
    std::vector<const AstNode*> omitted;
    if (c.omit_at) {
      CollectImplicitIntersections(*root, omitted);
    }
    const std::string storage = format_formula_storage(*root, &SpellPrefixed, kNoBuiltinCalls, &omitted);
    const std::string respelled = respell_storage_over_source(c.src, storage);
    EXPECT_EQ(StripUnquotedWhitespace(respelled), StripUnquotedWhitespace(storage)) << c.src;
    EXPECT_EQ(respelled, c.expected != nullptr ? std::string(c.expected) : storage) << c.src;
  }
}

// An optional LAMBDA parameter is declared `_xlop.b` in storage and `[b]` in the formula bar; its uses keep `_xlpm.`.
TEST(AstFormat, OptionalLambdaParameterStoresAsXlop) {
  Arena arena;
  Parser parser("LAMBDA(a,[b],IF(ISOMITTED(b),a/2,a*b))(A5)", arena);
  AstNode* root = parser.parse();
  ASSERT_NE(root, nullptr);
  ASSERT_TRUE(parser.errors().empty());
  const std::string storage = format_formula_storage(*root, &SpellPrefixed, kNoBuiltinCalls);
  EXPECT_EQ(storage, "_xlfn.LAMBDA(_xlpm.a,_xlop.b,IF(ISOMITTED(_xlpm.b),_xlpm.a/2,_xlpm.a*_xlpm.b))(A5)");
  EXPECT_EQ(strip_storage_prefixes(storage), "LAMBDA(a,[b],IF(ISOMITTED(b),a/2,a*b))(A5)");
  EXPECT_EQ(strip_storage_prefixes("_xlfn.LAMBDA(_xlop.B1,1)"), "LAMBDA([_xlpm.B1],1)");
  EXPECT_EQ(strip_storage_prefixes("\"_xlop.b\""), "\"_xlop.b\"");
}

TEST(AstFormat, RespelledStorageFallsBackOnTokenMismatch) {
  // A respelled literal or a lexer failure is no prefix edit.
  EXPECT_EQ(respell_storage_over_source("MINIFS(A1, 1.50)", "_xlfn.MINIFS(A1,1.5)"), "_xlfn.MINIFS(A1,1.5)");
  EXPECT_EQ(respell_storage_over_source("MINIFS(\"a", "_xlfn.MINIFS(A1)"), "_xlfn.MINIFS(A1)");
  // A storage space is an intersection the source must carry too.
  EXPECT_EQ(respell_storage_over_source("MINIFS(A1:B2,B1)", "_xlfn.MINIFS(A1:B2 B1)"), "_xlfn.MINIFS(A1:B2 B1)");
}

// A called built-in's `_xludf.` is a prefix edit over the typed name, spaces kept; a genuine UDF name stays as stored.
TEST(AstFormat, RespelledStorageTakesAUdfPrefix) {
  EXPECT_EQ(respell_storage_over_source("( sum )( 1 )", "(_xludf.SUM)(1)"), "( _xludf.SUM )( 1 )");
  EXPECT_EQ(respell_storage_over_source("_xludf.FOO(1)", "_xludf.FOO(1)"), "_xludf.FOO(1)");
  EXPECT_EQ(respell_storage_over_source("( BAR )( 1 )", "(_xludf.SUM)(1)"), "(_xludf.SUM)(1)");
}

// Excel's on-disk spelling of the postfix `#` operator is a call to the
// hidden `_xlfn.ANCHORARRAY` name, not the bare `<ref>#` the formula bar
// shows. `format_formula` (the canonical/formula-bar form) must keep the
// `#` spelling; only `format_formula_storage` uses the call shape.
TEST(AstFormat, SpillRefStorageFormUsesAnchorarrayCall) {
  Arena arena;
  Parser parser("=SUM(A1#)", arena);
  AstNode* root = parser.parse();
  ASSERT_NE(root, nullptr);
  ASSERT_TRUE(parser.errors().empty());
  EXPECT_EQ(format_formula(*root), "SUM(A1#)");
  EXPECT_EQ(format_formula_storage(*root, &SpellVerbatim, kNoBuiltinCalls), "SUM(ANCHORARRAY(A1))");
}

TEST(AstFormat, SpillRefStorageFormWithComputedAnchor) {
  Arena arena;
  Parser parser("=SEQUENCE(3)#", arena);
  AstNode* root = parser.parse();
  ASSERT_NE(root, nullptr);
  ASSERT_TRUE(parser.errors().empty());
  EXPECT_EQ(format_formula_storage(*root, &SpellVerbatim, kNoBuiltinCalls), "ANCHORARRAY(SEQUENCE(3))");
}

// A spill reference is a range operand: the canonical `#` spelling and the stored `ANCHORARRAY` call map onto
// each other, with the parentheses the re-parse needs.
TEST(AstFormat, SpillOperandOfRangeCanonicalAndStorageForms) {
  struct Case {
    const char* src;
    const char* display;
    const char* storage;
  };
  const Case cases[] = {
      {"=F1#:D3", "F1#:D3", "ANCHORARRAY(F1):D3"},
      {"=SUM(D1:F3#)", "SUM(D1:F3#)", "SUM(ANCHORARRAY(D1:F3))"},
      {"=SUM(D3:(F1#))", "SUM(D3:(F1#))", "SUM(D3:(ANCHORARRAY(F1)))"},
      {"=G5:(D1:F3#)", "G5:(D1:F3#)", "G5:(ANCHORARRAY(D1:F3))"},
      {"=F1#:H1#", "F1#:H1#", "ANCHORARRAY(F1):ANCHORARRAY(H1)"},
      {"=A1:D3:F1#", "A1:D3:F1#", "A1:D3:ANCHORARRAY(F1)"},
  };
  for (const Case& c : cases) {
    Arena arena;
    Parser parser(c.src, arena);
    AstNode* root = parser.parse();
    ASSERT_NE(root, nullptr) << c.src;
    ASSERT_TRUE(parser.errors().empty()) << c.src;
    EXPECT_EQ(format_formula(*root), c.display) << c.src;
    EXPECT_EQ(format_formula_storage(*root, &SpellVerbatim, kNoBuiltinCalls), c.storage) << c.src;
    ExpectRoundTripsToSame(c.src);
  }
}

TEST(AstFormat, ParenthesisedAreaSpillKeepsItsParentheses) {
  Arena arena;
  Parser parser("=(D1:F3)#", arena);
  AstNode* root = parser.parse();
  ASSERT_NE(root, nullptr);
  ASSERT_TRUE(parser.errors().empty());
  EXPECT_EQ(format_formula(*root), "(D1:F3)#");
  ExpectRoundTripsToSame("=(D1:F3)#");
}

TEST(AstFormat, SpillOperandStorageCallsRespellAsOperators) {
  EXPECT_EQ(spell_storage_operators("=ANCHORARRAY(F1):D3"), "=F1#:D3");
  EXPECT_EQ(spell_storage_operators("=SUM(ANCHORARRAY(D1:F3))"), "=SUM(D1:F3#)");
  EXPECT_EQ(spell_storage_operators("=ANCHORARRAY(D1:F3)"), "=D1:F3#");
  // Grouping parentheses stay: `D3:F1#` would put the `#` on the area D3:F1.
  EXPECT_EQ(spell_storage_operators("=SUM(D3:(ANCHORARRAY(F1)))"), "=SUM(D3:(F1#))");
  EXPECT_EQ(spell_storage_operators("=SUM(D3:((ANCHORARRAY(F1))))"), "=SUM(D3:((F1#)))");
}

TEST(AstFormat, CollapsedSpillAnchorStorageForm) {
  struct Case {
    const char* src;
    const char* display;
    const char* storage;
  };
  const Case cases[] = {
      {"=SUM(#REF!#)", "SUM(#REF!#)", "SUM(ANCHORARRAY(#REF!))"},
      {"=SUM(Sheet3!#REF!#)", "SUM(Sheet3!#REF!#)", "SUM(ANCHORARRAY(Sheet3!#REF!))"},
      {"=#REF!#", "#REF!#", "ANCHORARRAY(#REF!)"},
      {"=#REF!D5#", "#REF!D5#", "ANCHORARRAY(#REF!)"},
  };
  for (const Case& c : cases) {
    Arena arena;
    Parser parser(c.src, arena);
    AstNode* root = parser.parse();
    ASSERT_NE(root, nullptr) << c.src;
    ASSERT_TRUE(parser.errors().empty()) << c.src;
    EXPECT_EQ(format_formula(*root), c.display) << c.src;
    EXPECT_EQ(format_formula_storage(*root, &SpellVerbatim, kNoBuiltinCalls), c.storage) << c.src;
  }
}

// ---------------------------------------------------------------------------
// `#REF!` collapse sites
// ---------------------------------------------------------------------------

// The formula bar reads back the qualifier or the dead sheet's address; the
// stored form keeps the qualifier and drops the address, as Excel stores it.
TEST(AstFormat, RefErrorSitesFormulaBarAndStoredSpellings) {
  const struct {
    const char* src;
    const char* display;
    const char* stored;
  } kCases[] = {
      {"=#REF!", "#REF!", "#REF!"},
      {"=Sheet1!#REF!", "Sheet1!#REF!", "Sheet1!#REF!"},
      {"=Sheet3!#REF!*2", "Sheet3!#REF!*2", "Sheet3!#REF!*2"},
      {"='Data 1'!#REF!", "'Data 1'!#REF!", "'Data 1'!#REF!"},
      {"='Q1'!#REF!", "'Q1'!#REF!", "'Q1'!#REF!"},
      {"='データ'!#REF!", "'データ'!#REF!", "'データ'!#REF!"},
      {"=Sheet1!#REF!A1", "Sheet1!#REF!", "Sheet1!#REF!"},
      {"=#REF!A1", "#REF!A1", "#REF!"},
      {"=#REF!$A$1", "#REF!$A$1", "#REF!"},
      {"=#ref!a1", "#REF!A1", "#REF!"},
      {"=#REF!XFD1048576", "#REF!XFD1048576", "#REF!"},
      {"=SUM(#REF!A1:A5)", "SUM(#REF!A1:A5)", "SUM(#REF!)"},
      {"=SUM(#REF!A:A)", "SUM(#REF!A:A)", "SUM(#REF!)"},
      {"=SUM(#REF!A:B)", "SUM(#REF!A:B)", "SUM(#REF!)"},
      {"=#REF!A:A", "#REF!A:A", "#REF!"},
      {"=#REF!$A:$B", "#REF!$A:$B", "#REF!"},
      {"=#REF!1:3", "#REF!1:3", "#REF!"},
      {"=SUM(#REF!1:3)", "SUM(#REF!1:3)", "SUM(#REF!)"},
      {"=#REF!$1:$1", "#REF!$1:$1", "#REF!"},
      {"=#REF!#REF!", "#REF!#REF!", "#REF!"},
      {"=IFERROR(#REF!A1,99)+5", "IFERROR(#REF!A1,99)+5", "IFERROR(#REF!,99)+5"},
  };
  for (const auto& c : kCases) {
    Arena arena;
    Parser p(c.src, arena);
    const AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << c.src;
    ASSERT_TRUE(p.errors().empty()) << c.src;
    const std::string display = format_formula(*root);
    EXPECT_EQ(display, c.display) << c.src;
    EXPECT_EQ(format_formula_storage(*root, &SpellVerbatim, kNoBuiltinCalls), c.stored) << c.src;
    Arena again;
    Parser reparse(display, again);
    const AstNode* reparsed = reparse.parse();
    ASSERT_NE(reparsed, nullptr) << display;
    ASSERT_TRUE(reparse.errors().empty()) << display;
    EXPECT_EQ(format_formula(*reparsed), display) << c.src;
  }
}

// A bare qualifier that A1 storage must quote sends the writer to the stored
// spelling, as it does for an ordinary reference.
TEST(AstFormat, QualifiedRefErrorNeedingQuotesRequotesInStorage) {
  Arena arena;
  Parser bare("=S2!#REF!", arena);
  const AstNode* bare_root = bare.parse();
  ASSERT_NE(bare_root, nullptr);
  ASSERT_TRUE(bare.errors().empty());
  EXPECT_TRUE(formula_needs_storage_spelling(*bare_root));
  EXPECT_EQ(format_formula_storage(*bare_root, &SpellVerbatim, kNoBuiltinCalls), "'S2'!#REF!");

  Parser quoted("='S2'!#REF!", arena);
  const AstNode* quoted_root = quoted.parse();
  ASSERT_NE(quoted_root, nullptr);
  EXPECT_FALSE(formula_needs_storage_spelling(*quoted_root));
}

TEST(AstFormat, WholeAxisPairIsStoredAsTheCompactSpelling) {
  // Excel stores a multi-column whole reference as `A:C`, and stores back
  // exactly what was typed. Emitting `A:A:C:C` would rewrite an everyday
  // formula on the first save.
  const char* kSpellings[] = {
      "SUM(A:C)", "COUNTA(B:D)", "SUM(1:3)", "SUM($A:$C)", "SUM($A:C)", "SUM(A:A)", "SUM(1:1)", "SUM(A:A:A:A)",
  };
  for (const char* src : kSpellings) {
    Arena arena;
    Parser parser(src, arena);
    AstNode* root = parser.parse();
    ASSERT_NE(root, nullptr) << src;
    ASSERT_TRUE(parser.errors().empty()) << src;
    const std::string stored = format_formula_storage(*root, &SpellVerbatim, kNoBuiltinCalls);
    EXPECT_EQ(stored, src) << "the stored spelling is not the one that was written";

    // And it has to be a fixpoint, or the text keeps moving on every save.
    Arena reparsed_arena;
    Parser reparser(stored, reparsed_arena);
    AstNode* reparsed = reparser.parse();
    ASSERT_NE(reparsed, nullptr) << stored;
    ASSERT_TRUE(reparser.errors().empty()) << stored;
    EXPECT_EQ(format_formula_storage(*reparsed, &SpellVerbatim, kNoBuiltinCalls), stored)
        << "storage form is not a fixpoint for: " << src;
  }
}

TEST(AstFormat, ChainedRangeOperatorIsAFormatterFixpoint) {
  // Excel stores a chained `:` verbatim, so every link has to survive the
  // round trip. A fuzz run found `h:h:h:h:e:e` formatting to `H:H:E:E` and
  // that formatting again to `H:E`: the text kept moving on each hop, so a
  // workbook's stored formula would drift away from what was written.
  const char* kSpellings[] = {
      "H:H:E:E", "A:C:E:G", "A:A:A:A", "1:1:3:3", "H:H:H:H:E:E", "A:C:E:G:I:K", "1:3:5:7",
  };
  for (const char* src : kSpellings) {
    Arena arena;
    Parser parser(src, arena);
    AstNode* root = parser.parse();
    ASSERT_NE(root, nullptr) << src;
    ASSERT_TRUE(parser.errors().empty()) << src;
    const std::string once = format_formula(*root);

    Arena second_arena;
    Parser second(once, second_arena);
    AstNode* reparsed = second.parse();
    ASSERT_NE(reparsed, nullptr) << once;
    ASSERT_TRUE(second.errors().empty()) << once;
    EXPECT_EQ(format_formula(*reparsed), once) << "formatter is not a fixpoint for: " << src;
    EXPECT_EQ(format_formula_storage(*root, &SpellVerbatim, kNoBuiltinCalls), once)
        << "storage form diverged for: " << src;
  }
}

TEST(AstFormat, StorageOperatorCallsRespellAsOperators) {
  EXPECT_EQ(spell_storage_operators("=SINGLE(A1)"), "=@A1");
  EXPECT_EQ(spell_storage_operators("=SINGLE(A1:A2)*2"), "=@A1:A2*2");
  EXPECT_EQ(spell_storage_operators("=SINGLE(A1+1)"), "=@(A1+1)");
  EXPECT_EQ(spell_storage_operators("=SINGLE((A1+1))"), "=@(A1+1)");
  EXPECT_EQ(spell_storage_operators("=SINGLE((A1:A3)+B1:B3)"), "=@((A1:A3)+B1:B3)");
  EXPECT_EQ(spell_storage_operators("=SINGLE((A1+1)*(B1+1))"), "=@((A1+1)*(B1+1))");
  EXPECT_EQ(spell_storage_operators("=SUM( single(A1:A2) , 1)"), "=SUM( @A1:A2 , 1)");
  EXPECT_EQ(spell_storage_operators("=ANCHORARRAY(A1)"), "=A1#");
  EXPECT_EQ(spell_storage_operators("=SUM(ANCHORARRAY(#REF!))"), "=SUM(#REF!#)");
  EXPECT_EQ(spell_storage_operators("=SUM(ANCHORARRAY(B2))"), "=SUM(B2#)");
  EXPECT_EQ(spell_storage_operators("=ANCHORARRAY(INDEX(A1:B2,1,1))"), "=INDEX(A1:B2,1,1)#");
  EXPECT_EQ(spell_storage_operators("=SINGLE(ANCHORARRAY(A1))"), "=@A1#");
  EXPECT_EQ(spell_storage_operators("SINGLE(SUM(A1:A5))"), "@SUM(A1:A5)");
}

TEST(AstFormat, StorageOperatorRespellingLeavesEverythingElse) {
  EXPECT_EQ(spell_storage_operators("=\"SINGLE(A1)\"&A1"), "=\"SINGLE(A1)\"&A1");
  EXPECT_EQ(spell_storage_operators("=SINGLE(A1,2)"), "=SINGLE(A1,2)");
  EXPECT_EQ(spell_storage_operators("=SUM(A1:A2)"), "=SUM(A1:A2)");
  EXPECT_EQ(spell_storage_operators("=SINGLE("), "=SINGLE(");
}

// Token offsets count UTF-16 units; the text around the rewritten call must
// come through byte for byte, including multi-byte and surrogate-pair text.
TEST(AstFormat, StorageOperatorRespellingKeepsNonAsciiTextAround) {
  EXPECT_EQ(spell_storage_operators("=\"日本\"&ANCHORARRAY(B1)"), "=\"日本\"&B1#");
  EXPECT_EQ(spell_storage_operators("=\"計\"&SINGLE(A1:A10)&\"末尾\""), "=\"計\"&@A1:A10&\"末尾\"");
  EXPECT_EQ(spell_storage_operators("=IF(B1=\"計\",1,0)+SINGLE(A1:A10)"), "=IF(B1=\"計\",1,0)+@A1:A10");
  EXPECT_EQ(spell_storage_operators("=\"😀\"&ROWS(_TRO_TRAILING(A1:A10))&\"😀\""), "=\"😀\"&ROWS(A1:.A10)&\"😀\"");
  EXPECT_EQ(spell_storage_operators("=SUM('シート 1'!A1,ANCHORARRAY('シート 1'!B1))"),
            "=SUM('シート 1'!A1,'シート 1'!B1#)");
}

// Only an anchor the parser takes before `#` is respelled; any other keeps
// the call spelling, so the result always parses.
TEST(AstFormat, StorageOperatorRespellingKeepsUnanchorableCalls) {
  for (const char* src : {"=SUM(ANCHORARRAY([Book.xlsx]Sheet1!A1))", "=ANCHORARRAY(Sheet1:Sheet2!A1)",
                          "=ANCHORARRAY(A:A)", "=ANCHORARRAY(\"日本\"&ANCHORARRAY(B1))"}) {
    const std::string out = spell_storage_operators(src);
    Arena a;
    Parser p(std::string_view(out).substr(1), a);
    ASSERT_NE(p.parse(), nullptr) << out;
    EXPECT_TRUE(p.errors().empty()) << src << " -> " << out;
  }
  EXPECT_EQ(spell_storage_operators("=SUM(ANCHORARRAY([Book.xlsx]Sheet1!A1))"),
            "=SUM(ANCHORARRAY([Book.xlsx]Sheet1!A1))");
  EXPECT_EQ(spell_storage_operators("=ANCHORARRAY(\"日本\"&ANCHORARRAY(B1))"), "=ANCHORARRAY(\"日本\"&B1#)");
}

TEST(AstFormat, WrittenParenthesesAreKept) {
  // Excel's formula2 shows the parentheses as written, redundant ones too.
  for (const char* formula : {"(WEEKDAY(TODAY()))", "((1+2))*3", "-(A1)", "((A1,B1))", "AND(A1<(WEEKDAY(TODAY())))",
                              "(A1:A2)(1)", "SUM((A1))"}) {
    Arena a;
    Parser p(formula, a);
    AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << formula;
    EXPECT_EQ(format_formula(*root), formula);
  }
}

TEST(AstFormat, BookPrefixLeadingDigit) {
  // Only this workbook's own name quotes for a leading digit; an external
  // book name in front of a name stays bare.
  EXPECT_TRUE(self_book_name_needs_quoting("1Book.xlsx"));
  EXPECT_TRUE(self_book_name_needs_quoting(".Book.xlsx"));
  EXPECT_FALSE(self_book_name_needs_quoting("Book1.xlsx"));
  Arena a;
  Parser p("'1Book.xlsx'!Name+1", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  ASSERT_TRUE(p.errors().empty());
  EXPECT_EQ(format_formula(*root), "1Book.xlsx!Name+1");
  Arena b;
  Parser q("[1Book.xlsx]Sheet1!A1", b);
  AstNode* sheet_root = q.parse();
  ASSERT_NE(sheet_root, nullptr);
  EXPECT_EQ(format_formula(*sheet_root), "[1Book.xlsx]Sheet1!A1");
}

// A name ranged with a qualified name prints as written in A1, R1C1 and storage text.
TEST(AstFormat, RangeOverNamesRoundTrips) {
  const auto identity = [](std::string_view n) { return std::string(n); };
  const struct {
    const char* src;
    const char* a1;
    const char* storage;
  } kRows[] = {
      // `=SUM(Sheet1:Sheet2!snm)`: stored as typed, the qualified name stays bare.
      {"=SUM(Sheet1:Sheet2!snm)", "SUM(Sheet1:Sheet2!snm)", "SUM(Sheet1:Sheet2!snm)"},
      // `SUM(Sheet2:Sheet1!snm)`: stored as typed.
      {"=SUM(Sheet2:Sheet1!snm)", "SUM(Sheet2:Sheet1!snm)", "SUM(Sheet2:Sheet1!snm)"},
      // `SUM(Nope:Sheet9!nm)` after the link is bound: `SUM(Nope:[1]!nm)` is not parsed here.
      // `SUM(Sheet1:[0]!nm)`, `SUM(A1:[0]!nm)`.
      {"=SUM(Sheet1:[0]!nm)", nullptr, "SUM(Sheet1:[0]!nm)"},
      {"=SUM(A1:[0]!nm)", nullptr, "SUM(A1:[0]!nm)"},
      // `SUM('My Sheet':[0]!nm)`: the unqualified name keeps its quotes before a self-book name.
      {"=SUM('My Sheet':[0]!nm)", nullptr, "SUM('My Sheet':[0]!nm)"},
      // `SUM('My Sheet':[Src2]!nm)`: and before another book's name; a bare name stays bare.
      {"=SUM('My Sheet':[Src2]!nm)", nullptr, "SUM('My Sheet':[Src2]!nm)"},
      {"=SUM(Sheet1:[Src2]!nm)", nullptr, "SUM(Sheet1:[Src2]!nm)"},
  };
  for (const auto& row : kRows) {
    Arena arena;
    Parser p(row.src, arena);
    const AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << row.src;
    ASSERT_TRUE(p.errors().empty()) << row.src;
    if (row.a1 != nullptr) {
      EXPECT_EQ(format_formula(*root), row.a1) << row.src;
      EXPECT_EQ(format_formula_r1c1(*root, 0, 0), row.a1) << row.src;
    }
    EXPECT_EQ(format_formula_storage(*root, identity, kNoBuiltinCalls), row.storage) << row.src;
  }
}

// Deleting one side of an intersection leaves `#REF!`, and the text written for it reads back.
TEST(FormatFormula, AnIntersectionWithADeletedOperandReadsBack) {
  for (const char* const text : {"SUM(A1:B5 #REF!)", "SUM(#REF! A1:B5)", "SUM(A1:B5 #REF! C1)"}) {
    Arena arena;
    const AstNode* root = parse_strict(text, arena);
    ASSERT_NE(root, nullptr) << text;
    EXPECT_EQ(format_formula(*root), text);
  }
  Arena arena;
  EXPECT_EQ(parse_strict("SUM(A1:B5 #N/A)", arena), nullptr);
}

}  // namespace
}  // namespace parser
}  // namespace formulon
