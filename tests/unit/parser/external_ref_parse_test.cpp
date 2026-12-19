//
// Cross-workbook references as the formula bar spells them: which spellings
// parse, the AST they build, and their A1 / R1C1 / storage display, checked
// against Mac Excel 365 ja-JP entry and display.
//
// Pairwise model for `PairwiseEntryAndDisplay` (every pair of levels across
// the three factors appears):
//   book  : the bare-safe book names (letters, leading digit, dots,
//           underscore, Japanese, fullwidth, no extension, cell- and
//           bool-shaped) and one name per forbidden character
//           (space - ( & + , $ # % @ ~ = ; ^ { !)                    (26)
//   form  : cell, area, whole column, 3-D, book-scope name, path       (6)
//   quote : bare, quoted                                              (2)
// Rows are book x form, with quote level `(book + form) % 2`; each book and
// each form then meets both quote levels, so the 156 rows cover every pair.

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>

#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/ast_dump.h"
#include "parser/ast_format.h"
#include "parser/ast_format_r1c1.h"
#include "parser/parser.h"
#include "utils/arena.h"

namespace formulon {
namespace parser {
namespace {

bool BindsNoBuiltin(ExcelHost /*host*/, std::string_view /*name*/) {
  return false;
}

const StorageBuiltinCallTest kNoBuiltinCalls{&BindsNoBuiltin, ExcelHost::kWin365};

constexpr std::string_view kSafeBooks[] = {"Book.xlsx",
                                           "2024.xlsx",
                                           "1.xlsx",
                                           "a.b.c.xlsx",
                                           "my_book.xlsx",
                                           "\xE5\xA3\xB2\xE4\xB8\x8A.xlsx",  // 売上.xlsx
                                           "\xEF\xBD\x81\xEF\xBD\x82.xlsx",  // ａｂ.xlsx
                                           "Book",
                                           "A1.xlsx",
                                           "TRUE.xlsx"};
constexpr std::string_view kForbiddenBooks[] = {"a b.xlsx", "a-b.xlsx", "a(b.xlsx", "a&b.xlsx", "a+b.xlsx", "a,b.xlsx",
                                                "a$b.xlsx", "a#b.xlsx", "a%b.xlsx", "a@b.xlsx", "a~b.xlsx", "a=b.xlsx",
                                                "a;b.xlsx", "a^b.xlsx", "a{b.xlsx", "a!b.xlsx"};

enum class Form { kCell, kArea, kColumn, kSpan, kBookName, kPath };
constexpr Form kForms[] = {Form::kCell, Form::kArea, Form::kColumn, Form::kSpan, Form::kBookName, Form::kPath};

constexpr std::string_view kDir = "/tmp/x/";

bool HasExtension(std::string_view book) {
  return book.size() > 5 && book.substr(book.size() - 5) == ".xlsx";
}

// The qualifier through `!` for the cell forms.
std::string Qualifier(std::string_view book, std::string_view sheets, bool quoted, std::string_view dir = {}) {
  std::string q = std::string(dir) + "[" + std::string(book) + "]" + std::string(sheets);
  return quoted ? "'" + q + "'!" : q + "!";
}

std::string Entered(std::string_view book, Form form, bool quoted) {
  switch (form) {
    case Form::kCell:
      return "=" + Qualifier(book, "Sheet", quoted) + "A1";
    case Form::kArea:
      return "=SUM(" + Qualifier(book, "Sheet", quoted) + "$A$1:B2)";
    case Form::kColumn:
      return "=SUM(" + Qualifier(book, "Sheet", quoted) + "A:A)";
    case Form::kSpan:
      return "=SUM(" + Qualifier(book, "Sheet:S2", quoted) + "A1)";
    case Form::kBookName:
      return quoted ? "='" + std::string(book) + "'!Name" : "=" + std::string(book) + "!Name";
    case Form::kPath:
      return "=" + Qualifier(book, "Sheet", quoted, kDir) + "A1";
  }
  return {};
}

enum class Outcome {
  kExternal,     // an external reference to `book`, displayed as `a1`
  kRejected,     // a parse error
  kNotThisBook,  // parses, but not as a reference into `book`
};

struct Expectation {
  Outcome outcome = Outcome::kRejected;
  std::string a1;
};

Expectation Expected(std::string_view book, bool forbidden, Form form, bool quoted) {
  // Quoting is kept on display only where some part needs it, and an A1
  // 3-D span is always one quoted unit.
  const bool needs_quotes = forbidden;
  if (form == Form::kBookName) {
    // Only a file name with a workbook extension marks a book-scope name;
    // `Book!Name` is a sheet's local name, and a bare forbidden character
    // splits the run into other tokens.
    if (!HasExtension(book) || (!quoted && forbidden)) {
      return {Outcome::kNotThisBook, {}};
    }
    return {Outcome::kExternal, (needs_quotes ? "'" + std::string(book) + "'" : std::string(book)) + "!Name"};
  }
  if (!quoted && (forbidden || form == Form::kPath)) {
    return {Outcome::kRejected, {}};
  }
  switch (form) {
    case Form::kCell:
      return {Outcome::kExternal, Qualifier(book, "Sheet", needs_quotes) + "A1"};
    case Form::kArea:
      return {Outcome::kExternal, "SUM(" + Qualifier(book, "Sheet", needs_quotes) + "$A$1:B2)"};
    case Form::kColumn:
      return {Outcome::kExternal, "SUM(" + Qualifier(book, "Sheet", needs_quotes) + "A:A)"};
    case Form::kSpan:
      return {Outcome::kExternal, "SUM(" + Qualifier(book, "Sheet:S2", true) + "A1)"};
    case Form::kPath:
      return {Outcome::kExternal, Qualifier(book, "Sheet", true, kDir) + "A1"};
    case Form::kBookName:
      break;
  }
  return {};
}

// The ExternalRef the formula is or wraps (`SUM(<ref>)`), or null.
const AstNode* FindExternalRef(const AstNode& root) {
  if (root.kind() == NodeKind::ExternalRef) {
    return &root;
  }
  if (root.kind() == NodeKind::Call && root.as_call_arity() == 1U &&
      root.as_call_arg(0).kind() == NodeKind::ExternalRef) {
    return &root.as_call_arg(0);
  }
  return nullptr;
}

TEST(ExternalRefParse, PairwiseEntryAndDisplay) {
  std::size_t rows = 0;
  const std::size_t safe_count = std::size(kSafeBooks);
  const std::size_t book_count = safe_count + std::size(kForbiddenBooks);
  for (std::size_t b = 0; b < book_count; ++b) {
    const bool forbidden = b >= safe_count;
    const std::string_view book = forbidden ? kForbiddenBooks[b - safe_count] : kSafeBooks[b];
    for (std::size_t f = 0; f < std::size(kForms); ++f) {
      const bool quoted = (b + f) % 2U == 1U;
      const std::string src = Entered(book, kForms[f], quoted);
      const Expectation want = Expected(book, forbidden, kForms[f], quoted);
      ++rows;
      Arena arena;
      Parser p(src, arena);
      const AstNode* root = p.parse();
      const bool parsed = root != nullptr && p.errors().empty();
      const AstNode* ext = parsed ? FindExternalRef(*root) : nullptr;
      switch (want.outcome) {
        case Outcome::kRejected:
          EXPECT_FALSE(parsed) << src;
          break;
        case Outcome::kNotThisBook:
          EXPECT_TRUE(ext == nullptr || ext->as_external_ref_book() != book) << src;
          break;
        case Outcome::kExternal:
          ASSERT_TRUE(parsed) << src;
          ASSERT_NE(ext, nullptr) << src;
          EXPECT_EQ(ext->as_external_ref_book(), book) << src;
          EXPECT_EQ(format_formula(*root), want.a1) << src;
          break;
      }
    }
  }
  EXPECT_EQ(rows, 156U);
}

std::string Dump(std::string_view src) {
  Arena arena;
  Parser p(src, arena);
  const AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << src;
  EXPECT_TRUE(p.errors().empty()) << src;
  return root == nullptr ? std::string() : dump_sexpr(*root);
}

TEST(ExternalRefParse, QuotedAndBareSpellingsBuildTheSameTree) {
  for (const std::string_view book : kSafeBooks) {
    const std::string b(book);
    EXPECT_EQ(Dump("=[" + b + "]Sheet!A1"), Dump("='[" + b + "]Sheet'!A1")) << book;
    EXPECT_EQ(Dump("=[" + b + "]S1:S2!A1:B2"), Dump("='[" + b + "]S1:S2'!A1:B2")) << book;
  }
  EXPECT_EQ(Dump("=Book.xlsx!Name"), Dump("='Book.xlsx'!Name"));
}

TEST(ExternalRefParse, TreeCarriesPathBookAndSheets) {
  Arena arena;
  Parser p("='C:\\x\\[Book.xlsx]S1:S2'!A1:B2", arena);
  const AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  ASSERT_TRUE(p.errors().empty());
  ASSERT_EQ(root->kind(), NodeKind::ExternalRef);
  EXPECT_EQ(root->as_external_ref_path(), "C:\\x\\");
  EXPECT_EQ(root->as_external_ref_book(), "Book.xlsx");
  EXPECT_EQ(root->as_external_ref_sheet(), "S1");
  EXPECT_EQ(root->as_external_ref_sheet_end(), "S2");
  EXPECT_TRUE(root->as_external_ref_name().empty());
  EXPECT_TRUE(root->as_external_ref_is_range());
  EXPECT_FALSE(is_self_book_name_ref(*root));
}

TEST(ExternalRefParse, SheetLocalAndBookScopeNames) {
  {
    Arena arena;
    Parser p("=[Book.xlsx]Sheet!LName", arena);
    const AstNode* root = p.parse();
    ASSERT_NE(root, nullptr);
    ASSERT_TRUE(p.errors().empty());
    ASSERT_EQ(root->kind(), NodeKind::ExternalRef);
    EXPECT_EQ(root->as_external_ref_sheet(), "Sheet");
    EXPECT_EQ(root->as_external_ref_name(), "LName");
    EXPECT_EQ(format_formula(*root), "[Book.xlsx]Sheet!LName");
  }
  {
    Arena arena;
    Parser p("='/Users/x/Book.xlsx'!Name", arena);
    const AstNode* root = p.parse();
    ASSERT_NE(root, nullptr);
    ASSERT_TRUE(p.errors().empty());
    ASSERT_EQ(root->kind(), NodeKind::ExternalRef);
    EXPECT_EQ(root->as_external_ref_path(), "/Users/x/");
    EXPECT_EQ(root->as_external_ref_book(), "Book.xlsx");
    EXPECT_TRUE(root->as_external_ref_sheet().empty());
    EXPECT_EQ(format_formula(*root), "'/Users/x/Book.xlsx'!Name");
  }
  {
    // With cells after the `!`, a workbook-shaped qualifier is a sheet.
    Arena arena;
    Parser p("=Book.xlsx!A1", arena);
    const AstNode* root = p.parse();
    ASSERT_NE(root, nullptr);
    ASSERT_TRUE(p.errors().empty());
    ASSERT_EQ(root->kind(), NodeKind::Ref);
    EXPECT_EQ(root->as_ref().sheet, "Book.xlsx");
  }
}

TEST(ExternalRefParse, RejectedSpellings) {
  for (const char* src : {
           "=[Book.xlsx]!Name",             // a book-scope name is spelled without brackets
           "=/tmp/x/[Book.xlsx]Sheet!A1",   // a path must be quoted
           "=[1]Sheet",                     // a decimal book with no `!`
           "='[Book 1.xlsx]Sheet'",         // a quoted qualifier with no `!`
           "=[Book 1.xlsx]Sheet!A1",        // the book needs quoting
           "='/tmp/x/Sheet'!A1",            // a directory with no bracketed book
           "='[Book.xlsx]'!A1",             // no sheet
           "=SUM([Book.xlsx]S1:S2!LName)",  // no name across a span
           "=[0]Sheet!A1",                  // `[0]` only names the own workbook's names
           "='C:\\p\\[b.xlsx]'!f(1)",       // a directory requires the workbook name outside its brackets
           "=[1]Sheet1!f(1)",               // sheet-scoped external names are not callable
           "='/p/a.xla'!A1(1)",             // a cell reference is not a callable name
           "='/p/a.xla'!Tbl[c](1)",         // a structured reference is not a callable name
           "=[1]!f(1)",                     // raw link indices are resolved before parsing
       }) {
    Arena arena;
    Parser p(src, arena);
    (void)p.parse();
    EXPECT_FALSE(p.errors().empty()) << src;
  }
}

// Excel stores `[Book]Sheet` with no `!` as a name spelled with its
// brackets: it reads back verbatim in A1 and R1C1 and evaluates to #NAME?.
TEST(ExternalRefParse, BracketNameWithoutBangIsAName) {
  struct Row {
    const char* entered;
    const char* name;  // the NameRef the formula holds
  };
  constexpr Row kRows[] = {
      {"=[Book.xlsx]Sheet", "[Book.xlsx]Sheet"},
      {"=[Book.xlsx]Sheet+1", "[Book.xlsx]Sheet"},
      {"=ISREF([Src.xlsx]Data)", "[Src.xlsx]Data"},
      {"=[Src2]Data", "[Src2]Data"},
  };
  for (const Row& row : kRows) {
    Arena arena;
    Parser p(row.entered, arena);
    const AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << row.entered;
    ASSERT_TRUE(p.errors().empty()) << row.entered;
    const AstNode* name = root;
    if (root->kind() == NodeKind::BinaryOp) {
      name = &root->as_binary_operand(0);
    } else if (root->kind() == NodeKind::Call) {
      name = &root->as_call_arg(0);
    }
    ASSERT_EQ(name->kind(), NodeKind::NameRef) << row.entered;
    EXPECT_EQ(name->as_name(), row.name) << row.entered;
    EXPECT_TRUE(name->as_name_sheet().empty()) << row.entered;
    const std::string_view text = std::string_view(row.entered).substr(1);
    EXPECT_EQ(format_formula(*root), text) << row.entered;
    EXPECT_EQ(format_formula_r1c1(*root, 0, 0), text) << row.entered;
  }
}

// The name token only takes what no qualifier scan claims.
TEST(ExternalRefParse, BracketNameWithoutBangLeavesQualifiersAlone) {
  for (const char* src : {"=[Book.xlsx]Sheet!A1", "=[Book.xlsx]S1:S2!A1", "=[0]!Name"}) {
    Arena arena;
    Parser p(src, arena);
    const AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << src;
    ASSERT_TRUE(p.errors().empty()) << src;
    EXPECT_EQ(root->kind(), NodeKind::ExternalRef) << src;
  }
  // Followed by `(` or `:` it is no name and stays rejected.
  for (const char* src : {"=[Book.xlsx]Sheet(1)", "=[Book.xlsx]Sheet:A1"}) {
    Arena arena;
    Parser p(src, arena);
    (void)p.parse();
    EXPECT_FALSE(p.errors().empty()) << src;
  }
}

// A book with no directory and no workbook extension writes its book-scope
// name bracketed, bare or quoted; it reads back as written.
TEST(ExternalRefParse, ExtensionlessBookScopeNameIsBracketed) {
  struct Row {
    const char* entered;
    const char* book;
  };
  constexpr Row kRows[] = {
      {"=[Nope]!Name", "Nope"},
      {"='[My Sheet]'!Name", "My Sheet"},
      {"='[It''s]'!Name", "It's"},
      {"=[Src2]!Name+1", "Src2"},
  };
  for (const Row& row : kRows) {
    Arena arena;
    Parser p(row.entered, arena);
    const AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << row.entered;
    ASSERT_TRUE(p.errors().empty()) << row.entered;
    const AstNode* ext = root->kind() == NodeKind::BinaryOp ? &root->as_binary_operand(0) : root;
    ASSERT_EQ(ext->kind(), NodeKind::ExternalRef) << row.entered;
    EXPECT_TRUE(ext->as_external_ref_path().empty()) << row.entered;
    EXPECT_EQ(ext->as_external_ref_book(), row.book) << row.entered;
    EXPECT_TRUE(ext->as_external_ref_sheet().empty()) << row.entered;
    EXPECT_EQ(ext->as_external_ref_name(), "Name") << row.entered;
    EXPECT_FALSE(is_self_book_name_ref(*ext)) << row.entered;
    EXPECT_EQ(format_formula(*root), std::string_view(row.entered).substr(1)) << row.entered;
  }
  // A workbook file name, a cell after the `!` and a link index stay rejected.
  for (const char* src : {"=[Book.xlsx]!Name", "='[Book.xlsx]'!Name", "=[Nope]!A1", "='[Nope]'!A1", "=[1]!Name"}) {
    Arena arena;
    Parser p(src, arena);
    (void)p.parse();
    EXPECT_FALSE(p.errors().empty()) << src;
  }
}

TEST(ExternalRefParse, BookScopeNameIsCallable) {
  struct Row {
    std::string_view source;
    std::string_view path;
    std::string_view book;
    std::string_view name;
    std::uint32_t arity;
    bool nested_argument = false;
    bool chained_call = false;
  };
  constexpr Row kRows[] = {
      {"='/p/a.xla'!f()", "/p/", "a.xla", "f", 0U},
      {"='/p/a.xla'!f(1,2)", "/p/", "a.xla", "f", 2U},
      {"=a.xla!f(1)", "", "a.xla", "f", 1U},
      {"=[Src2]!f(1)", "", "Src2", "f", 1U},
      {"='[My Book]'!f(1)", "", "My Book", "f", 1U},
      {"='/p/a.xla'!f('/p/a.xla'!g(1))", "/p/", "a.xla", "f", 1U, true},
      {"='/p/a.xla'!f(1)(2)", "/p/", "a.xla", "f", 1U, false, true},
      {"=Book.xla!SUM(1)", "", "Book.xla", "SUM", 1U},
  };
  for (const Row& row : kRows) {
    Arena arena;
    Parser p(row.source, arena);
    const AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << row.source;
    ASSERT_TRUE(p.errors().empty()) << row.source;
    ASSERT_EQ(root->kind(), NodeKind::LambdaCall) << row.source;

    const AstNode* call = root;
    if (row.chained_call) {
      ASSERT_EQ(root->as_lambda_call_callee().kind(), NodeKind::LambdaCall) << row.source;
      call = &root->as_lambda_call_callee();
      EXPECT_EQ(root->as_lambda_call_arity(), 1U) << row.source;
    }
    ASSERT_EQ(call->as_lambda_call_arity(), row.arity) << row.source;
    const AstNode& callee = call->as_lambda_call_callee();
    ASSERT_EQ(callee.kind(), NodeKind::ExternalRef) << row.source;
    EXPECT_TRUE(is_book_scope_external_name(callee)) << row.source;
    EXPECT_FALSE(is_self_book_name_ref(callee)) << row.source;
    EXPECT_EQ(callee.as_external_ref_path(), row.path) << row.source;
    EXPECT_EQ(callee.as_external_ref_book(), row.book) << row.source;
    EXPECT_TRUE(callee.as_external_ref_sheet().empty()) << row.source;
    EXPECT_EQ(callee.as_external_ref_name(), row.name) << row.source;
    EXPECT_TRUE(callee.as_external_ref_structured().empty()) << row.source;
    if (row.nested_argument) {
      ASSERT_EQ(call->as_lambda_call_arg(0).kind(), NodeKind::LambdaCall) << row.source;
      const AstNode& nested = call->as_lambda_call_arg(0).as_lambda_call_callee();
      ASSERT_EQ(nested.kind(), NodeKind::ExternalRef) << row.source;
      EXPECT_TRUE(is_book_scope_external_name(nested)) << row.source;
      EXPECT_EQ(nested.as_external_ref_name(), "g") << row.source;
    }
    EXPECT_EQ(format_formula(*root), row.source.substr(1)) << row.source;
  }

  Arena r1c1_arena;
  Parser r1c1_parser("='/p/a.xla'!f(A1)", r1c1_arena);
  const AstNode* r1c1_root = r1c1_parser.parse();
  ASSERT_NE(r1c1_root, nullptr);
  ASSERT_TRUE(r1c1_parser.errors().empty());
  EXPECT_EQ(format_formula_r1c1(*r1c1_root, 0, 0), "'/p/a.xla'!f(RC)");
}

TEST(ExternalRefParse, SelfBookNameStaysSelf) {
  Arena arena;
  Parser p("=[0]!Rate", arena);
  const AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  ASSERT_TRUE(p.errors().empty());
  EXPECT_TRUE(is_self_book_name_ref(*root));
  EXPECT_EQ(root->as_external_ref_book(), "0");
  EXPECT_EQ(format_formula(*root), "[0]!Rate");
}

TEST(ExternalRefParse, StructuredReferencesAreUntouched) {
  for (const char* src : {"=Table[a.b]", "=Table[@Col]", "=Table[[#This Row],[Col]]", "=SUM(Table[Col])"}) {
    Arena arena;
    Parser p(src, arena);
    const AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << src;
    EXPECT_TRUE(p.errors().empty()) << src;
    const AstNode& ref = root->kind() == NodeKind::Call ? root->as_call_arg(0) : *root;
    EXPECT_EQ(ref.kind(), NodeKind::StructuredRef) << src;
  }
  // A bare structured reference has no table and stays unsupported.
  Arena arena;
  Parser p("=[@Col]", arena);
  (void)p.parse();
  EXPECT_TRUE(!p.errors().empty());
}

struct DisplayRow {
  const char* entered;
  std::uint32_t row;  // 0-based host cell for R1C1
  std::uint32_t col;
  const char* a1;
  const char* r1c1;
};

constexpr DisplayRow kDisplayRows[] = {
    {"=[Book.xlsx]Sheet!A1", 0, 0, "[Book.xlsx]Sheet!A1", "[Book.xlsx]Sheet!RC"},
    {"=SUM([Book.xlsx]Sheet!A1:B2)", 1, 0, "SUM([Book.xlsx]Sheet!A1:B2)", "SUM([Book.xlsx]Sheet!R[-1]C:RC[1])"},
    {"=[Book.xlsx]Sheet!$A$1:$B$2", 0, 0, "[Book.xlsx]Sheet!$A$1:$B$2", "[Book.xlsx]Sheet!R1C1:R2C2"},
    {"=SUM([Book.xlsx]Sheet!A:A)", 0, 0, "SUM([Book.xlsx]Sheet!A:A)", "SUM([Book.xlsx]Sheet!C)"},
    {"=SUM([Book.xlsx]Sheet:S2!A1)", 31, 0, "SUM('[Book.xlsx]Sheet:S2'!A1)", "SUM([Book.xlsx]Sheet:S2!R[-31]C)"},
    {"=[Book.xlsx]2024!A1", 0, 0, "'[Book.xlsx]2024'!A1", "'[Book.xlsx]2024'!RC"},
    {"='[Book.xlsx]Sheet'!A1", 0, 0, "[Book.xlsx]Sheet!A1", "[Book.xlsx]Sheet!RC"},
    {"=[Book.xlsx]S2!A1", 0, 0, "[Book.xlsx]S2!A1", "[Book.xlsx]S2!RC"},
    {"=[Book.xlsx]TRUE!A1", 0, 0, "[Book.xlsx]TRUE!A1", "[Book.xlsx]TRUE!RC"},
    {"=[Book.xlsx]R1C1!A1", 0, 0, "[Book.xlsx]R1C1!A1", "[Book.xlsx]R1C1!RC"},
    {"='/private/tmp/extref-probe/src/[Book.xlsx]Sheet'!A1", 0, 0,
     "'/private/tmp/extref-probe/src/[Book.xlsx]Sheet'!A1", "'/private/tmp/extref-probe/src/[Book.xlsx]Sheet'!RC"},
    {"=SUM('/private/tmp/extref-probe/src/[Book.xlsx]Sheet:S2'!A1)", 6, 0,
     "SUM('/private/tmp/extref-probe/src/[Book.xlsx]Sheet:S2'!A1)",
     "SUM('/private/tmp/extref-probe/src/[Book.xlsx]Sheet:S2'!R[-6]C)"},
    {"='/private/tmp/extref-probe/src/Book.xlsx'!Name", 0, 0, "'/private/tmp/extref-probe/src/Book.xlsx'!Name",
     "'/private/tmp/extref-probe/src/Book.xlsx'!Name"},
    {"='C:\\x\\[Book.xlsx]Sheet'!A1", 0, 0, "'C:\\x\\[Book.xlsx]Sheet'!A1", "'C:\\x\\[Book.xlsx]Sheet'!RC"},
    {"=Book.xlsx!Name", 0, 0, "Book.xlsx!Name", "Book.xlsx!Name"},
};

TEST(ExternalRefParse, DisplayMatchesTheFormulaBar) {
  for (const DisplayRow& row : kDisplayRows) {
    Arena arena;
    Parser p(row.entered, arena);
    const AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << row.entered;
    ASSERT_TRUE(p.errors().empty()) << row.entered;
    EXPECT_EQ(format_formula(*root), row.a1) << row.entered;
    EXPECT_EQ(format_formula_r1c1(*root, row.row, row.col), row.r1c1) << row.entered;
  }
}

std::string SpellAsIs(std::string_view name) {
  return std::string(name);
}

// Binds `Book.xlsx` (with or without a directory) to link 1 and `Other.xlsx`
// to link 2.
std::uint32_t IndexBook(const void* /*ctx*/, std::string_view /*path*/, std::string_view book) {
  if (book == "Book.xlsx") {
    return 1U;
  }
  return book == "Other.xlsx" ? 2U : 0U;
}

// Another workbook's deleted cells keep the qualifier the reference had, spelled as a cell of that book would be;
// a glued address is dropped as on the local `Sheet1!#REF!`.
TEST(ExternalRefParse, RefErrorKeepsTheExternalQualifier) {
  const ExternalBookIndexer indexer{&IndexBook, nullptr};
  struct Row {
    const char* entered;
    const char* a1;
    const char* r1c1;
    const char* stored;
  };
  constexpr Row kRows[] = {
      {"=[Book.xlsx]Sheet1!#REF!", "[Book.xlsx]Sheet1!#REF!", "[Book.xlsx]Sheet1!#REF!", "[1]Sheet1!#REF!"},
      {"='/Users/x/[Book.xlsx]Data 1'!#REF!A1", "'/Users/x/[Book.xlsx]Data 1'!#REF!",
       "'/Users/x/[Book.xlsx]Data 1'!#REF!", "'[1]Data 1'!#REF!"},
      {"=COUNTA([Other.xlsx]S1:S2!#REF!)", "COUNTA('[Other.xlsx]S1:S2'!#REF!)", "COUNTA([Other.xlsx]S1:S2!#REF!)",
       "COUNTA('[2]S1:S2'!#REF!)"},
  };
  for (const Row& row : kRows) {
    Arena arena;
    Parser p(row.entered, arena);
    const AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << row.entered;
    ASSERT_TRUE(p.errors().empty()) << row.entered;
    EXPECT_EQ(format_formula(*root), row.a1) << row.entered;
    EXPECT_EQ(format_formula_r1c1(*root, 0, 0), row.r1c1) << row.entered;
    EXPECT_EQ(format_formula_storage(*root, &SpellAsIs, kNoBuiltinCalls, nullptr, &indexer), row.stored) << row.entered;
  }
}

TEST(ExternalRefParse, StorageSpellingNamesTheLinkIndex) {
  const ExternalBookIndexer indexer{&IndexBook, nullptr};
  struct Row {
    const char* entered;
    const char* stored;
    const char* unindexed = nullptr;  // the storage text without an indexer, when it is not the shown text
  };
  constexpr Row kRows[] = {
      {"=[Book.xlsx]Sheet!A1", "[1]Sheet!A1"},
      {"='[Other.xlsx]Sheet 1'!A1", "'[2]Sheet 1'!A1"},
      {"=Book.xlsx!Name", "[1]!Name"},
      {"=SUM([Book.xlsx]S1:S2!A1)", "SUM('[1]S1:S2'!A1)"},
      {"=SUM([Book.xlsx]Jan:Mar!A1)", "SUM([1]Jan:Mar!A1)"},
      {"=SUM('[Book.xlsx]Mar:TRUE'!A1)", "SUM('[1]Mar:TRUE'!A1)"},
      {"=SUM('[Book.xlsx]R:Apr'!A1)", "SUM('[1]R:Apr'!A1)"},
      {"=SUM('[Book.xlsx]2024:Apr'!A1)", "SUM('[1]2024:Apr'!A1)"},
      {"=SUM(A1:[Book.xlsx]Sheet!B2)", "SUM(A1:'[1]Sheet'!B2)"},
      {"=SUM([Book.xlsx]Sheet!A1:Data!B2)", "SUM([1]Sheet!A1:'Data'!B2)", "SUM([Book.xlsx]Sheet!A1:'Data'!B2)"},
      {"=SUM(Data:Data2!A1:[Book.xlsx]Sheet!B2)", "SUM(Data:Data2!A1:'[1]Sheet'!B2)"},
      {"='/Users/x/[Book.xlsx]Sheet'!A1", "[1]Sheet!A1"},
      {"='/Users/x/Book.xlsx'!Name", "[1]!Name"},
      {"=[Book.xlsx]Sheet!LName", "[1]Sheet!LName"},
      {"=[0]!Rate", "[0]!Rate"},
  };
  for (const Row& row : kRows) {
    Arena arena;
    Parser p(row.entered, arena);
    const AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << row.entered;
    ASSERT_TRUE(p.errors().empty()) << row.entered;
    EXPECT_EQ(format_formula_storage(*root, &SpellAsIs, kNoBuiltinCalls, nullptr, &indexer), row.stored) << row.entered;
    // Without an indexer the book keeps its spelling.
    EXPECT_EQ(format_formula_storage(*root, &SpellAsIs, kNoBuiltinCalls),
              row.unindexed != nullptr ? std::string(row.unindexed) : format_formula(*root))
        << row.entered;
  }
}

// Another book's reference is a `:` operand as a local one is. Another book's qualified operand right of `:` is shown
// quoted, as Excel shows `Data:'[1]Nope'!A1`; a local one is shown by the local rule. The text round-trips.
TEST(ExternalRefParse, AnExternalReferenceIsARangeOperand) {
  const struct {
    const char* src;
    std::uint32_t arity;
    NodeKind first;
    NodeKind last;
  } cases[] = {{"=Data:'[B.xlsx]S'!A1", 2, NodeKind::NameRef, NodeKind::ExternalRef},
               {"=[B.xlsx]S!A1:Data", 2, NodeKind::ExternalRef, NodeKind::NameRef},
               {"=A1:'[B.xlsx]S'!B2", 2, NodeKind::Ref, NodeKind::ExternalRef},
               {"=[B.xlsx]S!A1:'[B.xlsx]S'!B2", 2, NodeKind::ExternalRef, NodeKind::ExternalRef},
               {"=Data:'[Nope]Nope'!A1", 2, NodeKind::NameRef, NodeKind::ExternalRef},
               {"=[B.xlsx]S!A1:Data!B2", 2, NodeKind::ExternalRef, NodeKind::Ref},
               {"=[Src2]!Name:A1", 2, NodeKind::ExternalRef, NodeKind::Ref},
               // `[B.xlsx]S!A1:Z9` is one external area, so the chain has two operands.
               {"=Data:'[B.xlsx]S'!A1:Z9", 2, NodeKind::NameRef, NodeKind::ExternalRef}};
  for (const auto& c : cases) {
    Arena arena;
    Parser p(c.src, arena);
    const AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << c.src;
    ASSERT_TRUE(p.errors().empty()) << c.src;
    ASSERT_EQ(root->kind(), NodeKind::RangeOp) << c.src;
    ASSERT_EQ(root->as_range_arity(), c.arity) << c.src;
    EXPECT_EQ(root->as_range_operand(0).kind(), c.first) << c.src;
    EXPECT_EQ(root->as_range_operand(c.arity - 1U).kind(), c.last) << c.src;
    const std::string text = "=" + format_formula(*root);
    EXPECT_EQ(text, c.src);
    Arena again;
    Parser reparse(text, again);
    ASSERT_NE(reparse.parse(), nullptr) << text;
    EXPECT_TRUE(reparse.errors().empty()) << text;
  }
}

// A non-reference operand still fails, and an area inside one qualifier stays
// one reference.
TEST(ExternalRefParse, ANonReferenceOperandOfAnExternalRangeFails) {
  for (const char* src : {"=1+\"a\":[B.xlsx]S!A1", "=[B.xlsx]S!A1:\"a\"", "=[B.xlsx]S!A1:2.5"}) {
    Arena arena;
    Parser p(src, arena);
    (void)p.parse();
    EXPECT_FALSE(p.errors().empty()) << src;
  }
  Arena arena;
  Parser p("='[B]S'!A1:A2", arena);
  const AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  ASSERT_TRUE(p.errors().empty());
  EXPECT_EQ(root->kind(), NodeKind::ExternalRef);
}

// Excel refuses a book-qualified span before a name, `=SUM([Book2]Sheet1:Sheet2!nm)`; the one
// diagnostic sits on the name.
TEST(ExternalRefParse, ABookQualifiedSpanBeforeANameIsRefused) {
  const std::string src = "=SUM([Book2]Sheet1:Sheet2!nm)";
  Arena arena;
  Parser p(src, arena);
  (void)p.parse();
  ASSERT_EQ(p.errors().size(), 1U);
  EXPECT_EQ(p.errors()[0].code, ParseErrorCode::InvalidReference);
  EXPECT_EQ(p.errors()[0].range.start, src.find("nm"));
  EXPECT_EQ(p.errors()[0].range.end, src.find("nm") + 2U);
}

}  // namespace
}  // namespace parser
}  // namespace formulon
