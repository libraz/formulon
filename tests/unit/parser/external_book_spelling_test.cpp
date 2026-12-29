// Rewriting `[N]` in stored formula text to the formula-bar spelling, and
// mapping a link target to the directory a qualifier displays.

#include "parser/external_book_spelling.h"

#include <cstdint>
#include <string>
#include <string_view>

#include "gtest/gtest.h"

namespace formulon {
namespace parser {
namespace {

bool Resolve(const void* /*ctx*/, std::uint32_t index, ExternalBookDisplay* out) {
  switch (index) {
    case 1:
      out->path = "/Users/someone/Documents/ext_link_probe/";
      out->book = "ExtSource.xlsx";
      return true;
    case 2:
      out->path.clear();
      out->book = "ExtSource.xlsx";
      return true;
    case 3:
      out->path.clear();
      out->book = "My Book.xlsx";
      return true;
    case 4:
      out->path = "C:\\a b\\";
      out->book = "It's.xlsx";
      return true;
    case 5:
      out->path.clear();
      out->book = "Src2";
      return true;
    case 6:
      out->path.clear();
      out->book = "Src";
      return true;
    default:
      return false;
  }
}

std::string Spell(std::string_view text) {
  const ExternalBookResolver resolver{&Resolve, nullptr};
  return spell_external_books(text, resolver);
}

TEST(ExternalBookSpellingRewrite, PathQualifiedSheetIsQuotedWhole) {
  EXPECT_EQ(Spell("[1]Data!A1"), "'/Users/someone/Documents/ext_link_probe/[ExtSource.xlsx]Data'!A1");
}

TEST(ExternalBookSpellingRewrite, PathlessSheetStaysBare) {
  EXPECT_EQ(Spell("[2]Data!A1"), "[ExtSource.xlsx]Data!A1");
}

TEST(ExternalBookSpellingRewrite, BookScopeName) {
  EXPECT_EQ(Spell("[1]!SrcTotal"), "'/Users/someone/Documents/ext_link_probe/ExtSource.xlsx'!SrcTotal");
  EXPECT_EQ(Spell("[2]!SrcTotal"), "ExtSource.xlsx!SrcTotal");
  EXPECT_EQ(Spell("[3]!SrcTotal"), "'My Book.xlsx'!SrcTotal");
}

TEST(ExternalBookSpellingRewrite, BookLevelRefErrorReadsOnTheBookStemSheet) {
  EXPECT_EQ(Spell("COUNTA([1]!#REF!)"),
            "COUNTA('/Users/someone/Documents/ext_link_probe/[ExtSource.xlsx]ExtSource'!#REF!)");
  EXPECT_EQ(Spell("[2]!#REF!"), "[ExtSource.xlsx]ExtSource!#REF!");
  EXPECT_EQ(Spell("[3]!#REF!"), "'[My Book.xlsx]My Book'!#REF!");
  EXPECT_EQ(Spell("[6]!#REF!"), "[Src]Src!#REF!");
  EXPECT_EQ(Spell("[2]!Rate"), "ExtSource.xlsx!Rate");
}

TEST(ExternalBookSpellingRewrite, QuotedInputIsRequotedByRule) {
  EXPECT_EQ(Spell("'[2]Sheet 1'!A1"), "'[ExtSource.xlsx]Sheet 1'!A1");
  EXPECT_EQ(Spell("'[2]Data'!A1"), "[ExtSource.xlsx]Data!A1");
  EXPECT_EQ(Spell("'[2]2024'!A1"), "'[ExtSource.xlsx]2024'!A1");
}

// A span is quoted when either end would need quoting as a local sheet name.
TEST(ExternalBookSpellingRewrite, ThreeDIsQuotedWhenAnEndNeedsLocalQuoting) {
  EXPECT_EQ(Spell("'[2]S1:S2'!A1"), "'[ExtSource.xlsx]S1:S2'!A1");
  EXPECT_EQ(Spell("[2]S1:S2!A1"), "'[ExtSource.xlsx]S1:S2'!A1");
  EXPECT_EQ(Spell("'[2]Mar:TRUE'!A1"), "'[ExtSource.xlsx]Mar:TRUE'!A1");
  EXPECT_EQ(Spell("'[2]R:Apr'!A1"), "'[ExtSource.xlsx]R:Apr'!A1");
  EXPECT_EQ(Spell("'[2]Jan:Mar'!A1"), "[ExtSource.xlsx]Jan:Mar!A1");
  EXPECT_EQ(Spell("[2]Jan:Mar!A1"), "[ExtSource.xlsx]Jan:Mar!A1");
}

TEST(ExternalBookSpellingRewrite, BookNeedingQuotesQuotesTheQualifier) {
  EXPECT_EQ(Spell("[3]Data!A1"), "'[My Book.xlsx]Data'!A1");
}

TEST(ExternalBookSpellingRewrite, EmbeddedQuotesAreDoubled) {
  EXPECT_EQ(Spell("[4]Data!A1"), "'C:\\a b\\[It''s.xlsx]Data'!A1");
  EXPECT_EQ(Spell("'[2]It''s'!A1"), "'[ExtSource.xlsx]It''s'!A1");
}

TEST(ExternalBookSpellingRewrite, UnmatchedIndexIsSpelledDecimal) {
  EXPECT_EQ(Spell("[7]Data!A1"), "[7]Data!A1");
  EXPECT_EQ(Spell("[7]!Name"), "'7'!Name");
}

// A book-scope name of an extensionless book keeps its brackets, as Excel
// displays `[1]!Name` of a link to `Src2`.
TEST(ExternalBookSpellingRewrite, ExtensionlessBookScopeNameKeepsItsBrackets) {
  EXPECT_EQ(Spell("[5]!Name"), "[Src2]!Name");
  EXPECT_EQ(Spell("[6]!Name"), "[Src]!Name");
  EXPECT_EQ(Spell("[5]Data!A1"), "[Src2]Data!A1");
  EXPECT_EQ(Spell("[5]!Name+[2]!N"), "[Src2]!Name+ExtSource.xlsx!N");
}

TEST(ExternalBookSpellingRewrite, SpacesAndCaseOutsideQualifiersSurvive) {
  EXPECT_EQ(Spell("=SUM( [2]Data!A1 , 2 )"), "=SUM( [ExtSource.xlsx]Data!A1 , 2 )");
  EXPECT_EQ(Spell("sum([2]Data!A1:B2)+[2]Data!C1"), "sum([ExtSource.xlsx]Data!A1:B2)+[ExtSource.xlsx]Data!C1");
}

TEST(ExternalBookSpellingRewrite, MultipleQualifiersInOneFormula) {
  EXPECT_EQ(Spell("[2]A!A1+[3]B!A1+[2]!N"), "[ExtSource.xlsx]A!A1+'[My Book.xlsx]B'!A1+ExtSource.xlsx!N");
}

TEST(ExternalBookSpellingRewrite, RightOperandOfRangeIsQuoted) {
  EXPECT_EQ(Spell("SUM(A1:'[2]Nope'!B2)"), "SUM(A1:'[ExtSource.xlsx]Nope'!B2)");
  EXPECT_EQ(Spell("SUM(Data:[2]Nope!A1)"), "SUM(Data:'[ExtSource.xlsx]Nope'!A1)");
  EXPECT_EQ(Spell("SUM(Data:Data2!A1:'[2]Nope'!B2)"), "SUM(Data:Data2!A1:'[ExtSource.xlsx]Nope'!B2)");
  EXPECT_EQ(Spell("SUM([2]Nope!B2:A1)"), "SUM([ExtSource.xlsx]Nope!B2:A1)");
}

TEST(ExternalBookSpellingUntouched, TextWithoutBracketIsReturnedAsIs) {
  EXPECT_EQ(Spell("SUM(A1:B2)+'My Sheet'!C3"), "SUM(A1:B2)+'My Sheet'!C3");
}

TEST(ExternalBookSpellingUntouched, SelfBookName) {
  EXPECT_EQ(Spell("[0]!Name+1"), "[0]!Name+1");
}

TEST(ExternalBookSpellingUntouched, StructuredReferences) {
  EXPECT_EQ(Spell("Table1[Col]"), "Table1[Col]");
  EXPECT_EQ(Spell("Table1[[#This Row],[Col]]"), "Table1[[#This Row],[Col]]");
  EXPECT_EQ(Spell("[@Col]+[1]"), "[@Col]+[1]");
  EXPECT_EQ(Spell("Table1[1]!A1"), "Table1[1]!A1");
}

TEST(ExternalBookSpellingUntouched, BracketsInsideStringLiterals) {
  EXPECT_EQ(Spell("\"[1]Data!A1\"&[2]Data!A1"), "\"[1]Data!A1\"&[ExtSource.xlsx]Data!A1");
  EXPECT_EQ(Spell("\"a\"\"[1]x!\""), "\"a\"\"[1]x!\"");
}

TEST(ExternalBookSpellingUntouched, QuotedLocalSheetWithBracketText) {
  EXPECT_EQ(Spell("'a[b]c'!A1"), "'a[b]c'!A1");
  EXPECT_EQ(Spell("'[x]Sheet'!A1"), "'[x]Sheet'!A1");
}

TEST(ExternalBookSpellingUntouched, IncompleteQualifier) {
  EXPECT_EQ(Spell("[2]Data"), "[2]Data");
}

TEST(ExternalBookSpellingDisplayPath, FileUrlWithDrive) {
  EXPECT_EQ(display_path_for_link_target("file:///C:/a/b/Book.xlsx"), "C:\\a\\b\\");
  EXPECT_EQ(display_path_for_link_target("file:///C:\\a\\b\\Book.xlsx"), "C:\\a\\b\\");
}

TEST(ExternalBookSpellingDisplayPath, PosixPaths) {
  EXPECT_EQ(display_path_for_link_target("file:///Users/x/Book.xlsx"), "/Users/x/");
  EXPECT_EQ(display_path_for_link_target("/Users/x/Book.xlsx"), "/Users/x/");
}

// Mac Excel reads every `file:` URL as a POSIX path: a host is the first segment and a slash run is one slash.
TEST(ExternalBookSpellingDisplayPath, MacReadsAFileUrlAsAPosixPath) {
  constexpr LinkPathDisplay kMac = LinkPathDisplay::kMac;
  for (const char* target : {"file://srv/share/Book.xlsx", "file:///srv/share/Book.xlsx",
                             "file:////srv/share/Book.xlsx", "file://///srv/share/Book.xlsx"}) {
    EXPECT_EQ(display_path_for_link_target(target, {}, kMac), "/srv/share/") << target;
  }
  EXPECT_EQ(display_path_for_link_target("file://srv/a%20b/Book.xlsx", {}, kMac), "/srv/a b/");
}

TEST(ExternalBookSpellingDisplayPath, UncShare) {
  EXPECT_EQ(display_path_for_link_target("file://server/share/dir/Book.xlsx"), "\\\\server\\share\\dir\\");
  EXPECT_EQ(display_path_for_link_target("file://server/share/Book.xlsx"), "\\\\server\\share\\");
}

TEST(ExternalBookSpellingDisplayPath, FileUrlWithBackslashedShare) {
  EXPECT_EQ(display_path_for_link_target("file:///\\\\host\\C$\\a\\u\\Unc.xlsx"), "\\\\host\\C$\\a\\u\\");
  EXPECT_EQ(display_path_for_link_target("file:///\\\\host\\share\\Book.xlsx"), "\\\\host\\share\\");
  EXPECT_EQ(display_path_for_link_target("file:///\\\\host\\my%20share\\Book.xlsx"), "\\\\host\\my share\\");
}

TEST(ExternalBookSpellingDisplayPath, RootedPathTakesTheRootOfTheReadingBook) {
  EXPECT_EQ(display_path_for_link_target("/a/it's%20ext/Book.xlsx", "C:"), "C:\\a\\it's ext\\");
  EXPECT_EQ(display_path_for_link_target("/a/Book.xlsx", "\\\\host\\share"), "\\\\host\\share\\a\\");
  EXPECT_EQ(display_path_for_link_target("/Book.xlsx", "D:"), "D:\\");
  EXPECT_EQ(display_path_for_link_target("file:///C:/a/Book.xlsx", "D:"), "C:\\a\\");
  EXPECT_EQ(display_path_for_link_target("a/Book.xlsx", "C:"), "");
}

TEST(ExternalBookSpellingDisplayPath, HttpDirectory) {
  EXPECT_EQ(display_path_for_link_target("https://host/a/b/Book.xlsx"), "https://host/a/b/");
  EXPECT_EQ(display_path_for_link_target("http://host/Book.xlsx"), "http://host/");
}

TEST(ExternalBookSpellingDisplayPath, RelativeAndFileNameOnlyHaveNoPath) {
  EXPECT_EQ(display_path_for_link_target("../x/Book.xlsx"), "");
  EXPECT_EQ(display_path_for_link_target("Book.xlsx"), "");
  EXPECT_EQ(display_path_for_link_target(""), "");
}

TEST(ExternalBookSpellingDisplayPath, FileUrlPercentEscapesAreDecoded) {
  EXPECT_EQ(display_path_for_link_target("file:///Users/my%20dir/Book.xlsx"), "/Users/my dir/");
  EXPECT_EQ(display_path_for_link_target("file:///C:/My%20Docs/Book.xlsx"), "C:\\My Docs\\");
}

TEST(ExternalBookSpellingDisplayPath, PercentInPlainPathIsLiteral) {
  EXPECT_EQ(display_path_for_link_target("/Users/a%20b/Book.xlsx"), "/Users/a%20b/");
}

TEST(ExternalBookSpellingPercent, EncodeWritesOnlySpaceAndPercent) {
  EXPECT_EQ(percent_encode_target("My Sheet"), "My%20Sheet");
  EXPECT_EQ(percent_encode_target("a%b"), "a%25b");
  EXPECT_EQ(percent_encode_target("2024"), "2024");
  EXPECT_EQ(percent_encode_target("a-b"), "a-b");
}

TEST(ExternalBookSpellingPercent, EncodeAfterDecodeRoundTrips) {
  EXPECT_EQ(percent_encode_target(percent_decode("a%25b")), "a%25b");
  EXPECT_EQ(percent_encode_target(percent_decode("a%20b")), "a%20b");
  // An invalid escape decodes literally and is then encoded.
  EXPECT_EQ(percent_encode_target(percent_decode("a%b")), "a%25b");
  EXPECT_EQ(percent_decode(percent_encode_target("My Sheet")), "My Sheet");
}

TEST(SelfBook, SpellsBookNamesWithQuoting) {
  EXPECT_EQ(spell_self_book_names("[0]!LN+1", "M5.xlsx"), "M5.xlsx!LN+1");
  EXPECT_EQ(spell_self_book_names("[0]!LN+1", "M5 b-1.xlsx"), "'M5 b-1.xlsx'!LN+1");
  EXPECT_EQ(spell_self_book_names("[0]!LN", "1M5.xlsx"), "'1M5.xlsx'!LN");
  EXPECT_EQ(spell_self_book_names("[0]!LN", "It's.xlsx"), "'It''s.xlsx'!LN");
  EXPECT_EQ(spell_self_book_names("[0]!A(1)+[0]!B", "M5.xlsx"), "M5.xlsx!A(1)+M5.xlsx!B");
}

TEST(SelfBook, SpellingLeavesLiteralsAndEmptyNameAlone) {
  EXPECT_EQ(spell_self_book_names("\"[0]!LN\"&[0]!LN", "M5.xlsx"), "\"[0]!LN\"&M5.xlsx!LN");
  EXPECT_EQ(spell_self_book_names("[0]!LN", ""), "[0]!LN");
}

// Drops the brackets of book "Nope" when the sheet is empty or also "Nope", and shows book "Far.xlsx" under the
// folder `/Volumes/Data/`.
bool SampleDisplay(const void*, std::string_view path, std::string_view book, std::string_view sheet,
                   BookQualifierDisplay* out) {
  if (path.empty() && book == "Nope" && (sheet.empty() || sheet == "Nope")) {
    out->unbracketed = true;
    return true;
  }
  if (path.empty() && book == "Far.xlsx" && !sheet.empty()) {
    out->path = "/Volumes/Data/";
    return true;
  }
  return false;
}

constexpr BookQualifierRule kSampleRule{SampleDisplay, nullptr};

std::string Shown(std::string_view text) {
  return display_external_books(text, kSampleRule);
}

TEST(DisplayBook, DropsBracketsOfASheetReference) {
  EXPECT_EQ(Shown("[Nope]Nope!A1"), "Nope!A1");
  EXPECT_EQ(Shown("'[Nope]Nope'!A1+1"), "Nope!A1+1");
  EXPECT_EQ(Shown("SUM(Data:[Nope]Nope!A1)"), "SUM(Data:Nope!A1)");
  EXPECT_EQ(Shown("SUM(Data:'[Nope]Nope'!A1)"), "SUM(Data:Nope!A1)");
}

// A local sheet on the right of `:` after another book's cell is shown by the local quoting rule, whether the
// qualifier on its left drops its brackets or keeps them.
TEST(DisplayBook, ShowsALocalRightOperandByTheLocalRule) {
  EXPECT_EQ(Shown("SUM([Nope]Nope!B2:Data!A1)"), "SUM(Nope!B2:Data!A1)");
  EXPECT_EQ(Shown("SUM([Nope]Nope!B2:'Data'!A1)"), "SUM(Nope!B2:Data!A1)");
  EXPECT_EQ(Shown("SUM([Nope]Nope!$B$2:'Data'!A1)"), "SUM(Nope!$B$2:Data!A1)");
  EXPECT_EQ(Shown("SUM([Nope]Nope!B2:'My Data'!A1)"), "SUM(Nope!B2:'My Data'!A1)");
  EXPECT_EQ(Shown("SUM([Nope]Other!B2:'Data'!A1)"), "SUM([Nope]Other!B2:Data!A1)");
}

// The same holds after a cell of this workbook, qualified or not; a name or a sheet span on the left keeps the
// stored spelling.
TEST(DisplayBook, ShowsALocalRightOperandAfterALocalCellByTheLocalRule) {
  EXPECT_EQ(Shown("SUM(Sheet1!F3:'Sheet1'!D1)"), "SUM(Sheet1!F3:Sheet1!D1)");
  EXPECT_EQ(Shown("SUM(Sheet1!$F$3:'Data'!D1)"), "SUM(Sheet1!$F$3:Data!D1)");
  EXPECT_EQ(Shown("SUM('My Sheet'!F3:'Data'!D1)"), "SUM('My Sheet'!F3:Data!D1)");
  EXPECT_EQ(Shown("SUM(A1:'Data'!B2)"), "SUM(A1:Data!B2)");
  EXPECT_EQ(Shown("SUM(A1:B2:'Data'!C3)"), "SUM(A1:B2:Data!C3)");
  EXPECT_EQ(Shown("SUM('s p'!F3:'s p'!D1)"), "SUM('s p'!F3:'s p'!D1)");
  EXPECT_EQ(Shown("SUM(Data:'Mid'!A1)"), "SUM(Data:'Mid'!A1)");
  EXPECT_EQ(Shown("SUM(nm:'Data'!B2)"), "SUM(nm:'Data'!B2)");
  EXPECT_EQ(Shown("SUM(A1:'Data'!nm)"), "SUM(A1:'Data'!nm)");
  EXPECT_EQ(Shown("SUM(A1:'S1:S2'!B2)"), "SUM(A1:'S1:S2'!B2)");
  EXPECT_EQ(Shown("\"A1:'Data'!B2\""), "\"A1:'Data'!B2\"");
}

TEST(DisplayBook, DropsBracketsOfABookLevelName) {
  EXPECT_EQ(Shown("[Nope]!LocalName"), "Nope!LocalName");
  EXPECT_EQ(Shown("'[Nope]'!LocalName"), "Nope!LocalName");
}

TEST(DisplayBook, ShowsAPathQuotedAsAnExternalQualifier) {
  EXPECT_EQ(Shown("[Far.xlsx]Sheet1!A1"), "'/Volumes/Data/[Far.xlsx]Sheet1'!A1");
  EXPECT_EQ(Shown("'[Far.xlsx]My Sheet'!A1"), "'/Volumes/Data/[Far.xlsx]My Sheet'!A1");
  EXPECT_EQ(Shown("[Far.xlsx]S1:S2!A1"), "'/Volumes/Data/[Far.xlsx]S1:S2'!A1");
  EXPECT_EQ(Shown("[Far.xlsx]!Name"), "[Far.xlsx]!Name");
}

TEST(DisplayBook, KeepsQualifiersTheRuleRefuses) {
  EXPECT_EQ(Shown("[Nope]Other!A1"), "[Nope]Other!A1");
  EXPECT_EQ(Shown("[Bk]Bk!A1"), "[Bk]Bk!A1");
  EXPECT_EQ(Shown("'[Nope]Nope:Two'!A1"), "'[Nope]Nope:Two'!A1");
  EXPECT_EQ(Shown("'/Volumes/Data/[Far.xlsx]Sheet1'!A1"), "'/Volumes/Data/[Far.xlsx]Sheet1'!A1");
}

TEST(DisplayBook, LeavesLiteralsAndStructuredReferencesAlone) {
  EXPECT_EQ(Shown("\"[Nope]Nope!A1\"&[Nope]Nope!A1"), "\"[Nope]Nope!A1\"&Nope!A1");
  EXPECT_EQ(Shown("SUM(T[Nope])+[@Nope]"), "SUM(T[Nope])+[@Nope]");
  EXPECT_EQ(Shown("A1+1"), "A1+1");
}

TEST(SelfBook, BindsBookPrefixedNames) {
  EXPECT_EQ(bind_self_book_names("M5.xlsx!LN*3", "M5.xlsx"), "[0]!LN*3");
  EXPECT_EQ(bind_self_book_names("'M5.xlsx'!LN", "M5.xlsx"), "[0]!LN");
  EXPECT_EQ(bind_self_book_names("m5.XLSX!LN", "M5.xlsx"), "[0]!LN");
  EXPECT_EQ(bind_self_book_names("'M5 b-1.xlsx'!LN+1", "M5 b-1.xlsx"), "[0]!LN+1");
  EXPECT_EQ(bind_self_book_names("'1M5.xlsx'!LN", "1M5.xlsx"), "[0]!LN");
  EXPECT_EQ(bind_self_book_names("'It''s.xlsx'!LN", "It's.xlsx"), "[0]!LN");
}

TEST(SelfBook, BindsBookQualifiedSheets) {
  EXPECT_EQ(bind_self_book_names("[M5.xlsx]Sheet1!A1", "M5.xlsx"), "Sheet1!A1");
  EXPECT_EQ(bind_self_book_names("'[M5.xlsx]My Sheet'!A1+1", "M5.xlsx"), "'My Sheet'!A1+1");
  EXPECT_EQ(bind_self_book_names("'[M5.xlsx]Sheet1'!A1", "M5.xlsx"), "Sheet1!A1");
  EXPECT_EQ(bind_self_book_names("[m5.xlsx]S2!A1", "M5.xlsx"), "'S2'!A1");
}

TEST(SelfBook, BindingLeavesTheRestByteIdentical) {
  EXPECT_EQ(bind_self_book_names("M5.xlsx!A1", "M5.xlsx"), "M5.xlsx!A1");
  EXPECT_EQ(bind_self_book_names("'M5.xlsx'!$A$1:B2", "M5.xlsx"), "'M5.xlsx'!$A$1:B2");
  EXPECT_EQ(bind_self_book_names("\"M5.xlsx!LN\"&Other.xlsx!LN", "M5.xlsx"), "\"M5.xlsx!LN\"&Other.xlsx!LN");
  EXPECT_EQ(bind_self_book_names("[Other.xlsx]Sheet1!A1+Table1[Col]", "M5.xlsx"), "[Other.xlsx]Sheet1!A1+Table1[Col]");
  EXPECT_EQ(bind_self_book_names("M5.xlsx!LN", ""), "M5.xlsx!LN");
}

TEST(ExternalBookSpellingRewrite, AQuotationMarkInAColumnNameOpensNoString) {
  EXPECT_EQ(Spell("SUM(T[5\"])+[2]Data!A1"), "SUM(T[5\"])+[ExtSource.xlsx]Data!A1");
  EXPECT_EQ(Spell("SUM(T['[a])+[2]Data!A1"), "SUM(T['[a])+[ExtSource.xlsx]Data!A1");
  EXPECT_EQ(bind_self_book_names("SUM(T[5\"])+M5.xlsx!LN", "M5.xlsx"), "SUM(T[5\"])+[0]!LN");
  EXPECT_EQ(spell_self_book_names("SUM(T[5\"],T['#a])+[0]!LN", "M5.xlsx"), "SUM(T[5\"],T['#a])+M5.xlsx!LN");
}

}  // namespace
}  // namespace parser
}  // namespace formulon
