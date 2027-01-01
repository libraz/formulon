#include <algorithm>
#include <cstdint>
#include <cstdio>
#include <cstdlib>
#include <functional>
#include <map>
#include <set>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "cf/cf_types.h"
#include "defined_name.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "external_book.h"
#include "external_link.h"
#include "external_link_fixture_test_helpers.h"
#include "gtest/gtest-spi.h"
#include "gtest/gtest.h"
#include "io/ooxml/external_link_reader.h"
#include "io/ooxml/workbook_rels_reader.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "miniz.h"
#include "passthrough_part.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "support/roundtrip_symmetry.h"
#include "value.h"
#include "workbook.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace {
using namespace external_link_fixture_test;

// ---------------------------------------------------------------------------
// Links to books on Windows drive and UNC paths, against Windows Excel 365 saves.
//
//   `external_links_windows/Main`  saved in C:\fxl-check\c\main\:
//     [1] C:\fxl-check\c\ext\Book.xlsx         (folder beside the book's own)
//     [2] C:\fxl-check\c\it's ext\Book 2.xlsx  (the same, with a space and an apostrophe)
//     [3] C:\fxl-check\c\main\Side.xlsx        (the book's own folder)
//   `external_links_windows/Main2` saved in C:\fxl-check\c2\:
//     [1] X:\Other.xlsx                        (another drive)
//     [2] \\localhost\C$\fxl-check\u\Unc.xlsx  (a UNC share)
//     [3] C:\fxl-check\c\ext\Book.xlsx         (one level up, then two down)
// ---------------------------------------------------------------------------

constexpr char kWindowsDir[] = "external_links_windows/";

struct WindowsBook {
  const char* stem;
  const char* directory;              // The folder Excel saved the book in, as a location.
  std::vector<std::string> formulas;  // Column A from row 1, as the formula bar shows them.
  std::vector<std::string> entered;   // One formula per link, in link order.
};

const std::vector<WindowsBook>& WindowsBooks() {
  static const std::vector<WindowsBook> books = {
      {"Main",
       "C:/fxl-check/c/main",
       {R"(='C:\fxl-check\c\ext\[Book.xlsx]Sheet1'!A1)", R"(='C:\fxl-check\c\ext\[Book.xlsx]My Sheet'!A1)",
        R"(=SUM('C:\fxl-check\c\ext\[Book.xlsx]Sheet1'!A1:A2))",
        R"(='C:\fxl-check\c\it''s ext\[Book 2.xlsx]Sheet1'!A1)", R"(='C:\fxl-check\c\main\[Side.xlsx]Sheet1'!A1)"},
       {R"(='C:\fxl-check\c\ext\[Book.xlsx]Sheet1'!A1)", R"(='C:\fxl-check\c\it''s ext\[Book 2.xlsx]Sheet1'!A1)",
        R"(='C:\fxl-check\c\main\[Side.xlsx]Sheet1'!A1)"}},
      {"Main2",
       "C:/fxl-check/c2",
       {R"(='X:\[Other.xlsx]Sheet1'!A1)", R"(='\\localhost\C$\fxl-check\u\[Unc.xlsx]Sheet1'!A1)",
        R"(='C:\fxl-check\c\ext\[Book.xlsx]Sheet1'!A1)"},
       {R"(='X:\[Other.xlsx]Sheet1'!A1)", R"(='\\localhost\C$\fxl-check\u\[Unc.xlsx]Sheet1'!A1)",
        R"(='C:\fxl-check\c\ext\[Book.xlsx]Sheet1'!A1)"}},
  };
  return books;
}

std::vector<std::uint8_t> WindowsBytes(const WindowsBook& book, const char* extension) {
  return ReadFileBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/" + kWindowsDir + book.stem + extension);
}

/// Every relationship of a rels part as `Id|Target`, in document order.
std::vector<std::string> RelIdTargets(const std::string& rels) {
  pugi::xml_document doc;
  EXPECT_TRUE(doc.load_string(rels.c_str())) << rels;
  std::vector<std::string> out;
  for (const pugi::xml_node rel : doc.document_element().children("Relationship")) {
    out.push_back(std::string(rel.attribute("Id").value()) + "|" + rel.attribute("Target").value());
  }
  return out;
}

std::string LinkBodyPart(std::size_t number, const char* extension) {
  return "xl/externalLinks/externalLink" + std::to_string(number) +
         (std::string_view(extension) == ".xlsb" ? ".bin" : ".xml");
}

/// The alternate URLs a link body names: the `<xxl21:alternateUrls>` content, or the BrtAlternateUrls payloads.
std::vector<std::string> AlternateUrls(const std::string& body, const char* extension) {
  if (std::string_view(extension) == ".xlsb") {
    return RecordPayloads(body, 5108U);
  }
  return TextsBetween(body, "<xxl21:alternateUrls>", "</xxl21:alternateUrls>");
}

/// Each link's relationships and alternate URLs in `ours` equal those of Excel's save of `book` as `extension`.
void ExpectLinksSpelledAsExcel(const std::vector<std::uint8_t>& ours, const WindowsBook& book, const char* extension) {
  const std::vector<std::uint8_t> excel = WindowsBytes(book, extension);
  for (std::size_t link = 1; link <= book.entered.size(); ++link) {
    SCOPED_TRACE(std::string(book.stem) + extension + " link " + std::to_string(link));
    const std::string rels = LinkRelsPart(link, extension);
    const std::vector<std::string> expected = RelIdTargets(ZipPart(excel, rels.c_str()));
    ASSERT_FALSE(expected.empty());
    EXPECT_EQ(RelIdTargets(ZipPart(ours, rels.c_str())), expected);
    const std::string body = LinkBodyPart(link, extension);
    EXPECT_EQ(AlternateUrls(ZipPart(ours, body.c_str()), extension),
              AlternateUrls(ZipPart(excel, body.c_str()), extension));
  }
}

std::vector<std::uint8_t> SaveAs(const Workbook& wb, const char* extension) {
  auto saved = std::string_view(extension) == ".xlsb" ? io::xlsb::write_xlsb(wb) : io::write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message());
  return saved ? saved.value() : std::vector<std::uint8_t>{};
}

Workbook LoadSaved(const std::vector<std::uint8_t>& bytes, const char* extension) {
  return std::string_view(extension) == ".xlsb" ? LoadXlsbBytes(bytes) : LoadBytes(bytes);
}

std::vector<std::string> ColumnAFormulas(const Workbook& wb, std::size_t rows) {
  std::vector<std::string> out;
  for (std::uint32_t row = 1; row <= rows; ++row) {
    out.push_back(FormulaAt(wb, row));
  }
  return out;
}

void Locate(Workbook& wb, const WindowsBook& book) {
  ASSERT_TRUE(static_cast<bool>(
      wb.set_location(WorkbookLocation{std::string(book.directory), std::string(book.stem) + ".xlsx"})));
}

/// A new book holding `book`'s links entered by formula, one per row of `Sheet1`; `located` puts the book in
/// Excel's folder before the entry.
Workbook EnteredWindowsBook(const WindowsBook& book, bool located) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  if (located) {
    Locate(wb, book);
  }
  for (std::size_t i = 0; i < book.entered.size(); ++i) {
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0, static_cast<std::uint32_t>(i), 0, book.entered[i])))
        << book.entered[i];
  }
  return wb;
}

class ExternalLinkWindowsFixture : public ::testing::TestWithParam<const char*> {};

TEST_P(ExternalLinkWindowsFixture, LoadedFormulasSpellDriveAndUncPathsAsExcelShowsThem) {
  for (const WindowsBook& book : WindowsBooks()) {
    SCOPED_TRACE(book.stem);
    const Workbook wb = LoadFixture(std::string(kWindowsDir) + book.stem, GetParam());
    EXPECT_EQ(ColumnAFormulas(wb, book.formulas.size()), book.formulas);
    EXPECT_EQ(wb.external_links().size(), book.entered.size());
  }
}

TEST_P(ExternalLinkWindowsFixture, AnUntouchedSaveWritesExcelsRelationships) {
  for (const WindowsBook& book : WindowsBooks()) {
    const Workbook wb = LoadFixture(std::string(kWindowsDir) + book.stem, GetParam());
    ExpectLinksSpelledAsExcel(SaveAs(wb, GetParam()), book, GetParam());
  }
}

TEST_P(ExternalLinkWindowsFixture, AnUntouchedSaveElsewhereKeepsTheLoadedRelationships) {
  for (const WindowsBook& book : WindowsBooks()) {
    Workbook wb = LoadFixture(std::string(kWindowsDir) + book.stem, GetParam());
    ASSERT_TRUE(static_cast<bool>(wb.set_location(WorkbookLocation{std::string("D:/moved/away"), "Moved.xlsx"})));
    ExpectLinksSpelledAsExcel(SaveAs(wb, GetParam()), book, GetParam());
  }
}

TEST_P(ExternalLinkWindowsFixture, LinksEnteredInALocatedBookAreSavedAsExcelSavesThem) {
  for (const WindowsBook& book : WindowsBooks()) {
    const Workbook wb = EnteredWindowsBook(book, /*located=*/true);
    ExpectLinksSpelledAsExcel(SaveAs(wb, GetParam()), book, GetParam());
  }
}

TEST_P(ExternalLinkWindowsFixture, LinksEnteredBeforeTheBookIsLocatedFollowTheLocation) {
  for (const WindowsBook& book : WindowsBooks()) {
    Workbook wb = EnteredWindowsBook(book, /*located=*/false);
    Locate(wb, book);
    ExpectLinksSpelledAsExcel(SaveAs(wb, GetParam()), book, GetParam());
  }
  Workbook wb = EnteredWindowsBook(WindowsBooks().front(), /*located=*/true);
  ASSERT_TRUE(static_cast<bool>(wb.set_location(WorkbookLocation{std::string("C:/fxl-check/c/ext"), "Main.xlsx"})));
  const ExternalLinkSpelling saved = spell_link(wb, wb.external_links().front());
  EXPECT_EQ(saved.target, "Book.xlsx");
  EXPECT_EQ(saved.absolute_target, R"(file:///C:\fxl-check\c\ext\Book.xlsx)");
  EXPECT_TRUE(saved.relative_target.empty());
}

TEST_P(ExternalLinkWindowsFixture, LinksEnteredUnderALoadedFolderAreSavedAsExcelSavesThem) {
  const WindowsBook& main = WindowsBooks().front();
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.set_loaded_abs_path(R"(C:\fxl-check\c\main\)");
  for (std::size_t i = 0; i < main.entered.size(); ++i) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, static_cast<std::uint32_t>(i), 0, main.entered[i])));
  }
  ExpectLinksSpelledAsExcel(SaveAs(wb, GetParam()), main, GetParam());
}

TEST_P(ExternalLinkWindowsFixture, LinksEnteredBeforeTheFolderIsLoadedFollowTheFolder) {
  const WindowsBook& main = WindowsBooks().front();
  Workbook wb = EnteredWindowsBook(main, /*located=*/false);
  wb.set_loaded_abs_path(R"(C:\fxl-check\c\main\)");
  ExpectLinksSpelledAsExcel(SaveAs(wb, GetParam()), main, GetParam());
}

TEST_P(ExternalLinkWindowsFixture, ALinkRetargetedAtAPathIsSavedAsOneEnteredWithIt) {
  const WindowsBook& main = WindowsBooks().front();
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  Locate(wb, main);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=[Book.xlsx]Sheet1!A1")));
  for (std::size_t i = 0; i < main.entered.size(); ++i) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, static_cast<std::uint32_t>(i + 1U), 0, main.entered[i])));
  }
  ASSERT_EQ(wb.external_links().size(), main.entered.size());
  ExpectLinksSpelledAsExcel(SaveAs(wb, GetParam()), main, GetParam());
}

TEST_P(ExternalLinkWindowsFixture, LinksEnteredWithNoFolderSaveTheAbsoluteUrlTwiceAndReloadTheSamePath) {
  for (const WindowsBook& book : WindowsBooks()) {
    SCOPED_TRACE(book.stem);
    const Workbook wb = EnteredWindowsBook(book, /*located=*/false);
    const std::vector<std::uint8_t> ours = SaveAs(wb, GetParam());
    for (std::size_t link = 1; link <= book.entered.size(); ++link) {
      const std::vector<std::string> rels = RelIdTargets(ZipPart(ours, LinkRelsPart(link, GetParam()).c_str()));
      ASSERT_EQ(rels.size(), 2U) << link;
      EXPECT_EQ(rels[0].substr(0, 5), "rId2|") << link;
      EXPECT_EQ(rels[1].substr(0, 5), "rId1|") << link;
      EXPECT_EQ(rels[0].substr(5), rels[1].substr(5)) << link;
      EXPECT_EQ(rels[0].substr(5, 8), "file:///") << link;
    }
    const Workbook reloaded = LoadSaved(ours, GetParam());
    EXPECT_EQ(ColumnAFormulas(reloaded, book.entered.size()), book.entered);
  }
}

TEST_P(ExternalLinkWindowsFixture, LinksEnteredInALocatedBookReloadWithTheEnteredSpelling) {
  for (const WindowsBook& book : WindowsBooks()) {
    SCOPED_TRACE(book.stem);
    const Workbook wb = EnteredWindowsBook(book, /*located=*/true);
    const Workbook reloaded = LoadSaved(SaveAs(wb, GetParam()), GetParam());
    EXPECT_EQ(ColumnAFormulas(reloaded, book.entered.size()), book.entered);
  }
}

INSTANTIATE_TEST_SUITE_P(BothContainerFormats, ExternalLinkWindowsFixture, ::testing::Values(".xlsx", ".xlsb"),
                         ContainerSuffixName);

TEST(ExternalLinkWindowsFixtureSaves, XlsbLinkRelationshipsEqualTheXlsxOnes) {
  for (const WindowsBook& book : WindowsBooks()) {
    const Workbook wb = EnteredWindowsBook(book, /*located=*/true);
    const std::vector<std::uint8_t> xlsx = SaveAs(wb, ".xlsx");
    const std::vector<std::uint8_t> xlsb = SaveAs(wb, ".xlsb");
    for (std::size_t link = 1; link <= book.entered.size(); ++link) {
      EXPECT_EQ(RelIdTargets(ZipPart(xlsb, LinkRelsPart(link, ".xlsb").c_str())),
                RelIdTargets(ZipPart(xlsx, LinkRelsPart(link, ".xlsx").c_str())))
          << book.stem << " link " << link;
    }
  }
}

TEST(ExternalLinkWindowsBookPath, ARuleSpellsAWindowsLinkByItsDriveOrSharePath) {
  const Workbook main = LoadFixture(std::string(kWindowsDir) + "Main", ".xlsx");
  EXPECT_EQ(linked_book_path(main, main.external_links()[0]), R"(C:\fxl-check\c\ext\Book.xlsx)");
  EXPECT_EQ(linked_book_path(main, main.external_links()[2]), R"(C:\fxl-check\c\main\Side.xlsx)");
  const Workbook main2 = LoadFixture(std::string(kWindowsDir) + "Main2", ".xlsx");
  EXPECT_EQ(linked_book_path(main2, main2.external_links()[1]), R"(\\localhost\C$\fxl-check\u\Unc.xlsx)");
}

TEST(ExternalLinkWindowsBookPath, ARootedTargetWithNoAbsoluteUrlIsOnTheDriveOrShareOfTheBook) {
  struct Row {
    const char* abs_path;
    const char* target;
    const char* formula;
  };
  for (const Row& row : {Row{R"(C:\fxl-check\c\main\)", "/fxl-check/c/it's%20ext/Book%202.xlsx",
                             R"(='C:\fxl-check\c\it''s ext\[Book 2.xlsx]Sheet1'!A1)"},
                         Row{R"(\\h\s\w\m\)", "/a/Bk.xlsx", R"(='\\h\s\a\[Bk.xlsx]Sheet1'!A1)"},
                         Row{"/w/m/", "/a/Bk.xlsx", "='/a/[Bk.xlsx]Sheet1'!A1"}}) {
    Workbook wb = Workbook::create_empty();
    wb.add_sheet("Sheet1");
    wb.set_loaded_abs_path(row.abs_path);
    ExternalLinkRecord rec;
    rec.index = 1;
    rec.kind = ExternalLinkRecord::Kind::kExternalBook;
    rec.target = row.target;
    rec.book.sheet_names = {"Sheet1"};
    wb.set_external_links({rec});
    EXPECT_EQ(wb.ingest_stored_formula("=[1]Sheet1!A1", Workbook::FormulaSource::kEntered), row.formula)
        << row.abs_path;
  }
}

/// `text` as the XLWideString payload of a record: a 32-bit character count, then UTF-16LE.
std::string WideStringPayload(std::string_view text) {
  std::string out;
  const auto count = static_cast<std::uint32_t>(text.size());
  for (int shift = 0; shift < 32; shift += 8) {
    out.push_back(static_cast<char>((count >> shift) & 0xFFU));
  }
  for (const char c : text) {
    out.push_back(c);
    out.push_back('\0');
  }
  return out;
}

TEST(ExternalLinkWindowsAbsPath, AWindowsLocationIsWrittenWithBackslashes) {
  struct Row {
    const char* directory;
    const char* abs_path;
  };
  for (const Row& row : {Row{"C:/fxl-check/c/main", R"(C:\fxl-check\c\main\)"}, Row{"C:/", R"(C:\)"},
                         Row{"//host/share/dir", R"(\\host\share\dir\)"}, Row{"/w/m", "/w/m/"}}) {
    Workbook wb = Workbook::create_empty();
    wb.add_sheet("Sheet1");
    ASSERT_TRUE(static_cast<bool>(wb.set_location(WorkbookLocation{std::string(row.directory), "Main.xlsx"})));
    const std::string xml = ZipPart(SaveAs(wb, ".xlsx"), "xl/workbook.xml");
    EXPECT_NE(xml.find("<x15ac:absPath url=\"" + std::string(row.abs_path) + "\""), std::string::npos)
        << row.directory << "\n"
        << xml;
    EXPECT_EQ(RecordPayloads(ZipPart(SaveAs(wb, ".xlsb"), "xl/workbook.bin"), 2071U),
              std::vector<std::string>{WideStringPayload(row.abs_path)})
        << row.directory;
  }
}

// The spelling a save gives a link entered by formula, by the book's folder and the link's path: `main` is where
// the book is saved (`unknown`: nowhere), `link` the root of the linked book's folder, `placement` that folder
// relative to `<root>\w\m\`, and `from_abs_path` whether the folder comes from a loaded absPath.
struct CreatedSpellingCase {
  const char* main;
  const char* link;
  const char* placement;
  bool from_abs_path;
  const char* target;
  const char* absolute;
  const char* relative;
};

constexpr CreatedSpellingCase kCreatedSpellingCases[] = {
    {"unc_hs", "unc_ht", "below", false, R"(file:///\\h\t\w\m\s\Bk.xlsx)", R"(file:///\\h\t\w\m\s\Bk.xlsx)", ""},
    {"drive_c", "unc_hs", "same", false, R"(file:///\\h\s\w\m\Bk.xlsx)", R"(file:///\\h\s\w\m\Bk.xlsx)", ""},
    {"unknown", "drive_c", "two_up", false, R"(file:///C:\v\Bk.xlsx)", R"(file:///C:\v\Bk.xlsx)", ""},
    {"posix", "drive_x", "parent_then_down", false, R"(file:///X:\w\x%20y\Bk.xlsx)", R"(file:///X:\w\x%20y\Bk.xlsx)",
     ""},
    {"unknown", "drive_x", "same", false, R"(file:///X:\w\m\Bk.xlsx)", R"(file:///X:\w\m\Bk.xlsx)", ""},
    {"unc_hs", "unc_hs", "two_up", true, "/v/Bk.xlsx", R"(file:///\\h\s\v\Bk.xlsx)", ""},
    {"drive_c", "drive_c", "parent_then_down", true, "/w/x%20y/Bk.xlsx", R"(file:///C:\w\x%20y\Bk.xlsx)",
     "../x%20y/Bk.xlsx"},
    {"posix", "unc_hs", "below", true, R"(file:///\\h\s\w\m\s\Bk.xlsx)", R"(file:///\\h\s\w\m\s\Bk.xlsx)", ""},
    {"posix", "unc_ht", "two_up", true, R"(file:///\\h\t\v\Bk.xlsx)", R"(file:///\\h\t\v\Bk.xlsx)", ""},
    {"unc_hs", "unc_hs", "parent_then_down", true, "/w/x%20y/Bk.xlsx", R"(file:///\\h\s\w\x%20y\Bk.xlsx)",
     "../x%20y/Bk.xlsx"},
    {"posix", "unc_ht", "same", true, R"(file:///\\h\t\w\m\Bk.xlsx)", R"(file:///\\h\t\w\m\Bk.xlsx)", ""},
    {"drive_c", "drive_c", "below", true, "s/Bk.xlsx", R"(file:///C:\w\m\s\Bk.xlsx)", ""},
    {"unknown", "unc_ht", "parent_then_down", false, R"(file:///\\h\t\w\x%20y\Bk.xlsx)",
     R"(file:///\\h\t\w\x%20y\Bk.xlsx)", ""},
    {"unknown", "drive_x", "below", false, R"(file:///X:\w\m\s\Bk.xlsx)", R"(file:///X:\w\m\s\Bk.xlsx)", ""},
    {"unc_hs", "drive_c", "same", false, R"(file:///C:\w\m\Bk.xlsx)", R"(file:///C:\w\m\Bk.xlsx)", ""},
    {"drive_c", "drive_x", "two_up", true, R"(file:///X:\v\Bk.xlsx)", R"(file:///X:\v\Bk.xlsx)", ""},
    {"drive_c", "unc_ht", "two_up", true, R"(file:///\\h\t\v\Bk.xlsx)", R"(file:///\\h\t\v\Bk.xlsx)", ""},
    {"unknown", "unc_hs", "parent_then_down", false, R"(file:///\\h\s\w\x%20y\Bk.xlsx)",
     R"(file:///\\h\s\w\x%20y\Bk.xlsx)", ""},
    {"posix", "drive_c", "two_up", false, R"(file:///C:\v\Bk.xlsx)", R"(file:///C:\v\Bk.xlsx)", ""},
    {"unc_hs", "drive_x", "parent_then_down", false, R"(file:///X:\w\x%20y\Bk.xlsx)", R"(file:///X:\w\x%20y\Bk.xlsx)",
     ""},
};

std::string CaseLinkFolder(std::string_view link, std::string_view placement) {
  std::string root = link == "drive_c" ? "C:" : link == "drive_x" ? "X:" : link == "unc_hs" ? R"(\\h\s)" : R"(\\h\t)";
  if (placement == "same") {
    return root + R"(\w\m\)";
  }
  if (placement == "below") {
    return root + R"(\w\m\s\)";
  }
  if (placement == "parent_then_down") {
    return root + R"(\w\x y\)";
  }
  return root + R"(\v\)";
}

TEST(ExternalLinkCreatedWindowsSpelling, TheSpellingFollowsTheRootsOfTheBookAndTheLink) {
  for (const CreatedSpellingCase& c : kCreatedSpellingCases) {
    SCOPED_TRACE(std::string(c.main) + " / " + c.link + " / " + c.placement + (c.from_abs_path ? " / absPath" : ""));
    Workbook wb = Workbook::create_empty();
    const std::string_view main = c.main;
    if (main != "unknown") {
      const char* location = main == "drive_c" ? "C:/w/m" : main == "unc_hs" ? "//h/s/w/m" : "/w/m";
      const char* abs_path = main == "drive_c" ? R"(C:\w\m\)" : main == "unc_hs" ? R"(\\h\s\w\m\)" : "/w/m/";
      if (c.from_abs_path) {
        wb.set_loaded_abs_path(abs_path);
      } else {
        ASSERT_TRUE(static_cast<bool>(wb.set_location(WorkbookLocation{std::string(location), "Main.xlsx"})));
      }
    }
    wb.bind_external_books("'" + CaseLinkFolder(c.link, c.placement) + "[Bk.xlsx]A'!A1");
    ASSERT_EQ(wb.external_links().size(), 1U);
    const ExternalLinkSpelling saved = spell_link(wb, wb.external_links().front());
    EXPECT_EQ(saved.target, c.target);
    EXPECT_EQ(saved.absolute_target, c.absolute);
    EXPECT_EQ(saved.absolute_rel_id, "rId2");
    EXPECT_EQ(saved.relative_target, c.relative);
    if (*c.relative != '\0') {
      EXPECT_EQ(saved.relative_rel_id, "rId3");
    }
  }
}

}  // namespace
}  // namespace formulon
