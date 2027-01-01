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
// (f) External links are numbered by first use at load.
// ---------------------------------------------------------------------------

std::string BaseName(const std::string& path) {
  const std::size_t slash = path.find_last_of('/');
  return slash == std::string::npos ? path : path.substr(slash + 1U);
}

/// The base names of the links' targets in index order.
std::vector<std::string> LinkTargets(const Workbook& wb) {
  std::vector<std::string> out;
  for (const ExternalLinkRecord* rec : wb.external_links_by_index(/*skip_ole_dde=*/false)) {
    out.push_back(BaseName(rec->target.empty() ? rec->absolute_target : rec->target));
  }
  return out;
}

/// The base names of the links' targets in the order the file stored them: a loaded link keeps its part path, and
/// a part's number is its stored position.
std::vector<std::string> StoredTargets(const Workbook& wb) {
  std::vector<std::pair<int, std::string>> numbered;
  for (const ExternalLinkRecord& rec : wb.external_links()) {
    const std::size_t digits = rec.part_path.find_first_of("0123456789");
    EXPECT_NE(digits, std::string::npos) << rec.part_path;
    numbered.emplace_back(digits == std::string::npos ? 0 : std::atoi(rec.part_path.c_str() + digits),
                          BaseName(rec.target.empty() ? rec.absolute_target : rec.target));
  }
  std::sort(numbered.begin(), numbered.end());
  std::vector<std::string> out;
  for (const auto& entry : numbered) {
    out.push_back(entry.second);
  }
  return out;
}

/// Every cell formula as `sheet:row:col=text`, sorted.
std::vector<std::string> CellFormulas(const Workbook& wb) {
  std::vector<std::string> out;
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    for (const auto& row : wb.sheet(i).rows()) {
      for (const RowCells::Entry entry : row.second) {
        if (!entry.cell.formula_text.empty()) {
          out.push_back(std::to_string(i) + ":" + std::to_string(row.first) + ":" + std::to_string(entry.col) + "=" +
                        entry.cell.formula_text);
        }
      }
    }
  }
  std::sort(out.begin(), out.end());
  return out;
}

// In the external_link_renumber fixtures each link's absolute path is normalised to a neutral home directory;
// nothing else in the packages is edited. The xlsb_third_active pair and xlsb_no_tail_reopened are Excel's packages
// unedited; xlsb_no_tail_input is the engine's xlsb writer's.
struct RenumberRow {
  const char* row;
  const char* authored_extension;
  /// True when Excel's save drops a link nothing uses, so its book has fewer links than the authored one.
  bool drops_unused;
};

constexpr RenumberRow kRenumberRows[] = {
    {"in_use_order", ".xlsx", false},          {"out_of_use_order", ".xlsx", false},
    {"xlsb_in_use_order", ".xlsb", false},     {"unused_link", ".xlsx", true},
    {"sheets_in_tab_order", ".xlsx", false},   {"names_in_stored_order", ".xlsx", false},
    {"sheet_name_first", ".xlsx", false},      {"book_name_first", ".xlsx", false},
    {"external_defined_name", ".xlsx", false},
};

Workbook LoadRenumberAuthored(const RenumberRow& row) {
  return LoadFixture(std::string("external_link_renumber/") + row.row + "_authored", row.authored_extension);
}

Workbook LoadRenumberSaved(const RenumberRow& row) {
  return LoadFixture(std::string("external_link_renumber/") + row.row + "_saved", ".xlsx");
}

/// The links of `ours` in index order against Excel's `saved`: equal, or `saved` is the used prefix when Excel's
/// save drops unused links.
void ExpectLinkOrder(const RenumberRow& row, const std::vector<std::string>& ours,
                     const std::vector<std::string>& saved) {
  if (row.drops_unused) {
    ASSERT_LE(saved.size(), ours.size());
    EXPECT_TRUE(std::equal(saved.begin(), saved.end(), ours.begin()));
  } else {
    EXPECT_EQ(ours, saved);
  }
}

// Excel's save writes the order its load gave, and its own saves are renumbered again on the next load, so the
// comparison is against the order the saved file stores.
TEST(ExternalLinkRenumber, LoadNumbersLinksAsExcelDoes) {
  for (const RenumberRow& row : kRenumberRows) {
    SCOPED_TRACE(row.row);
    const Workbook authored = LoadRenumberAuthored(row);
    const Workbook saved = LoadRenumberSaved(row);
    ExpectLinkOrder(row, LinkTargets(authored), StoredTargets(saved));
  }
}

TEST(ExternalLinkRenumber, XlsxSaveMatchesExcelsSave) {
  for (const RenumberRow& row : kRenumberRows) {
    SCOPED_TRACE(row.row);
    const Workbook saved = LoadRenumberSaved(row);
    Workbook authored = LoadRenumberAuthored(row);
    auto bytes = io::write_ooxml(authored);
    ASSERT_TRUE(static_cast<bool>(bytes)) << bytes.error().message();
    const Workbook reloaded = LoadBytes(bytes.value());
    EXPECT_EQ(StoredTargets(reloaded), StoredTargets(saved));
    EXPECT_EQ(CellFormulas(reloaded), CellFormulas(saved));
  }
}

TEST(ExternalLinkRenumber, XlsbSaveMatchesExcelsSave) {
  for (const RenumberRow& row : kRenumberRows) {
    SCOPED_TRACE(row.row);
    const Workbook saved = LoadRenumberSaved(row);
    Workbook authored = LoadRenumberAuthored(row);
    auto bytes = io::xlsb::write_xlsb(authored);
    ASSERT_TRUE(static_cast<bool>(bytes)) << bytes.error().message();
    const Workbook reloaded = LoadXlsbBytes(bytes.value());
    EXPECT_EQ(StoredTargets(reloaded), StoredTargets(saved));
    EXPECT_EQ(CellFormulas(reloaded), CellFormulas(saved));
  }
}

struct ReopenRow {
  /// Fixture stem, under tests/fixtures/excel, of the book Excel opened.
  const char* input;
  /// Fixture stem of Excel's save of it, opened with no edit.
  const char* reopened;
};

constexpr ReopenRow kReopenRows[] = {
    {"extlink_gap_nameonly_excel", "external_link_renumber/name_link_reopened"},
    {"external_link_renumber/names_in_stored_order_saved", "external_link_renumber/names_in_stored_order_reopened"},
    {"external_link_renumber/sheet_name_first_saved", "external_link_renumber/sheet_name_first_reopened"},
    {"external_link_renumber/second_sheet_active_input", "external_link_renumber/second_sheet_active_reopened"},
    {"external_link_renumber/name_link_before_cells_input", "external_link_renumber/name_link_before_cells_reopened"},
    {"external_link_renumber/no_calc_chain_input", "external_link_renumber/no_calc_chain_reopened"},
    {"external_link_renumber/relative_cell_refs_input", "external_link_renumber/relative_cell_refs_reopened"},
    {"external_link_renumber/first_sheet_excel_save_input", "external_link_renumber/first_sheet_excel_save_reopened"},
    {"external_link_renumber/bare_link_targets_input", "external_link_renumber/bare_link_targets_reopened"},
    {"external_link_renumber/first_sheet_active_input", "external_link_renumber/first_sheet_active_reopened"},
    {"external_link_renumber/second_of_three_active_input", "external_link_renumber/second_of_three_active_reopened"},
    {"external_link_renumber/third_of_three_active_input", "external_link_renumber/third_of_three_active_reopened"},
    {"external_link_renumber/middle_active_rest_in_tab_order_input",
     "external_link_renumber/middle_active_rest_in_tab_order_reopened"},
    {"external_link_renumber/last_active_input", "external_link_renumber/last_active_reopened"},
    {"external_link_renumber/no_active_tab_input", "external_link_renumber/no_active_tab_reopened"},
    {"external_link_renumber/excel_session_book_input", "external_link_renumber/excel_session_book_reopened"},
};

// Names first, then cells from the active sheet (activeTab, else the first sheet; tabSelected is not read), then the
// other sheets in tab order. Several inputs are Excel's own saves, which are not fixed points of its load.
TEST(ExternalLinkRenumber, AReopenNumbersLinksAsExcelDoes) {
  for (const ReopenRow& row : kReopenRows) {
    SCOPED_TRACE(row.input);
    const Workbook input = LoadFixture(row.input, ".xlsx");
    const Workbook reopened = LoadFixture(row.reopened, ".xlsx");
    ASSERT_FALSE(input.external_links().empty());
    EXPECT_EQ(LinkTargets(input), StoredTargets(reopened));
  }
}

// An xlsb whose active tab is the third sheet, with its links stored S2, S1, S3 and the XTIs naming them in that order:
// the links are numbered by first use in the XTI list, which here is the stored order, not from the active sheet.
TEST(ExternalLinkRenumber, AnXlsbReopenNumbersLinksByFirstXtiUse) {
  const Workbook input = LoadFixture("external_link_renumber/xlsb_third_active_input", ".xlsb");
  const Workbook reopened = LoadFixture("external_link_renumber/xlsb_third_active_reopened", ".xlsx");
  ASSERT_EQ(input.active_sheet(), 2U);
  EXPECT_EQ(LinkTargets(input), StoredTargets(reopened));
}

/// The `<f>` texts of every worksheet part `xl/worksheets/sheet<n>.xml`, in sheet then document order.
std::vector<std::string> StoredSheetFormulas(const std::vector<std::uint8_t>& package) {
  std::vector<std::string> out;
  for (int n = 1;; ++n) {
    const std::string name = "xl/worksheets/sheet" + std::to_string(n) + ".xml";
    const std::string part = ZipPart(package, name.c_str());
    if (part.empty()) {
      return out;
    }
    for (std::size_t at = part.find("<f"); at != std::string::npos; at = part.find("<f", at + 1)) {
      const std::size_t open_end = part.find('>', at);
      if (part[at + 2] != '>' && part[at + 2] != ' ') {
        continue;
      }
      const std::size_t close = part.find("</f>", open_end);
      if (open_end == std::string::npos || part[open_end - 1] == '/' || close == std::string::npos) {
        continue;
      }
      out.push_back(std::to_string(n) + ":" + part.substr(open_end + 1, close - open_end - 1));
    }
  }
}

/// Saves an xlsb's load as .xlsx and expects the link order and the stored `[n]` cell formulas of Excel's save of it.
void ExpectXlsbReopenAsExcel(const char* input_stem, const char* reopened_stem) {
  const Workbook input = LoadFixture(input_stem, ".xlsb");
  auto saved = io::write_ooxml(input);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  auto reloaded = io::read_ooxml(io::ByteSpan{saved.value().data(), saved.value().size()});
  ASSERT_TRUE(static_cast<bool>(reloaded)) << reloaded.error().message();
  const Workbook excel = LoadFixture(reopened_stem, ".xlsx");
  EXPECT_EQ(StoredTargets(reloaded.value().workbook), StoredTargets(excel));
  const std::vector<std::uint8_t> excel_package =
      ReadFileBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/" + reopened_stem + ".xlsx");
  const std::vector<std::string> excel_formulas = StoredSheetFormulas(excel_package);
  ASSERT_FALSE(excel_formulas.empty());
  EXPECT_EQ(StoredSheetFormulas(saved.value()), excel_formulas);
}

// One-sheet xlsb written by the engine's xlsb writer, links stored First, Second, A1 naming Second first.
TEST(ExternalLinkRenumber, AnXlsbLoadNumbersLinksByFirstXtiUse) {
  {
    const Workbook input = LoadFixture("external_link_renumber/xlsb_no_tail_input", ".xlsb");
    EXPECT_EQ(LinkTargets(input), (std::vector<std::string>{"Second.xlsx", "First.xlsx"}));
  }
  ExpectXlsbReopenAsExcel("external_link_renumber/xlsb_no_tail_input", "external_link_renumber/xlsb_no_tail_reopened");
}

// XTIs name the stored books out of order, whoever wrote the file.
TEST(ExternalLinkRenumber, AnXlsbWithPermutedXtisReopensAsExcel) {
  ExpectXlsbReopenAsExcel("external_link_renumber/xti_permuted_excel_input",
                          "external_link_renumber/xti_permuted_excel_reopened");
  ExpectXlsbReopenAsExcel("external_link_renumber/xti_permuted_engine_input",
                          "external_link_renumber/xti_permuted_engine_reopened");
}

// A supporting book no XTI names is dropped on save and the named ones keep their relative order.
TEST(ExternalLinkRenumber, AnXlsbBookNoXtiNamesIsDroppedOnSave) {
  ExpectXlsbReopenAsExcel("external_link_renumber/xti_unnamed_book_input",
                          "external_link_renumber/xti_unnamed_book_reopened");
}

/// Loads an input fixture, saves it as .xlsx, and returns the saved package; `excel` receives Excel's own save.
std::vector<std::uint8_t> SaveRuleFixture(const std::string& stem, std::vector<std::uint8_t>* excel) {
  const Workbook input = LoadFixture(stem + "_input", ".xlsx");
  auto saved = io::write_ooxml(input);
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message());
  *excel = ReadFileBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/" + stem + "_saved.xlsx");
  return saved ? saved.value() : std::vector<std::uint8_t>{};
}

/// `StoredTargets` over the links the file stored as parts; a load also binds links a formula names by path alone.
std::vector<std::string> LinkPartTargets(const Workbook& wb) {
  Workbook parts = Workbook::create_empty();
  std::vector<ExternalLinkRecord> links;
  for (const ExternalLinkRecord& rec : wb.external_links()) {
    if (rec.part_path.find_first_of("0123456789") != std::string::npos) {
      links.push_back(rec);
    }
  }
  parts.set_external_links(std::move(links));
  return StoredTargets(parts);
}

/// The stored link targets of a saved package, by file name, in stored order.
std::vector<std::string> StoredTargetsOf(const std::vector<std::uint8_t>& package) {
  auto loaded = io::read_ooxml(io::ByteSpan{package.data(), package.size()});
  EXPECT_TRUE(static_cast<bool>(loaded)) << (loaded ? "" : loaded.error().message());
  return loaded ? LinkPartTargets(loaded.value().workbook) : std::vector<std::string>{};
}

// Links are numbered by first use and a rule naming a book without a link part creates its link.
TEST(ExternalLinkRuleText, ARuleNamingAnUnlinkedBookCreatesItsLinkInFirstUseOrder) {
  std::vector<std::uint8_t> excel;
  const std::vector<std::uint8_t> ours = SaveRuleFixture("external_link_renumber/rule_unlinked_book", &excel);
  const std::vector<std::string> expected = StoredTargetsOf(excel);
  ASSERT_EQ(expected.size(), 4U);
  EXPECT_EQ(StoredTargetsOf(ours), expected);
  EXPECT_EQ(StoredSheetFormulas(ours), StoredSheetFormulas(excel));
}

/// The values of `attribute` on each element opening with `<tag` in `part`.
std::vector<std::string> AttributeValues(const std::string& part, std::string_view tag, std::string_view attribute) {
  std::vector<std::string> out;
  const std::string open = "<" + std::string(tag);
  for (std::size_t at = part.find(open); at != std::string::npos; at = part.find(open, at + 1U)) {
    const std::size_t end = part.find('>', at);
    const std::string element = part.substr(at, end - at);
    const std::string key = " " + std::string(attribute) + "=\"";
    const std::size_t value = element.find(key);
    if (value != std::string::npos) {
      const std::size_t from = value + key.size();
      out.push_back(element.substr(from, element.find('"', from) - from));
    }
  }
  return out;
}

/// A rule naming an unlinked book creates a third link; its relationships and alternate URLs match Excel's save.
void ExpectCreatedLinkMatchesExcel(const std::string& stem) {
  std::vector<std::uint8_t> excel;
  const std::vector<std::uint8_t> ours = SaveRuleFixture("external_link_renumber/" + stem, &excel);
  const char* rels = "xl/externalLinks/_rels/externalLink3.xml.rels";
  const char* body = "xl/externalLinks/externalLink3.xml";
  const std::string excel_rels = ZipPart(excel, rels);
  const std::string our_rels = ZipPart(ours, rels);
  ASSERT_FALSE(AttributeValues(excel_rels, "Relationship", "Target").empty());
  EXPECT_EQ(AttributeValues(our_rels, "Relationship", "Id"), AttributeValues(excel_rels, "Relationship", "Id"));
  EXPECT_EQ(AttributeValues(our_rels, "Relationship", "Target"), AttributeValues(excel_rels, "Relationship", "Target"));
  EXPECT_EQ(TextsBetween(ZipPart(ours, body), "<xxl21:alternateUrls>", "</xxl21:alternateUrls>"),
            TextsBetween(ZipPart(excel, body), "<xxl21:alternateUrls>", "</xxl21:alternateUrls>"));
  EXPECT_EQ(TextsBetween(ZipPart(ours, "xl/worksheets/sheet1.xml"), "<xm:f>", "</xm:f>"),
            TextsBetween(ZipPart(excel, "xl/worksheets/sheet1.xml"), "<xm:f>", "</xm:f>"));
}

// A created link is spelled relative to the folder of the book that names it, as Excel spells it.
TEST(ExternalLinkRuleText, ACreatedLinkTargetIsRelativeToTheBooksFolder) {
  std::vector<std::uint8_t> excel;
  const std::vector<std::uint8_t> ours = SaveRuleFixture("external_link_renumber/rule_unlinked_book", &excel);
  const char* rels = "xl/externalLinks/_rels/externalLink3.xml.rels";
  const std::vector<std::string> excel_target = TextsBetween(ZipPart(excel, rels), "Target=\"", "\"");
  const std::vector<std::string> our_target = TextsBetween(ZipPart(ours, rels), "Target=\"", "\"");
  ASSERT_FALSE(excel_target.empty());
  ASSERT_FALSE(our_target.empty());
  EXPECT_EQ(our_target.front(), excel_target.front());
}

TEST(ExternalLinkRuleText, ACreatedLinkBelowTheFolderIsItsOnlyRelativeTarget) {
  ExpectCreatedLinkMatchesExcel("created_link_below_folder");
  ExpectCreatedLinkMatchesExcel("created_link_deep_below_folder");
}

TEST(ExternalLinkRuleText, ACreatedLinkInTheParentFolderAddsARelativeUrl) {
  ExpectCreatedLinkMatchesExcel("created_link_in_parent");
}

TEST(ExternalLinkRuleText, ACreatedLinkInASiblingFolderAddsARelativeUrl) {
  ExpectCreatedLinkMatchesExcel("created_link_in_sibling");
  ExpectCreatedLinkMatchesExcel("created_link_deep_in_sibling");
}

TEST(ExternalLinkRuleText, ACreatedLinkInAFolderSharingTheNamePrefixIsNotBelowTheFolder) {
  ExpectCreatedLinkMatchesExcel("created_link_in_prefix_sibling");
}

/// How a book whose rule folder is `folder` saves the link a rule over `path` + `[Zed.xlsx]` creates.
ExternalLinkSpelling CreatedLinkFor(const std::string& folder, const std::string& path) {
  Workbook wb = Workbook::create_empty();
  wb.set_loaded_abs_path(folder);
  wb.bind_external_books("'" + path + "[Zed.xlsx]A'!A1");
  return spell_link(wb, wb.external_links().back());
}

TEST(ExternalLinkCreatedSpelling, BelowTheFolderIsTheOnlyTarget) {
  const ExternalLinkSpelling spelling = CreatedLinkFor("/work/m", "/work/m/sub/");
  EXPECT_EQ(spelling.target, "sub/Zed.xlsx");
  EXPECT_TRUE(spelling.relative_target.empty());
}

TEST(ExternalLinkCreatedSpelling, BelowTheParentIsAnAlternate) {
  const ExternalLinkSpelling spelling = CreatedLinkFor("/work/m", "/work/z/deep/");
  EXPECT_EQ(spelling.relative_target, "../z/deep/Zed.xlsx");
  EXPECT_EQ(spelling.target, "/work/z/deep/Zed.xlsx");
}

TEST(ExternalLinkCreatedSpelling, ASiblingSharingTheNamePrefixIsBelowTheParent) {
  const ExternalLinkSpelling spelling = CreatedLinkFor("/work/m", "/work/mx/");
  EXPECT_EQ(spelling.relative_target, "../mx/Zed.xlsx");
  EXPECT_EQ(spelling.target, "/work/mx/Zed.xlsx");
}

TEST(ExternalLinkCreatedSpelling, TwoLevelsUpKeepsTheAbsoluteTarget) {
  const ExternalLinkSpelling spelling = CreatedLinkFor("/work/m/n", "/work/z/");
  EXPECT_EQ(spelling.target, "/work/z/Zed.xlsx");
  EXPECT_TRUE(spelling.relative_target.empty());
}

TEST(ExternalLinkCreatedSpelling, WithoutARuleFolderKeepsTheAbsoluteTarget) {
  const ExternalLinkSpelling spelling = CreatedLinkFor("", "/work/m/");
  EXPECT_EQ(spelling.target, "/work/m/Zed.xlsx");
  EXPECT_TRUE(spelling.relative_target.empty());
}

TEST(ExternalLinkCreatedSpelling, ALinkEnteredBeforeTheBookIsLocatedFollowsTheLocation) {
  Workbook wb = Workbook::create_empty();
  wb.bind_external_books("'/work/m/sub/[Zed.xlsx]A'!A1");
  EXPECT_EQ(spell_link(wb, wb.external_links().back()).target, "/work/m/sub/Zed.xlsx");
  ASSERT_TRUE(static_cast<bool>(wb.set_location(WorkbookLocation{std::string("/work/m"), "Main.xlsx"})));
  const ExternalLinkSpelling spelling = spell_link(wb, wb.external_links().back());
  EXPECT_EQ(spelling.target, "sub/Zed.xlsx");
  EXPECT_TRUE(spelling.relative_target.empty());
}

TEST(ExternalLinkCreatedSpelling, ARetargetedLinkKeepsItsPathAsTargetAndAbsoluteUrl) {
  Workbook wb = Workbook::create_empty();
  wb.set_loaded_abs_path("/work/m");
  wb.bind_external_books("'[Zed.xlsx]A'!A1");
  wb.bind_external_books("'/work/m/sub/[Zed.xlsx]A'!A1");
  ASSERT_EQ(wb.external_links().size(), 1U);
  const ExternalLinkSpelling spelling = spell_link(wb, wb.external_links().back());
  EXPECT_EQ(spelling.target, "/work/m/sub/Zed.xlsx");
  EXPECT_EQ(spelling.absolute_target, "/work/m/sub/Zed.xlsx");
  EXPECT_EQ(spelling.absolute_rel_id, "rId2");
  EXPECT_TRUE(spelling.relative_target.empty());
}

TEST(ExternalLinkCreatedSpelling, ALinkEnteredBeforeTheFolderIsLoadedFollowsTheFolder) {
  Workbook wb = Workbook::create_empty();
  wb.bind_external_books("'/work/z/deep/[Zed.xlsx]A'!A1");
  wb.set_loaded_abs_path("/work/m");
  const ExternalLinkSpelling spelling = spell_link(wb, wb.external_links().back());
  EXPECT_EQ(spelling.target, "/work/z/deep/Zed.xlsx");
  EXPECT_EQ(spelling.relative_target, "../z/deep/Zed.xlsx");
  EXPECT_EQ(spelling.relative_rel_id, "rId2");
}

// A rule over a link whose book path is dead is stored as an x14 rule on the `#REF!` spelling of the book, in the
// folder the link's target resolves to.
TEST(ExternalLinkRuleText, ADeadPathRuleIsStoredAsAnX14RuleOnTheBookName) {
  std::vector<std::uint8_t> excel;
  const std::vector<std::uint8_t> ours = SaveRuleFixture("external_link_renumber/rule_dead_path", &excel);
  const std::vector<std::string> ours_f = TextsBetween(ZipPart(ours, "xl/worksheets/sheet1.xml"), "<xm:f>", "</xm:f>");
  const std::vector<std::string> excel_f =
      TextsBetween(ZipPart(excel, "xl/worksheets/sheet1.xml"), "<xm:f>", "</xm:f>");
  ASSERT_EQ(ours_f.size(), 1U);
  ASSERT_EQ(excel_f.size(), 1U);
  const std::string tail = "[S2.xlsx]A'!#REF!&gt;0";
  for (const std::string* text : {&ours_f.front(), &excel_f.front()}) {
    ASSERT_GE(text->size(), tail.size());
    EXPECT_EQ(text->substr(text->size() - tail.size()), tail);
  }
  EXPECT_EQ(ours_f.front(), excel_f.front());
}

// A rule naming an external defined name keeps the links in first-use order and is stored as Excel stores it.
TEST(ExternalLinkRuleText, ARuleNamingAnExternalNameKeepsLinksInFirstUseOrder) {
  std::vector<std::uint8_t> excel;
  const std::vector<std::uint8_t> ours = SaveRuleFixture("external_link_renumber/rule_external_name", &excel);
  const std::vector<std::string> expected = StoredTargetsOf(excel);
  ASSERT_EQ(expected.size(), 2U);
  EXPECT_EQ(StoredTargetsOf(ours), expected);
  const std::vector<std::string> ours_rule =
      TextsBetween(ZipPart(ours, "xl/worksheets/sheet1.xml"), "<formula>", "</formula>");
  const std::vector<std::string> excel_rule =
      TextsBetween(ZipPart(excel, "xl/worksheets/sheet1.xml"), "<formula>", "</formula>");
  ASSERT_FALSE(excel_rule.empty());
  EXPECT_EQ(ours_rule, excel_rule);
}

constexpr char kRuleSheetPart[] = "xl/worksheets/sheet1.xml";
constexpr char kRuleSheetBinPart[] = "xl/worksheets/sheet1.bin";
constexpr char kM21Folder[] = "/Users/libraz/Library/Containers/com.microsoft.Excel/Data/m21/";

// A rule over a book-scope external name stays in the legacy block, spelled by the book's path.
TEST(ExternalLinkRuleText, ARuleOverAnExternalNameIsStoredInTheLegacyBlockByBookPath) {
  std::vector<std::uint8_t> excel;
  const std::vector<std::uint8_t> ours = SaveRuleFixture("external_link_renumber/rule_external_name_sum", &excel);
  const std::vector<std::string> excel_rule = TextsBetween(ZipPart(excel, kRuleSheetPart), "<formula>", "</formula>");
  ASSERT_EQ(excel_rule.size(), 1U);
  EXPECT_EQ(TextsBetween(ZipPart(ours, kRuleSheetPart), "<formula>", "</formula>"), excel_rule);
  EXPECT_EQ(ZipPart(ours, kRuleSheetPart).find("<xm:f>"), std::string::npos);
}

// The same rule saved as .xlsb is a legacy rule record whose formula names the external name.
TEST(ExternalLinkRuleText, AnExternalNameRuleIsStoredAsALegacyXlsbRecord) {
  const Workbook input = LoadFixture("external_link_renumber/rule_external_name_sum_input", ".xlsx");
  auto saved = io::xlsb::write_xlsb(input);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  const std::vector<std::uint8_t> excel = ReadFileBytes(
      std::string(FORMULON_FIXTURES_DIR) + "/excel/external_link_renumber/rule_external_name_sum_saved.xlsb");
  const std::vector<std::string> excel_rules = RecordPayloads(ZipPart(excel, kRuleSheetBinPart), 463U);
  ASSERT_EQ(excel_rules.size(), 1U);
  EXPECT_EQ(RecordPayloads(ZipPart(saved.value(), kRuleSheetBinPart), 463U), excel_rules);
}

// A validation over a book-scope external name spells the book by its path.
TEST(ExternalLinkRuleText, AValidationOverAnExternalNameIsSpelledByBookPath) {
  std::vector<std::uint8_t> excel;
  const std::vector<std::uint8_t> ours = SaveRuleFixture("external_link_renumber/dv_external_name", &excel);
  const std::vector<std::string> excel_formula =
      TextsBetween(ZipPart(excel, kRuleSheetPart), "<formula1>", "</formula1>");
  ASSERT_EQ(excel_formula.size(), 1U);
  EXPECT_EQ(TextsBetween(ZipPart(ours, kRuleSheetPart), "<formula1>", "</formula1>"), excel_formula);
}

TEST(ExternalLinkRuleText, AValidationOverAnExternalNameIsStoredAsAnXlsbRecord) {
  const Workbook input = LoadFixture("external_link_renumber/dv_external_name_input", ".xlsx");
  auto saved = io::xlsb::write_xlsb(input);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  const std::vector<std::uint8_t> excel =
      ReadFileBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/external_link_renumber/dv_external_name_saved.xlsb");
  const std::vector<std::string> excel_dvs = RecordPayloads(ZipPart(excel, kRuleSheetBinPart), 64U);
  ASSERT_EQ(excel_dvs.size(), 1U);
  EXPECT_EQ(RecordPayloads(ZipPart(saved.value(), kRuleSheetBinPart), 64U), excel_dvs);
}

// The folder a file records for itself is kept apart from the location and is not written back.
TEST(ExternalLinkLoadedFolder, AnAbsPathIsKeptWithoutSettingTheLocation) {
  for (const char* fixture : {"external_link_renumber/rule_external_name_sum_input.xlsx",
                              "external_link_renumber/rule_external_name_sum_saved.xlsb"}) {
    const std::string name(fixture);
    const std::size_t dot = name.find_last_of('.');
    const Workbook wb = LoadFixture(name.substr(0, dot), name.substr(dot));
    EXPECT_EQ(wb.loaded_abs_path(), kM21Folder) << fixture;
    EXPECT_FALSE(wb.location().has_value()) << fixture;
  }
}

/// A book saved at `/a/b` and loaded from `loaded` (empty for none), with `located` as its location when set.
Workbook BookInFolders(bool located, const std::string& loaded) {
  Workbook wb = Workbook::create_empty();
  if (located) {
    auto set = wb.set_location(WorkbookLocation{std::string("/a/b"), "Book.xlsx"});
    EXPECT_TRUE(static_cast<bool>(set));
  }
  wb.set_loaded_abs_path(loaded);
  return wb;
}

ExternalLinkRecord LinkTargeting(std::string target) {
  ExternalLinkRecord rec;
  rec.index = 1U;
  rec.target = std::move(target);
  return rec;
}

TEST(ExternalLinkLoadedFolder, TheBookPathResolvesAgainstTheFolderTheBookIsIn) {
  const ExternalLinkRecord rel = LinkTargeting("S1.xlsx");
  EXPECT_EQ(linked_book_path(BookInFolders(true, ""), rel), "/a/b/S1.xlsx");
  EXPECT_EQ(linked_book_path(BookInFolders(true, "/a/b/"), rel), "/a/b/S1.xlsx");
  EXPECT_EQ(linked_book_path(BookInFolders(false, "/a/b/"), rel), "/a/b/S1.xlsx");
}

TEST(ExternalLinkLoadedFolder, AMovedBookOrOneWithNoFolderKeepsTheLinkSpelling) {
  const ExternalLinkRecord rel = LinkTargeting("S1.xlsx");
  EXPECT_TRUE(linked_book_path(BookInFolders(true, "/elsewhere/"), rel).empty());
  EXPECT_TRUE(linked_book_path(BookInFolders(false, ""), rel).empty());
}

TEST(ExternalLinkLoadedFolder, ATargetIsJoinedOrUsedAsStored) {
  const Workbook wb = BookInFolders(true, "");
  EXPECT_EQ(linked_book_path(wb, LinkTargeting("x/S1.xlsx")), "/a/b/x/S1.xlsx");
  EXPECT_TRUE(linked_book_path(wb, LinkTargeting("../x/S1.xlsx")).empty());
  EXPECT_EQ(linked_book_path(wb, LinkTargeting("/other/dir/S1.xlsx")), "/other/dir/S1.xlsx");
  EXPECT_TRUE(linked_book_path(wb, LinkTargeting("")).empty());
}

/// The `Target` of every relationship in a link part's rels file, sorted.
std::vector<std::string> LinkRelTargets(const std::vector<std::uint8_t>& package, int link) {
  const std::string name = "xl/externalLinks/_rels/externalLink" + std::to_string(link) + ".xml.rels";
  std::vector<std::string> out = TextsBetween(ZipPart(package, name.c_str()), "Target=\"", "\"");
  std::sort(out.begin(), out.end());
  return out;
}

// An Excel-made xlsb saved as xlsx keeps each link's absolute location, so the formulas spell the books by path.
TEST(ExternalLinkXlsbToXlsx, LinksKeepTheirAbsoluteLocation) {
  const Workbook input = LoadFixture("external_link_renumber/xti_permuted_excel_input", ".xlsb");
  auto saved = io::write_ooxml(input);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  auto reloaded = io::read_ooxml(io::ByteSpan{saved.value().data(), saved.value().size()});
  ASSERT_TRUE(static_cast<bool>(reloaded)) << reloaded.error().message();
  const Workbook excel = LoadFixture("external_link_renumber/xti_permuted_excel_reopened", ".xlsx");
  EXPECT_EQ(CellFormulas(reloaded.value().workbook), CellFormulas(excel));
  const std::vector<std::uint8_t> excel_package = ReadFileBytes(
      std::string(FORMULON_FIXTURES_DIR) + "/excel/external_link_renumber/xti_permuted_excel_reopened.xlsx");
  // Link 3 carries no relative URL.
  EXPECT_EQ(LinkRelTargets(saved.value(), 3), LinkRelTargets(excel_package, 3));
  ASSERT_EQ(LinkRelTargets(excel_package, 1).size(), 3U);
  EXPECT_EQ(LinkRelTargets(saved.value(), 1), LinkRelTargets(excel_package, 1));
  EXPECT_EQ(LinkRelTargets(saved.value(), 2), LinkRelTargets(excel_package, 2));
}

/// Every link's relative target, in link order.
std::vector<std::string> RelativeTargets(const Workbook& wb) {
  std::vector<std::string> out;
  for (const ExternalLinkRecord& rec : wb.external_links()) {
    out.push_back(rec.relative_target);
  }
  return out;
}

/// Expects `targets` to hold at least one link and a relative target on each.
void ExpectEveryLinkRelative(const std::vector<std::string>& targets) {
  ASSERT_FALSE(targets.empty());
  for (const std::string& target : targets) {
    EXPECT_FALSE(target.empty());
  }
}

// An xlsx external link keeps its relative URL through a save and reload.
TEST(ExternalLinkRelativeUrl, XlsxRoundTripKeepsTheRelativeUrl) {
  for (const char* stem :
       {"external_link_renumber/excel_session_book_input", "external_link_renumber/first_sheet_active_input"}) {
    SCOPED_TRACE(stem);
    const Workbook input = LoadFixture(stem, ".xlsx");
    const std::vector<std::string> loaded = RelativeTargets(input);
    ExpectEveryLinkRelative(loaded);
    auto saved = io::write_ooxml(input);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    EXPECT_EQ(RelativeTargets(LoadBytes(saved.value())), loaded);
    EXPECT_NE(ZipPart(saved.value(), kLink1).find("<xxl21:relativeUrl r:id=\"rId3\"/>"), std::string::npos);
    const std::vector<std::string> ids = TextsBetween(ZipPart(saved.value(), kLink1Rels), "Id=\"", "\"");
    EXPECT_EQ(std::set<std::string>(ids.begin(), ids.end()), (std::set<std::string>{"rId1", "rId2", "rId3"}));
  }
}

// A link without a relative URL writes none.
TEST(ExternalLinkRelativeUrl, ALinkWithoutOneWritesNone) {
  const Workbook input = LoadFixture("cf_dv_external_link/x14_cf_real_path_link", ".xlsx");
  auto saved = io::write_ooxml(input);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  EXPECT_EQ(ZipPart(saved.value(), kLink1).find("relativeUrl"), std::string::npos);
}

// The relative URL survives a conversion from xlsx to xlsb.
TEST(ExternalLinkRelativeUrl, XlsxToXlsbKeepsTheRelativeUrl) {
  const Workbook input = LoadFixture("external_link_renumber/excel_session_book_input", ".xlsx");
  const std::vector<std::string> loaded = RelativeTargets(input);
  ExpectEveryLinkRelative(loaded);
  auto saved = io::xlsb::write_xlsb(input);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  EXPECT_EQ(RelativeTargets(LoadXlsbBytes(saved.value())), loaded);
}

// An xlsb read holds the relative URLs Excel's xlsx twin holds, and an xlsb round trip keeps them.
TEST(ExternalLinkRelativeUrl, XlsbReadMatchesTheXlsxTwinAndRoundTrips) {
  const Workbook xlsb = LoadFixture("external_link_renumber/name_link_reopened", ".xlsb");
  const std::vector<std::string> loaded = RelativeTargets(xlsb);
  ExpectEveryLinkRelative(loaded);
  EXPECT_EQ(loaded, RelativeTargets(LoadFixture("external_link_renumber/name_link_reopened", ".xlsx")));

  const Workbook third = LoadFixture("external_link_renumber/xlsb_third_active_input", ".xlsb");
  const std::vector<std::string> third_loaded = RelativeTargets(third);
  // The third link's alternate-URL record carries no relative id.
  ASSERT_EQ(third_loaded.size(), 3U);
  EXPECT_FALSE(third_loaded[0].empty());
  EXPECT_FALSE(third_loaded[1].empty());
  EXPECT_TRUE(third_loaded[2].empty());
  auto saved = io::xlsb::write_xlsb(third);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  EXPECT_EQ(RelativeTargets(LoadXlsbBytes(saved.value())), third_loaded);
}

/// The calculated-column and totals-row formula texts of every table part in the package `bytes`, sorted.
std::vector<std::string> TablePartFormulas(const std::vector<std::uint8_t>& bytes) {
  std::vector<std::string> out;
  io::ZipReader zip;
  if (!zip.open(io::ByteSpan{bytes.data(), bytes.size()})) {
    ADD_FAILURE() << "unreadable package";
    return out;
  }
  for (const std::string& name : zip.list_entries()) {
    if (name.rfind("xl/tables/table", 0) != 0 || name.find("/_rels/") != std::string::npos) {
      continue;
    }
    auto part = zip.read_entry(name);
    pugi::xml_document doc;
    if (!part || !doc.load_buffer(part.value().data(), part.value().size())) {
      ADD_FAILURE() << "unreadable table part " << name;
      continue;
    }
    for (const pugi::xpath_node& f :
         doc.select_nodes("//*[local-name()='calculatedColumnFormula' or local-name()='totalsRowFormula']")) {
      out.emplace_back(f.node().text().get());
    }
  }
  std::sort(out.begin(), out.end());
  return out;
}

/// Expects the link order of a save of `link_holder_order/<book>.xlsx` to equal Excel's save of it, and its table
/// formulas to spell the same link numbers.
void ExpectHolderOrderAsExcel(const char* book) {
  const std::string stem = std::string("link_holder_order/") + book;
  const Workbook input = LoadFixture(stem, ".xlsx");
  auto saved = io::write_ooxml(input);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  EXPECT_EQ(LinkPartTargets(LoadBytes(saved.value())), LinkPartTargets(LoadFixture(stem + "_saved", ".xlsx")));
  const std::vector<std::string> excel_tables =
      TablePartFormulas(ReadFileBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/" + stem + "_saved.xlsx"));
  if (std::string_view(book).rfind("table_", 0) == 0) {
    EXPECT_FALSE(excel_tables.empty());
  }
  EXPECT_EQ(TablePartFormulas(saved.value()), excel_tables);
}

// Books with links S1, S2, S3 stored, Sheet1!A1 naming S1 and two other holders naming S2 and S3: a chart, a 2007 or
// x14-only conditional format, a chartsheet's chart or a table formula, on one sheet or on two. Excel numbers the
// links by one walk: each sheet in walk order with its cells, then its rule holders in element order, then its charts
// in drawing anchor order, a chartsheet at its tab, and every table's formulas after the whole sheet walk. A load
// follows that walk, so a save matches Excel's link order and its spelling of table formulas.
TEST(ExternalLinkRenumber, ChartAndTableLinksFollowTheWalk) {
  for (const char* book : {"chart_cf", "chart_cf_swapped", "chart_x14", "chart_x14_swapped", "chart_sheet2_cf_sheet3",
                           "chart_sheet2_cf_sheet3_swapped", "chartsheet_cf", "chartsheet_cf_swapped", "table_x14",
                           "table_x14_swapped", "table_chart", "table_chart_swapped", "table_sheet1_cf_sheet2",
                           "table_sheet1_cf_sheet2_swapped", "table_sheet2_cf_sheet3", "table_sheet2_cf_sheet3_swapped",
                           "table_sheet1_chart_sheet2", "table_sheet1_chart_sheet2_swapped"}) {
    SCOPED_TRACE(book);
    ExpectHolderOrderAsExcel(book);
  }
}

/// The `<c:f>` texts of every chart part of `wb`, sorted: Excel renumbers the chart parts themselves.
std::vector<std::string> ChartFormulas(const Workbook& wb) {
  std::vector<std::string> out;
  for (const PassthroughPart& part : wb.passthrough_parts()) {
    if (part.path.rfind("xl/charts/chart", 0) != 0 || part.path.find("/_rels/") != std::string::npos) {
      continue;
    }
    const std::string xml(part.bytes.begin(), part.bytes.end());
    for (std::size_t at = xml.find("<c:f>"); at != std::string::npos; at = xml.find("<c:f>", at)) {
      at += 5U;
      out.push_back(xml.substr(at, xml.find("</c:f>", at) - at));
    }
  }
  std::sort(out.begin(), out.end());
  return out;
}

// A renumbered link is re-spelled in the chart's series formulas as Excel saves it.
TEST(ExternalLinkRenumber, ARenumberedLinkIsRespelledInTheSavedChart) {
  for (const char* book : {"chart_cf", "chart_x14", "chart_sheet2_cf_sheet3_swapped", "chartsheet_cf_swapped"}) {
    SCOPED_TRACE(book);
    const std::string stem = std::string("link_holder_order/") + book;
    const Workbook input = LoadFixture(stem, ".xlsx");
    auto saved = io::write_ooxml(input);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    const std::vector<std::string> formulas = ChartFormulas(LoadBytes(saved.value()));
    EXPECT_FALSE(formulas.empty());
    EXPECT_EQ(formulas, ChartFormulas(LoadFixture(stem + "_saved", ".xlsx")));
  }
}

/// `ChartFormulas` with each `[n]` replaced by the base name of the link it selects.
std::vector<std::string> ChartFormulasByBook(const Workbook& wb) {
  const std::vector<std::string> targets = LinkTargets(wb);
  std::vector<std::string> out = ChartFormulas(wb);
  for (std::string& text : out) {
    for (std::size_t i = 0; i < targets.size(); ++i) {
      const std::string prefix = "[" + std::to_string(i + 1U) + "]";
      if (const std::size_t at = text.find(prefix); at != std::string::npos) {
        text.replace(at, prefix.size(), "[" + targets[i] + "]");
        break;
      }
    }
  }
  std::sort(out.begin(), out.end());
  return out;
}

// An .xlsb load numbers the links by first use in the XTI list; a chart's formulas follow the link they name.
TEST(ExternalLinkRenumber, AChartKeepsItsBooksThroughAnXlsbSave) {
  for (const char* book :
       {"chart_cf", "chart_cf_swapped", "chart_sheet2_cf_sheet3", "chart_sheet2_cf_sheet3_swapped", "chart_x14",
        "chart_x14_swapped", "chartsheet_cf", "chartsheet_cf_swapped", "table_chart", "table_chart_swapped"}) {
    SCOPED_TRACE(book);
    const Workbook input = LoadFixture(std::string("link_holder_order/") + book, ".xlsx");
    const std::vector<std::string> expected = ChartFormulasByBook(input);
    ASSERT_FALSE(expected.empty());
    ASSERT_NE(expected, ChartFormulas(input));
    auto xlsb = io::xlsb::write_xlsb(input);
    ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message();
    const Workbook reopened = LoadXlsbBytes(xlsb.value());
    EXPECT_EQ(ChartFormulasByBook(reopened), expected);
    auto xlsx = io::write_ooxml(reopened);
    ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();
    EXPECT_EQ(ChartFormulasByBook(LoadBytes(xlsx.value())), expected);
  }
}

/// `formulas` with each quoted book path cut to its file name: the fixtures' link directories differ.
std::vector<std::string> WithoutBookDirectories(std::vector<std::string> formulas) {
  for (std::string& text : formulas) {
    for (std::size_t open = text.find('\''); open != std::string::npos; open = text.find('\'', open + 1U)) {
      const std::size_t close = text.find('\'', open + 1U);
      if (close == std::string::npos) {
        break;
      }
      const std::size_t slash = text.rfind('/', close);
      if (slash != std::string::npos && slash > open) {
        text.erase(open + 1U, slash - open);
      }
      open = text.find('\'', open + 1U);
      if (open == std::string::npos) {
        break;
      }
    }
  }
  return formulas;
}

TEST(ExternalLinkRenumber, ASaveOfAReopenStoresExcelsOrder) {
  for (const ReopenRow& row : kReopenRows) {
    SCOPED_TRACE(row.input);
    Workbook input = LoadFixture(row.input, ".xlsx");
    const Workbook reopened = LoadFixture(row.reopened, ".xlsx");
    auto bytes = io::write_ooxml(input);
    ASSERT_TRUE(static_cast<bool>(bytes)) << bytes.error().message();
    const Workbook reloaded = LoadBytes(bytes.value());
    EXPECT_EQ(StoredTargets(reloaded), StoredTargets(reopened));
    EXPECT_EQ(WithoutBookDirectories(CellFormulas(reloaded)), WithoutBookDirectories(CellFormulas(reopened)));
  }
}

TEST(ExternalLinkRenumber, LinksAlreadyInFirstUseOrderAreUntouched) {
  Workbook wb = LoadFixture("external_link_renumber/in_use_order_authored", ".xlsx");
  ASSERT_EQ(wb.external_links().size(), 2U);
  for (std::uint32_t i = 0; i < 2U; ++i) {
    const ExternalLinkRecord& rec = wb.external_links()[i];
    EXPECT_EQ(rec.index, i + 1U);
    EXPECT_EQ(rec.part_path, "xl/externalLinks/externalLink" + std::to_string(i + 1U) + ".xml");
  }
  EXPECT_EQ(LinkTargets(wb), (std::vector<std::string>{"S1.xlsx", "S2.xlsx"}));
}

TEST(ExternalLinkRenumber, LoadedPartsKeepTheirPathsUntilTheNextSave) {
  Workbook wb = LoadFixture("external_link_renumber/out_of_use_order_authored", ".xlsx");
  ASSERT_EQ(LinkTargets(wb), (std::vector<std::string>{"S3.xlsx", "S1.xlsx", "S2.xlsx"}));
  // The first link is the part the file stored as the third.
  EXPECT_EQ(wb.external_links()[0].index, 1U);
  EXPECT_EQ(wb.external_links()[0].part_path, "xl/externalLinks/externalLink3.xml");
}

TEST(ExternalLinkRenumber, SaveWritesEachLinkAtTheDensePathOfItsNumber) {
  Workbook wb = LoadFixture("external_link_renumber/out_of_use_order_authored", ".xlsx");
  auto bytes = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(bytes)) << bytes.error().message();
  const char* rels[] = {"xl/externalLinks/_rels/externalLink1.xml.rels",
                        "xl/externalLinks/_rels/externalLink2.xml.rels",
                        "xl/externalLinks/_rels/externalLink3.xml.rels"};
  const char* targets[] = {"S3.xlsx", "S1.xlsx", "S2.xlsx"};
  for (std::size_t i = 0; i < 3U; ++i) {
    EXPECT_NE(ZipPart(bytes.value(), rels[i]).find(targets[i]), std::string::npos) << rels[i];
  }
  const Workbook reloaded = LoadBytes(bytes.value());
  ASSERT_EQ(reloaded.external_links().size(), 3U);
  for (const ExternalLinkRecord& rec : reloaded.external_links()) {
    EXPECT_EQ(rec.part_path, "xl/externalLinks/externalLink" + std::to_string(rec.index) + ".xml") << rec.index;
  }
}

TEST(ExternalLinkRenumber, ALinkNamedByAConditionalFormatFollowsFirstUse) {
  // A rule formula is held by book name like a cell formula, so its link is numbered by first use. The order between a
  // cell and a rule on the same sheet is unmeasured: this is current behaviour.
  Workbook wb = LoadBytes(EditedFixture(
      "external_link_renumber/out_of_use_order_authored",
      {{kSheet1, Replace("<phoneticPr fontId=\"1\"/>",
                         "<phoneticPr fontId=\"1\"/><conditionalFormatting sqref=\"B1\"><cfRule type=\"expression\" "
                         "priority=\"1\"><formula>[1]A!A1&gt;5</formula></cfRule></conditionalFormatting>")}}));
  EXPECT_EQ(LinkTargets(wb), (std::vector<std::string>{"S3.xlsx", "S1.xlsx", "S2.xlsx"}));
}

TEST(ExternalLinkRenumber, ALinkWithNoTargetStaysPinned) {
  // Link 1 has no target and no formula; links 2 and 3 are numbered by first use above it.
  Workbook wb = LoadBytes(EditedFixture(
      "external_link_renumber/out_of_use_order_authored",
      {{kLink1Rels,
        [](std::string) {
          return "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"/>";
        }},
       {kSheet1, Replace("<f>[1]A!A1</f>", "")}}));
  ASSERT_EQ(wb.external_links().size(), 3U);
  // A link with no target carries its number as its target.
  EXPECT_EQ(wb.external_links_by_index(false)[0]->target, "1");
  EXPECT_EQ(LinkTargets(wb), (std::vector<std::string>{"1", "S3.xlsx", "S2.xlsx"}));
}

// Excel's saves of books whose links name a source it could not locate (a sheet qualifier naming no sheet of the
// workbook): the link's target relationship is the `xlPathMissing` kind with the bare qualifier as its target.
//   one_link     Sheet1!A1 `[1]Nope!A1`
//   two_links    Sheet1!A1 `[1]Nope!A1`, A2 `[2]Other!B3`
//   book_name    Sheet1!A1 `[1]!LocalName`; the link lists the name with no target
constexpr const char* kPathMissingStems[] = {"one_link", "two_links", "book_name"};
constexpr std::string_view kPathMissingType =
    "http://schemas.microsoft.com/office/2006/relationships/xlExternalLinkPath/xlPathMissing";

std::string PathMissingStem(const char* stem) {
  return std::string("external_link_path_missing/") + stem;
}

std::vector<std::uint8_t> PathMissingBytes(const char* stem, const char* extension) {
  return ReadFileBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/" + PathMissingStem(stem) + extension);
}

/// Every relationship of a rels part as `Type|Target|TargetMode`, sorted.
std::vector<std::string> Relationships(const std::string& rels) {
  pugi::xml_document doc;
  EXPECT_TRUE(doc.load_string(rels.c_str())) << rels;
  std::vector<std::string> out;
  for (const pugi::xml_node rel : doc.document_element().children("Relationship")) {
    out.push_back(std::string(rel.attribute("Type").value()) + "|" + rel.attribute("Target").value() + "|" +
                  rel.attribute("TargetMode").value());
  }
  std::sort(out.begin(), out.end());
  return out;
}

TEST(ExternalLinkPathMissing, LoadKeepsTheBareTarget) {
  for (const char* extension : {".xlsx", ".xlsb"}) {
    for (const char* stem : kPathMissingStems) {
      SCOPED_TRACE(std::string(stem) + extension);
      const Workbook wb = LoadFixture(PathMissingStem(stem), extension);
      const std::vector<std::string> expected = std::string_view(stem) == "two_links"
                                                    ? std::vector<std::string>{"Nope", "Other"}
                                                    : std::vector<std::string>{"Nope"};
      EXPECT_EQ(LinkTargets(wb), expected);
      for (const ExternalLinkRecord& rec : wb.external_links()) {
        EXPECT_TRUE(rec.target_path_missing);
        EXPECT_TRUE(rec.target_external);
        EXPECT_TRUE(rec.absolute_target.empty());
        ASSERT_EQ(rec.book.sheet_names.size(), 1U);
        EXPECT_EQ(rec.book.sheet_names[0], rec.target);
        EXPECT_TRUE(rec.book.sheet_refresh_failed(0));
      }
      if (std::string_view(stem) == "book_name") {
        EXPECT_NE(wb.external_links()[0].book.find_name("LocalName"), nullptr);
      }
    }
  }
}

TEST(ExternalLinkPathMissing, SavesWriteTheRelationshipAsExcelDoes) {
  for (const char* source : {".xlsx", ".xlsb"}) {
    for (const char* stem : kPathMissingStems) {
      Workbook wb = LoadFixture(PathMissingStem(stem), source);
      for (const char* extension : {".xlsx", ".xlsb"}) {
        SCOPED_TRACE(std::string(stem) + source + " -> " + extension);
        auto saved = std::string_view(extension) == ".xlsb" ? io::xlsb::write_xlsb(wb) : io::write_ooxml(wb);
        ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
        const std::vector<std::uint8_t> excel = PathMissingBytes(stem, extension);
        for (std::size_t number = 1; number <= wb.external_links().size(); ++number) {
          const std::vector<std::string> ours =
              Relationships(ZipPart(saved.value(), LinkRelsPart(number, extension).c_str()));
          EXPECT_EQ(ours, Relationships(ZipPart(excel, LinkRelsPart(number, extension).c_str())));
          ASSERT_EQ(ours.size(), 1U);
          EXPECT_EQ(ours[0].rfind(kPathMissingType, 0), 0U) << ours[0];
        }
        const Workbook reloaded =
            std::string_view(extension) == ".xlsb" ? LoadXlsbBytes(saved.value()) : LoadBytes(saved.value());
        EXPECT_EQ(LinkTargets(reloaded), LinkTargets(wb));
        EXPECT_EQ(CellFormulas(reloaded), CellFormulas(wb));
        for (const ExternalLinkRecord& rec : reloaded.external_links()) {
          EXPECT_TRUE(rec.target_path_missing);
        }
      }
    }
  }
}

TEST(ExternalLinkPathMissing, BothExcelSavesLoadTheSameFormulas) {
  for (const char* stem : kPathMissingStems) {
    SCOPED_TRACE(stem);
    EXPECT_EQ(CellFormulas(LoadFixture(PathMissingStem(stem), ".xlsx")),
              CellFormulas(LoadFixture(PathMissingStem(stem), ".xlsb")));
  }
}

// Mac Excel 365 opening an authored book whose missing-path link target is spelled `<stem>` below, then saving it
// as .xlsx and .xlsb: the target is percent-decoded (a malformed escape kept as written) and re-encoded with only
// a space and `%` escaped.
//   target_escaped_percent  a%25b     kept
//   target_raw_percent      a%b       a%25b
//   target_escaped_space    a%20b     kept
//   target_space            My Sheet  My%20Sheet
constexpr const char* kPathMissingTargetStems[] = {"target_escaped_percent", "target_raw_percent",
                                                   "target_escaped_space", "target_space"};

TEST(ExternalLinkPathMissing, SavesEncodeTheTargetAsExcelDoes) {
  for (const char* stem : kPathMissingTargetStems) {
    const std::string saved_stem = std::string(stem) + "_saved";
    for (const char* source : {"", "_saved"}) {
      Workbook wb = LoadFixture(PathMissingStem(stem) + source, ".xlsx");
      for (const char* extension : {".xlsx", ".xlsb"}) {
        SCOPED_TRACE(std::string(stem) + source + " -> " + extension);
        auto saved = std::string_view(extension) == ".xlsb" ? io::xlsb::write_xlsb(wb) : io::write_ooxml(wb);
        ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
        const std::vector<std::uint8_t> excel = PathMissingBytes(saved_stem.c_str(), extension);
        EXPECT_EQ(Relationships(ZipPart(saved.value(), LinkRelsPart(1, extension).c_str())),
                  Relationships(ZipPart(excel, LinkRelsPart(1, extension).c_str())));
      }
    }
  }
}

}  // namespace
}  // namespace formulon
