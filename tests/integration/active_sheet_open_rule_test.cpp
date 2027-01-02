// The active sheet a load settles on, measured against Mac Excel 16.115:
// `activeTab` (the first sheet without `<bookViews>`) decides and
// `tabSelected` is never consulted; a hidden active sheet is unhidden, a very
// hidden one passes activation to the first visible sheet, and the active
// sheet ends up as the selected tab.

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "miniz.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "sheet_view.h"
#include "workbook.h"

namespace formulon {
namespace {

struct PartFile {
  std::string path;
  std::string body;
};

std::vector<std::uint8_t> BuildZip(const std::vector<PartFile>& parts) {
  mz_zip_archive writer{};
  EXPECT_NE(mz_zip_writer_init_heap(&writer, 0, 4096), MZ_FALSE);
  for (const auto& p : parts) {
    EXPECT_NE(mz_zip_writer_add_mem(&writer, p.path.c_str(), p.body.data(), p.body.size(),
                                    static_cast<mz_uint>(MZ_DEFAULT_COMPRESSION)),
              MZ_FALSE);
  }
  void* archive_ptr = nullptr;
  std::size_t archive_size = 0;
  EXPECT_NE(mz_zip_writer_finalize_heap_archive(&writer, &archive_ptr, &archive_size), MZ_FALSE);
  EXPECT_NE(mz_zip_writer_end(&writer), MZ_FALSE);
  std::vector<std::uint8_t> out(static_cast<const std::uint8_t*>(archive_ptr),
                                static_cast<const std::uint8_t*>(archive_ptr) + archive_size);
  mz_free(archive_ptr);
  return out;
}

constexpr std::string_view kXmlDecl = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";

/// One sheet of the package: its `state` attribute (empty for visible) and
/// whether its view is `tabSelected`, in the first and in a second window.
struct SheetSpec {
  std::string_view state;
  bool tab_selected;
  bool selected_in_second = false;
};

/// A package of `sheets.size()` sheets, every one carrying `<sheetViews>`;
/// `book_views` lands before `<sheets>` and is left out when empty.
std::vector<std::uint8_t> BuildPackage(const std::vector<SheetSpec>& sheets, std::string_view book_views) {
  std::string overrides;
  std::string sheet_list;
  std::string rels;
  std::vector<PartFile> parts;
  for (std::size_t i = 0; i < sheets.size(); ++i) {
    const std::string n = std::to_string(i + 1U);
    overrides += "<Override PartName=\"/xl/worksheets/sheet" + n +
                 ".xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>";
    sheet_list += "<sheet name=\"Sheet" + n + "\" sheetId=\"" + n + "\"" +
                  (sheets[i].state.empty() ? std::string() : " state=\"" + std::string(sheets[i].state) + "\"") +
                  " r:id=\"rId" + n + "\"/>";
    rels += "<Relationship Id=\"rId" + n +
            "\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" "
            "Target=\"worksheets/sheet" +
            n + ".xml\"/>";
    parts.push_back({"xl/worksheets/sheet" + n + ".xml",
                     std::string(kXmlDecl) +
                         "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
                         "<sheetViews><sheetView" +
                         (sheets[i].tab_selected ? " tabSelected=\"1\"" : "") + " workbookViewId=\"0\"/>" +
                         (sheets[i].selected_in_second ? "<sheetView tabSelected=\"1\" workbookViewId=\"1\"/>" : "") +
                         "</sheetViews><sheetData/></worksheet>"});
  }
  parts.push_back({"[Content_Types].xml",
                   std::string(kXmlDecl) +
                       "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
                       "<Default Extension=\"rels\" "
                       "ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                       "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                       "<Override PartName=\"/xl/workbook.xml\" "
                       "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                       overrides + "</Types>"});
  parts.push_back({"_rels/.rels", std::string(kXmlDecl) +
                                      "<Relationships "
                                      "xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                                      "<Relationship Id=\"rId1\" "
                                      "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
                                      "officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>"});
  parts.push_back(
      {"xl/workbook.xml", std::string(kXmlDecl) +
                              "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
                              "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                              std::string(book_views) + "<sheets>" + sheet_list + "</sheets></workbook>"});
  parts.push_back({"xl/_rels/workbook.xml.rels",
                   std::string(kXmlDecl) +
                       "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" + rels +
                       "</Relationships>"});
  return BuildZip(parts);
}

Workbook Load(const std::vector<std::uint8_t>& bytes) {
  auto load_or = io::read_ooxml(io::ByteSpan{bytes.data(), bytes.size()});
  EXPECT_TRUE(static_cast<bool>(load_or)) << (load_or ? "" : load_or.error().message());
  return load_or ? std::move(load_or.value().workbook) : Workbook::create_empty();
}

/// Reloads `wb` through an xlsx save.
Workbook ThroughXlsx(const Workbook& wb) {
  auto saved = wb.save();
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message());
  return saved ? Load(saved.value()) : Workbook::create_empty();
}

/// Reloads `wb` through an xlsb save.
Workbook ThroughXlsb(const Workbook& wb) {
  auto saved = io::xlsb::write_xlsb_with_result(wb);
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message());
  if (!saved) {
    return Workbook::create_empty();
  }
  const std::vector<std::uint8_t>& bytes = saved.value().bytes;
  auto load_or = io::xlsb::read_xlsb(io::ByteSpan{bytes.data(), bytes.size()});
  EXPECT_TRUE(static_cast<bool>(load_or)) << (load_or ? "" : load_or.error().message());
  return load_or ? std::move(load_or.value().workbook) : Workbook::create_empty();
}

SheetVisibility Visibility(const Workbook& wb, std::size_t sheet) {
  return wb.sheet(sheet).view().visibility();
}

/// Indices of the sheets whose view is `tabSelected`.
std::vector<std::size_t> Selected(const Workbook& wb) {
  std::vector<std::size_t> out;
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    if (wb.sheet(i).view().tab_selected) {
      out.push_back(i);
    }
  }
  return out;
}

/// The active and the first tab each window of `wb` stores.
std::vector<std::pair<unsigned, unsigned>> StoredTabs(const Workbook& wb) {
  pugi::xml_document doc;
  EXPECT_TRUE(doc.load_string(wb.book_views_xml().c_str())) << wb.book_views_xml();
  std::vector<std::pair<unsigned, unsigned>> out;
  for (const pugi::xml_node view : doc.child("bookViews").children("workbookView")) {
    out.emplace_back(view.attribute("activeTab").as_uint(), view.attribute("firstSheet").as_uint());
  }
  return out;
}

constexpr std::string_view kActiveTab2 = "<bookViews><workbookView activeTab=\"2\"/></bookViews>";

TEST(ActiveSheetOpenRule, WithoutBookViewsTheFirstSheetIsActiveWhateverIsSelected) {
  const Workbook wb = Load(BuildPackage({{"", false}, {"", false}, {"", true}}, {}));
  EXPECT_EQ(wb.active_sheet(), 0U);
  EXPECT_EQ(Selected(wb), (std::vector<std::size_t>{0U}));
}

TEST(ActiveSheetOpenRule, AHiddenFirstSheetWithoutBookViewsIsUnhiddenAndActive) {
  const Workbook wb = Load(BuildPackage({{"hidden", false}, {"", false}, {"", true}}, {}));
  EXPECT_EQ(wb.active_sheet(), 0U);
  EXPECT_EQ(Visibility(wb, 0), SheetVisibility::kVisible);
  EXPECT_EQ(Selected(wb), (std::vector<std::size_t>{0U}));
}

TEST(ActiveSheetOpenRule, OnlyTheActiveHiddenSheetIsUnhidden) {
  const Workbook wb = Load(BuildPackage({{"hidden", false}, {"hidden", false}, {"", false}}, {}));
  EXPECT_EQ(wb.active_sheet(), 0U);
  EXPECT_EQ(Visibility(wb, 0), SheetVisibility::kVisible);
  EXPECT_EQ(Visibility(wb, 1), SheetVisibility::kHidden);
}

TEST(ActiveSheetOpenRule, AVeryHiddenFirstSheetPassesActivationToTheFirstVisibleOne) {
  const Workbook wb = Load(BuildPackage({{"veryHidden", false}, {"", false}, {"", true}}, {}));
  EXPECT_EQ(wb.active_sheet(), 1U);
  EXPECT_EQ(Visibility(wb, 0), SheetVisibility::kVeryHidden);
  EXPECT_EQ(Selected(wb), (std::vector<std::size_t>{1U}));
}

TEST(ActiveSheetOpenRule, AHiddenActiveTabIsUnhidden) {
  const Workbook wb = Load(BuildPackage({{"", false}, {"", false}, {"hidden", true}}, kActiveTab2));
  EXPECT_EQ(wb.active_sheet(), 2U);
  EXPECT_EQ(Visibility(wb, 2), SheetVisibility::kVisible);
  EXPECT_EQ(Selected(wb), (std::vector<std::size_t>{2U}));
}

TEST(ActiveSheetOpenRule, AVeryHiddenActiveTabFallsToTheFirstVisibleSheetNotTheNearest) {
  const Workbook wb = Load(BuildPackage({{"", false}, {"", false}, {"veryHidden", true}}, kActiveTab2));
  EXPECT_EQ(wb.active_sheet(), 0U);
  EXPECT_EQ(Visibility(wb, 2), SheetVisibility::kVeryHidden);
  EXPECT_EQ(Selected(wb), (std::vector<std::size_t>{0U}));
}

TEST(ActiveSheetOpenRule, ASelectedActiveSheetKeepsItsTabGroup) {
  const Workbook wb = Load(BuildPackage({{"", false}, {"", true}, {"", true}}, kActiveTab2));
  EXPECT_EQ(wb.active_sheet(), 2U);
  EXPECT_EQ(Selected(wb), (std::vector<std::size_t>{1U, 2U}));
}

TEST(ActiveSheetOpenRule, TheSettledSheetSurvivesAnXlsxSave) {
  const Workbook wb = ThroughXlsx(Load(BuildPackage({{"veryHidden", false}, {"", false}, {"", true}}, {})));
  EXPECT_EQ(wb.active_sheet(), 1U);
  EXPECT_EQ(Selected(wb), (std::vector<std::size_t>{1U}));
}

// Excel opens the book on its first sheet and saves no tab past the last; the load keeps what the file stores.
TEST(ActiveSheetOpenRule, ATabPastTheLastSheetIsSavedAsTheSheetTheBookOpensOn) {
  struct Case {
    std::string_view book_views;
    std::uint32_t active;
    std::vector<std::pair<unsigned, unsigned>> loaded;
    std::vector<std::pair<unsigned, unsigned>> saved;
  };
  const std::vector<Case> cases = {
      {"<bookViews><workbookView activeTab=\"5\"/></bookViews>", 0U, {{5U, 0U}}, {{0U, 0U}}},
      {"<bookViews><workbookView activeTab=\"3\"/></bookViews>", 0U, {{3U, 0U}}, {{0U, 0U}}},
      {"<bookViews><workbookView firstSheet=\"5\" activeTab=\"1\"/></bookViews>", 1U, {{1U, 5U}}, {{1U, 0U}}},
      {"<bookViews><workbookView activeTab=\"1\"/><workbookView activeTab=\"5\"/></bookViews>",
       1U,
       {{1U, 0U}, {5U, 0U}},
       {{1U, 0U}, {0U, 0U}}},
  };
  for (const Case& c : cases) {
    SCOPED_TRACE(c.book_views);
    const Workbook wb = Load(BuildPackage({{"", false}, {"", false}, {"", false}}, c.book_views));
    EXPECT_EQ(wb.active_sheet(), c.active);
    EXPECT_EQ(StoredTabs(wb), c.loaded);
    for (const Workbook& saved : {ThroughXlsx(wb), ThroughXlsb(wb)}) {
      EXPECT_EQ(StoredTabs(saved), c.saved);
      EXPECT_EQ(saved.active_sheet(), c.active);
      EXPECT_EQ(Selected(saved), (std::vector<std::size_t>{c.active}));
    }
  }
}

/// Indices of the sheets selected in a window after the first.
std::vector<std::size_t> SelectedFurther(const Workbook& wb) {
  std::vector<std::size_t> out;
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    if (wb.sheet(i).view().extra_views_xml.find("tabSelected=\"1\"") != std::string::npos) {
      out.push_back(i);
    }
  }
  return out;
}

// Excel opens each window with the sheet its active tab names selected besides the marked ones, so a mark left on
// another sheet would group the two and an edit would go into both.
TEST(ActiveSheetOpenRule, AWindowMovedToTheFirstSheetKeepsNoOtherSheetSelected) {
  const Workbook moved =
      Load(BuildPackage({{"", false}, {"", true, true}, {"", false}},
                        "<bookViews><workbookView activeTab=\"1\"/><workbookView activeTab=\"5\"/></bookViews>"));
  for (const Workbook& saved : {ThroughXlsx(moved), ThroughXlsb(moved)}) {
    EXPECT_EQ(StoredTabs(saved), (std::vector<std::pair<unsigned, unsigned>>{{1U, 0U}, {0U, 0U}}));
    EXPECT_EQ(Selected(saved), (std::vector<std::size_t>{1U}));
    EXPECT_EQ(SelectedFurther(saved), (std::vector<std::size_t>{}));
    EXPECT_NE(saved.sheet(1).view().extra_views_xml.find("workbookViewId=\"1\""), std::string::npos);
  }
  // A group stored for a window whose tab the book has is the user's: the group Excel saves for two sheets of the
  // second window, and a mark on a sheet its active tab does not name.
  struct Kept {
    std::vector<SheetSpec> sheets;
    std::string_view second_window;
    unsigned second_tab;
    std::vector<std::size_t> marked;
  };
  const std::vector<Kept> groups = {
      {{{"", false, true}, {"", true, true}, {"", false}}, "<workbookView/>", 0U, {0U, 1U}},
      {{{"", false}, {"", true, true}, {"", false}}, "<workbookView activeTab=\"2\"/>", 2U, {1U}},
  };
  for (const Kept& group : groups) {
    SCOPED_TRACE(group.second_window);
    const Workbook kept = Load(BuildPackage(group.sheets, "<bookViews><workbookView activeTab=\"1\"/>" +
                                                              std::string(group.second_window) + "</bookViews>"));
    for (const Workbook& saved : {ThroughXlsx(kept), ThroughXlsb(kept)}) {
      EXPECT_EQ(StoredTabs(saved), (std::vector<std::pair<unsigned, unsigned>>{{1U, 0U}, {group.second_tab, 0U}}));
      EXPECT_EQ(SelectedFurther(saved), group.marked);
    }
  }
}

// The index would otherwise name a sheet once the list holds enough of them, or stay past the end of a shorter one.
TEST(ActiveSheetOpenRule, AListEditKeepsTheSheetATabPastTheLastOneStandsFor) {
  struct Case {
    const char* what;
    void (*edit)(Workbook& wb);
    std::uint32_t active;
  };
  const Case cases[] = {
      {"append", [](Workbook& wb) { EXPECT_TRUE(static_cast<bool>(wb.add_sheet_entered("New"))); }, 0U},
      {"insert", [](Workbook& wb) { EXPECT_TRUE(static_cast<bool>(wb.add_sheet_entered("New", 0U))); }, 1U},
      {"copy to the end", [](Workbook& wb) { EXPECT_TRUE(static_cast<bool>(wb.copy_sheet(1U, 3U, "Copy"))); }, 0U},
      {"copy to the front", [](Workbook& wb) { EXPECT_TRUE(static_cast<bool>(wb.copy_sheet(1U, 0U, "Copy"))); }, 1U},
      {"move", [](Workbook& wb) { EXPECT_TRUE(static_cast<bool>(wb.move_sheet(0U, 2U))); }, 2U},
      {"remove", [](Workbook& wb) { EXPECT_TRUE(static_cast<bool>(wb.remove_sheet(2U))); }, 0U},
  };
  for (const Case& c : cases) {
    SCOPED_TRACE(c.what);
    Workbook wb = Load(BuildPackage({{"", false}, {"", false}, {"", false}},
                                    "<bookViews><workbookView firstSheet=\"3\" activeTab=\"3\"/></bookViews>"));
    c.edit(wb);
    EXPECT_EQ(StoredTabs(wb), (std::vector<std::pair<unsigned, unsigned>>{{c.active, c.active}}));
    for (const Workbook& saved : {ThroughXlsx(wb), ThroughXlsb(wb)}) {
      EXPECT_EQ(saved.active_sheet(), c.active);
      EXPECT_EQ(Selected(saved), (std::vector<std::size_t>{c.active}));
    }
  }
}

TEST(ActiveSheetOpenRule, AnXlsbLoadAppliesTheSameRule) {
  Workbook hidden = Workbook::create();
  hidden.add_sheet("Two");
  hidden.add_sheet("Three");
  hidden.set_active_sheet(2);
  hidden.sheet(2).mutable_view().set_visibility(SheetVisibility::kHidden);
  const Workbook unhidden = ThroughXlsb(hidden);
  EXPECT_EQ(unhidden.active_sheet(), 2U);
  EXPECT_EQ(Visibility(unhidden, 2), SheetVisibility::kVisible);

  Workbook very = Workbook::create();
  very.add_sheet("Two");
  very.add_sheet("Three");
  very.set_active_sheet(2);
  very.sheet(2).mutable_view().set_visibility(SheetVisibility::kVeryHidden);
  const Workbook moved = ThroughXlsb(very);
  EXPECT_EQ(moved.active_sheet(), 0U);
  EXPECT_EQ(Selected(moved), (std::vector<std::size_t>{0U}));
}

}  // namespace
}  // namespace formulon
