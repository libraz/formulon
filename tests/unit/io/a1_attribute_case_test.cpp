//
// Stored A1 attributes spelled in lower case, mixed case or with `$` anchors
// load as the upper-case spelling does, and a save writes upper case.

#include <cstdint>
#include <string>
#include <vector>

#include "auto_filter.h"
#include "cf/cf_types.h"
#include "gtest/gtest.h"
#include "io/auto_filter_xml.h"
#include "io/cell_parser.h"
#include "io/cf_reader.h"
#include "io/sheet_overlay_reader.h"
#include "io/sheet_view_xml.h"
#include "io/sqref_text.h"
#include "pugixml.hpp"
#include "sheet.h"

namespace formulon {
namespace io {
namespace {

constexpr const char* kSpellings[] = {"b2:c3", "B2:c3", "$B$2:$C$3", "$b2:C$3"};

pugi::xml_node ParseWorksheet(pugi::xml_document& doc, const std::string& body) {
  const std::string xml = "<worksheet>" + body + "</worksheet>";
  EXPECT_TRUE(doc.load_string(xml.c_str()));
  return doc.child("worksheet");
}

TEST(A1AttributeCase, CellRef) {
  for (const char* text : {"b2", "B2", "$B$2", "$b2"}) {
    auto rc = parse_a1(text);
    ASSERT_TRUE(static_cast<bool>(rc)) << text;
    EXPECT_EQ(rc.value().first, 1U) << text;
    EXPECT_EQ(rc.value().second, 1U) << text;
  }
}

TEST(A1AttributeCase, MergeCell) {
  for (const char* ref : kSpellings) {
    pugi::xml_document doc;
    auto ws = ParseWorksheet(doc, std::string("<mergeCells><mergeCell ref=\"") + ref + "\"/></mergeCells>");
    auto out = read_merges(ws);
    ASSERT_TRUE(static_cast<bool>(out)) << ref;
    ASSERT_EQ(out.value().size(), 1U) << ref;
    EXPECT_EQ(out.value()[0], (MergeRange{1U, 1U, 2U, 2U})) << ref;
    EXPECT_EQ(format_sqref_text(out.value()), "B2:C3");
  }
}

TEST(A1AttributeCase, ConditionalFormattingSqref) {
  for (const char* ref : kSpellings) {
    pugi::xml_document doc;
    auto ws = ParseWorksheet(doc, std::string("<conditionalFormatting sqref=\"") + ref +
                                      "\"><cfRule type=\"expression\" priority=\"1\"><formula>TRUE</formula>"
                                      "</cfRule></conditionalFormatting>");
    auto cfs = read_conditional_formats(ws);
    ASSERT_TRUE(static_cast<bool>(cfs)) << ref;
    ASSERT_EQ(cfs.value().size(), 1U) << ref;
    ASSERT_EQ(cfs.value()[0].sqref.size(), 1U) << ref;
    const cf::CFCellRange& r = cfs.value()[0].sqref[0];
    EXPECT_EQ(r.first.row, 1U) << ref;
    EXPECT_EQ(r.first.col, 1U) << ref;
    EXPECT_EQ(r.last.row, 2U) << ref;
    EXPECT_EQ(r.last.col, 2U) << ref;
  }
}

TEST(A1AttributeCase, DataValidationSqref) {
  for (const char* ref : kSpellings) {
    pugi::xml_document doc;
    auto ws = ParseWorksheet(doc, std::string("<dataValidations count=\"1\"><dataValidation type=\"whole\" sqref=\"") +
                                      ref + "\"><formula1>1</formula1></dataValidation></dataValidations>");
    auto out = read_data_validations(ws);
    ASSERT_TRUE(static_cast<bool>(out)) << ref;
    ASSERT_EQ(out.value().size(), 1U) << ref;
    ASSERT_EQ(out.value()[0].ranges.size(), 1U) << ref;
    EXPECT_EQ(out.value()[0].ranges[0], (MergeRange{1U, 1U, 2U, 2U})) << ref;
  }
}

TEST(A1AttributeCase, Hyperlink) {
  for (const char* ref : kSpellings) {
    pugi::xml_document doc;
    auto ws =
        ParseWorksheet(doc, std::string("<hyperlinks><hyperlink ref=\"") + ref + "\" location=\"S!A1\"/></hyperlinks>");
    auto out = read_hyperlinks(ws);
    ASSERT_TRUE(static_cast<bool>(out)) << ref;
    ASSERT_EQ(out.value().size(), 1U) << ref;
    EXPECT_EQ(out.value()[0].row, 1U) << ref;
    EXPECT_EQ(out.value()[0].col, 1U) << ref;
    EXPECT_EQ(out.value()[0].last_row, 2U) << ref;
    EXPECT_EQ(out.value()[0].last_col, 2U) << ref;
  }
}

TEST(A1AttributeCase, AutoFilterRef) {
  for (const char* ref : kSpellings) {
    const AutoFilter filter = auto_filter_from_xml(std::string("<autoFilter ref=\"") + ref + "\"/>");
    EXPECT_EQ(filter.range, (MergeRange{1U, 1U, 2U, 2U})) << ref;
    EXPECT_NE(serialize_auto_filter(filter).find("ref=\"B2:C3\""), std::string::npos) << ref;
  }
}

TEST(A1AttributeCase, SheetViewPaneAndSelection) {
  pugi::xml_document doc;
  ASSERT_TRUE(
      doc.load_string("<sheetView topLeftCell=\"$b$2\" workbookViewId=\"0\">"
                      "<pane xSplit=\"1\" ySplit=\"1\" topLeftCell=\"c3\" activePane=\"bottomRight\" "
                      "state=\"frozen\"/>"
                      "<selection pane=\"bottomRight\" activeCell=\"d4\" sqref=\"d4:e5\"/></sheetView>"));
  SheetView view;
  read_sheet_view_element(doc.child("sheetView"), view);
  EXPECT_EQ(view.top_left_cell, "B2");
  const std::string xml = build_pane_and_selections_xml(view, false);
  EXPECT_NE(xml.find("topLeftCell=\"C3\""), std::string::npos) << xml;
  EXPECT_NE(xml.find("activeCell=\"D4\""), std::string::npos) << xml;
  EXPECT_NE(xml.find("sqref=\"D4:E5\""), std::string::npos) << xml;
}

}  // namespace
}  // namespace io
}  // namespace formulon
