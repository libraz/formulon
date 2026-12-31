//
// Reader tests for `<dataValidations>`.

#include <cstdint>
#include <string>
#include <vector>

#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/sheet_overlay_reader.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "support/ooxml_package_fixture.h"
#include "support/roundtrip_symmetry.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace {

pugi::xml_node ParseWorksheet(pugi::xml_document& doc, const std::string& body) {
  const std::string xml = "<worksheet>" + body + "</worksheet>";
  EXPECT_TRUE(doc.load_string(xml.c_str()));
  return doc.child("worksheet");
}

TEST(DataValidationRoundTrip, EmptyYieldsEmptyVector) {
  pugi::xml_document doc;
  auto ws = ParseWorksheet(doc, "<sheetData/>");
  auto out = read_data_validations(ws);
  ASSERT_TRUE(static_cast<bool>(out));
  EXPECT_TRUE(out.value().empty());
}

TEST(DataValidationRoundTrip, ListValidation) {
  pugi::xml_document doc;
  auto ws = ParseWorksheet(doc,
                           "<dataValidations count=\"1\">"
                           "<dataValidation type=\"list\" allowBlank=\"1\" showErrorMessage=\"1\""
                           " errorTitle=\"err\" error=\"pick from list\""
                           " sqref=\"A1:A10\">"
                           "<formula1>\"yes,no,maybe\"</formula1>"
                           "</dataValidation>"
                           "</dataValidations>");
  auto out = read_data_validations(ws);
  ASSERT_TRUE(static_cast<bool>(out));
  ASSERT_EQ(out.value().size(), 1U);
  const DataValidation& v = out.value()[0];
  EXPECT_EQ(v.type, 3U);  // list
  EXPECT_TRUE(v.allow_blank);
  EXPECT_TRUE(v.show_error_message);
  EXPECT_EQ(v.error_title, "err");
  EXPECT_EQ(v.error_message, "pick from list");
  EXPECT_EQ(v.formula1, "\"yes,no,maybe\"");
  ASSERT_EQ(v.ranges.size(), 1U);
  EXPECT_EQ(v.ranges[0].first_row, 0U);
  EXPECT_EQ(v.ranges[0].last_row, 9U);
}

TEST(DataValidationRoundTrip, BetweenWholeNumberOperator) {
  pugi::xml_document doc;
  auto ws = ParseWorksheet(doc,
                           "<dataValidations>"
                           "<dataValidation type=\"whole\" operator=\"between\" sqref=\"B1\">"
                           "<formula1>1</formula1><formula2>100</formula2>"
                           "</dataValidation>"
                           "</dataValidations>");
  auto out = read_data_validations(ws);
  ASSERT_TRUE(static_cast<bool>(out));
  ASSERT_EQ(out.value().size(), 1U);
  EXPECT_EQ(out.value()[0].type, 1U);  // whole
  EXPECT_EQ(out.value()[0].op, 0U);    // between
  EXPECT_EQ(out.value()[0].formula1, "1");
  EXPECT_EQ(out.value()[0].formula2, "100");
}

// Mac Excel 365 keeps the leading space of a formula only under xml:space="preserve", and writes the attribute.
TEST(DataValidationRoundTrip, LeadingSpaceOfAFormulaNeedsXmlSpace) {
  pugi::xml_document doc;
  auto ws =
      ParseWorksheet(doc,
                     "<dataValidations>"
                     "<dataValidation type=\"whole\" operator=\"between\" sqref=\"B1\">"
                     "<formula1> SUM(A1,1)</formula1><formula2>9</formula2></dataValidation>"
                     "<dataValidation type=\"whole\" operator=\"between\" sqref=\"B2\">"
                     "<formula1 xml:space=\"preserve\"> SUM(A1,1)</formula1><formula2>9</formula2></dataValidation>"
                     "</dataValidations>");
  auto out = read_data_validations(ws);
  ASSERT_TRUE(static_cast<bool>(out));
  ASSERT_EQ(out.value().size(), 2U);
  EXPECT_EQ(out.value()[0].formula1, "SUM(A1,1)");
  EXPECT_EQ(out.value()[1].formula1, " SUM(A1,1)");

  Workbook wb = Workbook::create();
  DataValidation v;
  v.type = 1U;  // whole
  v.ranges.push_back(MergeRange{0U, 0U, 0U, 0U});
  v.formula1 = " SUM(B1,1)";
  v.formula2 = "9";
  wb.sheet(0).mutable_validations().push_back(v);
  auto bytes = write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(bytes));
  auto back = read_ooxml(ByteSpan{bytes.value().data(), bytes.value().size()});
  ASSERT_TRUE(static_cast<bool>(back));
  ASSERT_EQ(back.value().workbook.sheet(0).validations().size(), 1U);
  EXPECT_EQ(back.value().workbook.sheet(0).validations()[0].formula1, " SUM(B1,1)");
}

// `_x0001_` is the OOXML notation for a control character XML 1.0 cannot
// carry literally (ooxml/sheet_xml_builder.cpp's AppendXmlEscaped emits
// it for such a byte inside formula1/formula2 text); the reader must
// decode it back, matching every other element-text slot.
TEST(DataValidationRoundTrip, FormulaDecodesTheOoxmlControlCharacterEscape) {
  pugi::xml_document doc;
  auto ws = ParseWorksheet(doc,
                           "<dataValidations>"
                           "<dataValidation type=\"list\" sqref=\"A1\">"
                           "<formula1>\"a_x0001_b\"</formula1><formula2>c_x0002_d</formula2>"
                           "</dataValidation>"
                           "</dataValidations>");
  auto out = read_data_validations(ws);
  ASSERT_TRUE(static_cast<bool>(out));
  ASSERT_EQ(out.value().size(), 1U);
  EXPECT_EQ(out.value()[0].formula1, std::string("\"a\x01"
                                                 "b\"",
                                                 5));
  EXPECT_EQ(out.value()[0].formula2, std::string("c\x02"
                                                 "d",
                                                 3));
}

TEST(DataValidationRoundTrip, MultipleRanges) {
  pugi::xml_document doc;
  auto ws = ParseWorksheet(doc,
                           "<dataValidations>"
                           "<dataValidation type=\"custom\" sqref=\"A1:A5 C1:C5 E1\">"
                           "<formula1>A1&gt;0</formula1>"
                           "</dataValidation>"
                           "</dataValidations>");
  auto out = read_data_validations(ws);
  ASSERT_TRUE(static_cast<bool>(out));
  ASSERT_EQ(out.value().size(), 1U);
  ASSERT_EQ(out.value()[0].ranges.size(), 3U);
  EXPECT_EQ(out.value()[0].formula1, "A1>0");
}

TEST(DataValidationRoundTrip, AllOperatorVariantsParse) {
  pugi::xml_document doc;
  auto ws = ParseWorksheet(
      doc,
      "<dataValidations>"
      "<dataValidation type=\"decimal\" operator=\"notBetween\" sqref=\"A1\"><formula1>1</formula1></dataValidation>"
      "<dataValidation type=\"decimal\" operator=\"equal\" sqref=\"A2\"><formula1>1</formula1></dataValidation>"
      "<dataValidation type=\"decimal\" operator=\"notEqual\" sqref=\"A3\"><formula1>1</formula1></dataValidation>"
      "<dataValidation type=\"decimal\" operator=\"greaterThan\" sqref=\"A4\"><formula1>1</formula1></dataValidation>"
      "<dataValidation type=\"decimal\" operator=\"lessThan\" sqref=\"A5\"><formula1>1</formula1></dataValidation>"
      "<dataValidation type=\"decimal\" operator=\"greaterThanOrEqual\" "
      "sqref=\"A6\"><formula1>1</formula1></dataValidation>"
      "<dataValidation type=\"decimal\" operator=\"lessThanOrEqual\" "
      "sqref=\"A7\"><formula1>1</formula1></dataValidation>"
      "</dataValidations>");
  auto out = read_data_validations(ws);
  ASSERT_TRUE(static_cast<bool>(out));
  ASSERT_EQ(out.value().size(), 7U);
  EXPECT_EQ(out.value()[0].op, 1U);
  EXPECT_EQ(out.value()[1].op, 2U);
  EXPECT_EQ(out.value()[2].op, 3U);
  EXPECT_EQ(out.value()[3].op, 4U);
  EXPECT_EQ(out.value()[4].op, 5U);
  EXPECT_EQ(out.value()[5].op, 6U);
  EXPECT_EQ(out.value()[6].op, 7U);
}

TEST(DataValidationRoundTrip, ShowDropDownDefaultsToShown) {
  pugi::xml_document doc;
  auto ws = ParseWorksheet(doc,
                           "<dataValidations>"
                           "<dataValidation type=\"list\" sqref=\"A1\"><formula1>1</formula1></dataValidation>"
                           "</dataValidations>");
  auto out = read_data_validations(ws);
  ASSERT_TRUE(static_cast<bool>(out));
  ASSERT_EQ(out.value().size(), 1U);
  EXPECT_TRUE(out.value()[0].show_dropdown);
}

TEST(DataValidationRoundTrip, ShowDropDownAttributeSuppressesArrow) {
  // ECMA-376: `showDropDown="1"` SUPPRESSES the in-cell dropdown arrow.
  pugi::xml_document doc;
  auto ws = ParseWorksheet(doc,
                           "<dataValidations>"
                           "<dataValidation type=\"list\" showDropDown=\"1\" sqref=\"A1\">"
                           "<formula1>1</formula1></dataValidation>"
                           "</dataValidations>");
  auto out = read_data_validations(ws);
  ASSERT_TRUE(static_cast<bool>(out));
  ASSERT_EQ(out.value().size(), 1U);
  EXPECT_FALSE(out.value()[0].show_dropdown);
}

// Same invalid-reference policy the sibling overlay readers apply: drop
// the entry, keep the sheet.
TEST(DataValidationRoundTrip, MalformedSqrefSkipsOnlyThatEntry) {
  pugi::xml_document doc;
  auto ws = ParseWorksheet(doc,
                           "<dataValidations>"
                           "<dataValidation type=\"list\" sqref=\"\"><formula1>1</formula1></dataValidation>"
                           "<dataValidation type=\"list\" sqref=\"!!\"><formula1>2</formula1></dataValidation>"
                           "<dataValidation type=\"list\" sqref=\"A1\"><formula1>3</formula1></dataValidation>"
                           "</dataValidations>");
  auto out = read_data_validations(ws);
  ASSERT_TRUE(static_cast<bool>(out));
  ASSERT_EQ(out.value().size(), 1U);
  EXPECT_EQ(out.value()[0].formula1, "3");
}

constexpr MergeRange kColumnB{0U, 1U, Sheet::kMaxRows - 1U, 1U};
constexpr MergeRange kColumnsCD{0U, 2U, Sheet::kMaxRows - 1U, 3U};
constexpr MergeRange kRows2To3{1U, 0U, 2U, Sheet::kMaxCols - 1U};

TEST(DataValidationRoundTrip, WholeColumnAndRowSqrefsRead) {
  pugi::xml_document doc;
  auto ws = ParseWorksheet(doc,
                           "<dataValidations>"
                           "<dataValidation type=\"whole\" sqref=\"B:B\"><formula1>1</formula1></dataValidation>"
                           "<dataValidation type=\"whole\" sqref=\"$D:$c\"><formula1>2</formula1></dataValidation>"
                           "<dataValidation type=\"whole\" sqref=\"$2:$3 b:b\"><formula1>3</formula1></dataValidation>"
                           "<dataValidation type=\"whole\" sqref=\"XFE:XFE\"><formula1>4</formula1></dataValidation>"
                           "<dataValidation type=\"whole\" sqref=\"0:2\"><formula1>5</formula1></dataValidation>"
                           "</dataValidations>");
  ReadDiagnostics diagnostics;
  auto out = read_data_validations(ws, &diagnostics);
  ASSERT_TRUE(static_cast<bool>(out));
  ASSERT_EQ(out.value().size(), 3U);
  EXPECT_EQ(out.value()[0].ranges, std::vector<MergeRange>({kColumnB}));
  EXPECT_EQ(out.value()[1].ranges, std::vector<MergeRange>({kColumnsCD}));
  EXPECT_EQ(out.value()[2].ranges, std::vector<MergeRange>({kRows2To3, kColumnB}));
  EXPECT_EQ(diagnostics.skipped_feature_count, 2U);
}

TEST(DataValidationRoundTrip, WholeColumnX14SqrefReads) {
  pugi::xml_document doc;
  auto ws = ParseWorksheet(doc,
                           "<extLst><ext uri=\"{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}\">"
                           "<x14:dataValidations count=\"1\"><x14:dataValidation type=\"list\">"
                           "<x14:formula1><xm:f>Sheet2!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>B:B</xm:sqref>"
                           "</x14:dataValidation></x14:dataValidations></ext></extLst>");
  auto out = read_data_validations(ws);
  ASSERT_TRUE(static_cast<bool>(out));
  ASSERT_EQ(out.value().size(), 1U);
  EXPECT_EQ(out.value()[0].ranges, std::vector<MergeRange>({kColumnB}));
  EXPECT_TRUE(data_validation_sqref_readable("$B:$B 2:3"));
}

// A whole-column and a whole-row validation survive a load and both writers;
// the xlsx text spells each by its corners, as Excel saves it.
TEST(DataValidationRoundTrip, WholeAxisValidationsSurviveBothWriters) {
  const std::string sheet =
      "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData/>"
      "<dataValidations count=\"2\">"
      "<dataValidation type=\"whole\" operator=\"greaterThan\" allowBlank=\"1\" sqref=\"B:B\">"
      "<formula1>0</formula1></dataValidation>"
      "<dataValidation type=\"whole\" operator=\"greaterThan\" allowBlank=\"1\" sqref=\"2:3\">"
      "<formula1>5</formula1></dataValidation>"
      "</dataValidations></worksheet>";
  const std::vector<std::uint8_t> pkg =
      test::BuildOoxmlPackage(test::OoxmlContentTypes(test::kXlsxWorkbookContentType), sheet);
  auto loaded = read_ooxml(ByteSpan{pkg.data(), pkg.size()});
  ASSERT_TRUE(static_cast<bool>(loaded));
  const Workbook& wb = loaded.value().workbook;
  ASSERT_EQ(wb.sheet(0).validations().size(), 2U);
  EXPECT_EQ(wb.sheet(0).validations()[0].ranges, std::vector<MergeRange>({kColumnB}));
  EXPECT_EQ(wb.sheet(0).validations()[1].ranges, std::vector<MergeRange>({kRows2To3}));

  auto xlsx = write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx));
  std::string sheet_xml;
  ASSERT_TRUE(
      test::extract_part(ByteSpan{xlsx.value().data(), xlsx.value().size()}, "xl/worksheets/sheet1.xml", &sheet_xml));
  EXPECT_NE(sheet_xml.find("sqref=\"B1:B1048576\""), std::string::npos) << sheet_xml;
  EXPECT_NE(sheet_xml.find("sqref=\"A2:XFD3\""), std::string::npos) << sheet_xml;
  auto xlsx_back = read_ooxml(ByteSpan{xlsx.value().data(), xlsx.value().size()});
  ASSERT_TRUE(static_cast<bool>(xlsx_back));
  ASSERT_EQ(xlsx_back.value().workbook.sheet(0).validations().size(), 2U);
  EXPECT_EQ(xlsx_back.value().workbook.sheet(0).validations()[0].ranges, std::vector<MergeRange>({kColumnB}));

  auto xlsb = xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb));
  auto xlsb_back = xlsb::read_xlsb(ByteSpan{xlsb.value().data(), xlsb.value().size()});
  ASSERT_TRUE(static_cast<bool>(xlsb_back));
  const std::vector<DataValidation>& back = xlsb_back.value().workbook.sheet(0).validations();
  ASSERT_EQ(back.size(), 2U);
  EXPECT_EQ(back[0].ranges, std::vector<MergeRange>({kColumnB}));
  EXPECT_EQ(back[1].ranges, std::vector<MergeRange>({kRows2To3}));
}

}  // namespace
}  // namespace io
}  // namespace formulon
