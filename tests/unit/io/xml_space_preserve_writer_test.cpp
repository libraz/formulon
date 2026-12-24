// Text written as `<t>` or `<v>` content is bare when it is non-empty, holds no tab or line break and has no space at
// either end, and carries xml:space="preserve" otherwise; shared strings, inline strings and cached string results
// follow the one rule.

#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/ooxml/shared_strings_writer.h"
#include "io/ooxml_writer_cell.h"
#include "io/xml_utils.h"
#include "sheet.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace {

struct Shape {
  const char* text;
  const char* escaped;
  bool preserve;
};

const std::vector<Shape>& Shapes() {
  static const std::vector<Shape> shapes = {
      {"Region", "Region", false}, {"a b", "a b", false},  {"a ", "a ", true},     {" b", " b", true},
      {"   ", "   ", true},        {"x\ny", "x\ny", true}, {"x\ty", "x\ty", true},
  };
  return shapes;
}

std::string Element(const char* tag, const Shape& shape) {
  return std::string("<") + tag + (shape.preserve ? " xml:space=\"preserve\">" : ">") + shape.escaped + "</" + tag +
         ">";
}

TEST(XmlSpacePreserveWriter, HelperMarksOnlyTheBareShapeBare) {
  for (const Shape& shape : Shapes()) {
    EXPECT_EQ(needs_space_preserve(shape.text), shape.preserve) << shape.text;
  }
  EXPECT_TRUE(needs_space_preserve(""));
}

TEST(XmlSpacePreserveWriter, SharedStrings) {
  Workbook wb = Workbook::create();
  std::uint32_t row = 0U;
  for (const Shape& shape : Shapes()) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, row++, 0U, Value::text(shape.text))));
  }
  const std::string xml = WriteSharedStrings(BuildSharedStrings(wb));
  for (const Shape& shape : Shapes()) {
    EXPECT_NE(xml.find("<si>" + Element("t", shape) + "</si>"), std::string::npos) << shape.text << "\n" << xml;
  }
}

TEST(XmlSpacePreserveWriter, InlineStrings) {
  Sheet sheet("Sheet1");
  std::uint32_t row = 0U;
  for (const Shape& shape : Shapes()) {
    sheet.set_cell_value(row++, 0U, Value::text(shape.text));
  }
  std::string xml;
  AppendSheetDataXml(xml, sheet, {}, default_excel_profile().host, nullptr, 0U);
  for (const Shape& shape : Shapes()) {
    EXPECT_NE(xml.find("<is>" + Element("t", shape) + "</is>"), std::string::npos) << shape.text << "\n" << xml;
  }
}

TEST(XmlSpacePreserveWriter, CachedStringResults) {
  for (const Shape& shape : Shapes()) {
    Sheet sheet("Sheet1");
    sheet.set_cell_formula(0U, 0U, "=A2");
    std::vector<Value> cells = {Value::text(shape.text)};
    ASSERT_TRUE(sheet.commit_spill(0U, 0U, 1U, 1U, std::move(cells)));
    std::string xml;
    AppendSheetDataXml(xml, sheet, {}, default_excel_profile().host, nullptr, 0U);
    EXPECT_NE(xml.find(Element("v", shape) + "</c>"), std::string::npos) << shape.text << "\n" << xml;
  }
}

}  // namespace
}  // namespace io
}  // namespace formulon
