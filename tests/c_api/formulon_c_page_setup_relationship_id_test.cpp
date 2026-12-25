// `fm_sheet_set_page_setup_xml` refuses a relationship id on a sheet without a printerSettings part. The test reads
// the attribute through its namespace, so the prefix spelling a caller chose does not change the outcome.

#include <string>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "utils/error.h"
#include "workbook.h"

namespace {

constexpr fm_status_t kInvalidArgument = static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument);

struct WorkbookGuard {
  fm_workbook_t* handle = nullptr;
  ~WorkbookGuard() { fm_workbook_destroy(handle); }
  WorkbookGuard() = default;
  WorkbookGuard(const WorkbookGuard&) = delete;
  WorkbookGuard& operator=(const WorkbookGuard&) = delete;
};

std::string GetPageSetupXml(fm_workbook_t* wb) {
  const char* xml = nullptr;
  EXPECT_EQ(fm_sheet_get_page_setup_xml(wb, 0, &xml), 0);
  return xml == nullptr ? std::string() : std::string(xml);
}

TEST(PageSetupRelationshipId, OtherPrefixForTheRelationshipsNamespaceIsRefusedWithoutThePart) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  EXPECT_EQ(fm_sheet_set_page_setup_xml(
                wb.handle, 0,
                "<pageSetup xmlns:x=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
                "orientation=\"portrait\" x:id=\"rId1\"/>"),
            kInvalidArgument);
  EXPECT_EQ(GetPageSetupXml(wb.handle), "");
}

TEST(PageSetupRelationshipId, OtherPrefixForTheRelationshipsNamespaceIsAcceptedWithThePart) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  wb.handle->workbook().sheet(0).mutable_print_settings().printer_settings_path =
      "xl/printerSettings/printerSettings1.bin";
  EXPECT_EQ(fm_sheet_set_page_setup_xml(
                wb.handle, 0,
                "<pageSetup xmlns:x=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
                "orientation=\"portrait\" x:id=\"rId1\"/>"),
            0);
  EXPECT_NE(GetPageSetupXml(wb.handle).find("r:id=\"rId1\""), std::string::npos);
}

TEST(PageSetupRelationshipId, AttributeNameEndingInRColonIdIsAccepted) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  EXPECT_EQ(fm_sheet_set_page_setup_xml(wb.handle, 0,
                                        "<pageSetup xmlns:ur=\"urn:example\" orientation=\"portrait\" ur:id=\"1\"/>"),
            0);
  EXPECT_NE(GetPageSetupXml(wb.handle), "");
}

TEST(PageSetupRelationshipId, ValueHoldingTheTextIsAccepted) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  EXPECT_EQ(fm_sheet_set_page_setup_xml(
                wb.handle, 0, "<pageSetup xmlns:ur=\"urn:example\" ur:note=\"r:id\" orientation=\"portrait\"/>"),
            0);
  EXPECT_NE(GetPageSetupXml(wb.handle), "");
}

TEST(PageSetupRelationshipId, RPrefixBoundToAnotherNamespaceIsAccepted) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  EXPECT_EQ(fm_sheet_set_page_setup_xml(wb.handle, 0,
                                        "<pageSetup xmlns:r=\"urn:example\" orientation=\"portrait\" r:id=\"rId1\"/>"),
            0);
  EXPECT_NE(GetPageSetupXml(wb.handle), "");
}

}  // namespace
