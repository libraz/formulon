// Stable C ABI protection and presence-flag tests.

#include <array>

#include "formulon_c_styles_test_helpers.h"

namespace {

// One `<protection>` fixture: what a record states and the element it writes.
struct ProtectionCase {
  bool has_element;
  fm_cell_protection_t protection;
  const char* element;
};

// `<protection/>`, `locked="1"`, `hidden="0"`, `locked="0" hidden="1"`, and no element at all.
const std::array<ProtectionCase, 5> kProtectionFixture = {{
    {true, {0, 0, 0, 0}, "<protection/>"},
    {true, {1, 1, 0, 0}, "<protection locked=\"1\"/>"},
    {true, {0, 0, 1, 0}, "<protection hidden=\"0\"/>"},
    {true, {1, 0, 1, 1}, "<protection locked=\"0\" hidden=\"1\"/>"},
    {false, {0, 0, 0, 0}, ""},
}};

void ExpectSameProtection(const fm_cell_protection_t& got, const fm_cell_protection_t& want) {
  EXPECT_EQ(got.has_locked, want.has_locked);
  EXPECT_EQ(got.has_hidden, want.has_hidden);
  EXPECT_EQ(got.locked, want.has_locked != 0 ? want.locked : 1);
  EXPECT_EQ(got.hidden, want.has_hidden != 0 ? want.hidden : 0);
}

fm_cell_xf_t XfWith(const ProtectionCase& fixture) {
  fm_cell_xf_t xf{};
  xf.has_protection = fixture.has_element ? 1 : 0;
  xf.protection = fixture.protection;
  return xf;
}

fm_dxf_t DxfWith(const ProtectionCase& fixture) {
  fm_dxf_t dxf{};
  // A dxf that states nothing else needs a part to stay distinct from the empty record.
  dxf.has_font = 1;
  dxf.font.has_bold = 1;
  dxf.font.bold = 1;
  dxf.has_protection = fixture.has_element ? 1 : 0;
  dxf.protection = fixture.protection;
  return dxf;
}

}  // namespace

TEST(FormulonCApiStyles, CellXfProtectionFixtureReadsBackAndReAddsAsTheSameRecord) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  std::array<std::uint32_t, 5> indices{};
  for (std::size_t i = 0; i < kProtectionFixture.size(); ++i) {
    const fm_cell_xf_t record = XfWith(kProtectionFixture[i]);
    ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &record, &indices[i]), 0) << i;
    fm_cell_xf_t got{};
    ASSERT_EQ(fm_workbook_get_cell_xf_at(wb.handle, indices[i], &got), 0) << i;
    EXPECT_EQ(got.has_protection, kProtectionFixture[i].has_element ? 1 : 0) << i;
    ExpectSameProtection(got.protection, kProtectionFixture[i].protection);

    // What was read is accepted as is and is the same record.
    std::uint32_t again = 0xFFFFFFFFU;
    ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &got, &again), 0) << i;
    EXPECT_EQ(again, indices[i]) << i;
  }
  // Every spelling is its own record; the record that states nothing is the default one.
  for (std::size_t i = 0; i < indices.size(); ++i) {
    for (std::size_t j = i + 1U; j < indices.size(); ++j) {
      EXPECT_NE(indices[i], indices[j]) << i << " " << j;
    }
  }
  EXPECT_EQ(indices[4], 0U);

  const std::string xml = formulon::io::write_styles(wb.handle->workbook().styles());
  for (const ProtectionCase& fixture : kProtectionFixture) {
    if (fixture.has_element) {
      EXPECT_NE(xml.find(fixture.element), std::string::npos) << fixture.element;
    }
  }
}

TEST(FormulonCApiStyles, CellXfProtectionSurvivesASaveAndLoad) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  for (std::size_t i = 0; i < kProtectionFixture.size(); ++i) {
    const fm_cell_xf_t record = XfWith(kProtectionFixture[i]);
    std::uint32_t index = 0;
    ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &record, &index), 0);
    ASSERT_EQ(fm_sheet_set_number(wb.handle, 0, static_cast<std::uint32_t>(i), 0, 1.0), 0);
    ASSERT_EQ(fm_sheet_set_cell_xf_index(wb.handle, 0, static_cast<std::uint32_t>(i), 0, index), 0);
  }
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  const std::string styles_xml = ExtractStylesXml(saved);
  for (const ProtectionCase& fixture : kProtectionFixture) {
    if (fixture.has_element) {
      EXPECT_NE(styles_xml.find(fixture.element), std::string::npos) << fixture.element << "\n" << styles_xml;
    }
  }

  WorkbookGuard reloaded;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &reloaded.handle), 0);
  for (std::size_t i = 0; i < kProtectionFixture.size(); ++i) {
    std::uint32_t index = 0;
    ASSERT_EQ(GetCellXfIndex(reloaded.handle, 0, static_cast<std::uint32_t>(i), 0, &index), 0) << i;
    fm_cell_xf_t got{};
    ASSERT_EQ(fm_workbook_get_cell_xf_at(reloaded.handle, index, &got), 0) << i;
    EXPECT_EQ(got.has_protection, kProtectionFixture[i].has_element ? 1 : 0) << i;
    ExpectSameProtection(got.protection, kProtectionFixture[i].protection);
  }
}

TEST(FormulonCApiStyles, CellStyleXfProtectionRoundTripsStatedDefaults) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  fm_cell_xf_t style{};
  style.has_protection = 1;
  style.protection = {1, 1, 1, 0};  // both stated at their defaults
  std::uint32_t index = 0;
  ASSERT_EQ(fm_workbook_add_cell_style_xf(wb.handle, &style, &index), 0);
  fm_cell_xf_t got{};
  ASSERT_EQ(fm_workbook_get_cell_style_xf_at(wb.handle, index, &got), 0);
  EXPECT_EQ(got.has_protection, 1);
  EXPECT_EQ(got.protection.has_locked, 1);
  EXPECT_EQ(got.protection.locked, 1);
  EXPECT_EQ(got.protection.has_hidden, 1);
  EXPECT_EQ(got.protection.hidden, 0);
}

TEST(FormulonCApiStyles, CellXfIgnoresPoisonForOmittedProtectionAttributes) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  // Without `has_protection` the nested record is not read at all.
  fm_cell_xf_t poison{};
  poison.protection = {0, 7, 0, 9};
  std::uint32_t omitted_index = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &poison, &omitted_index), 0);
  EXPECT_EQ(omitted_index, 0U);

  // With it, a value whose own flag is 0 is not read either.
  poison.has_protection = 1;
  std::uint32_t explicit_index = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &poison, &explicit_index), 0);
  fm_cell_xf_t empty{};
  empty.has_protection = 1;
  std::uint32_t empty_index = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_cell_xf(wb.handle, &empty, &empty_index), 0);
  EXPECT_EQ(empty_index, explicit_index);
  EXPECT_NE(explicit_index, 0U);

  fm_cell_xf_t got{};
  ASSERT_EQ(fm_workbook_get_cell_xf_at(wb.handle, explicit_index, &got), 0);
  EXPECT_EQ(got.has_protection, 1);
  EXPECT_EQ(got.protection.has_locked, 0);
  EXPECT_EQ(got.protection.locked, 1);
  EXPECT_EQ(got.protection.has_hidden, 0);
  EXPECT_EQ(got.protection.hidden, 0);
}

TEST(FormulonCApiStyles, DxfProtectionFixtureReadsBackAndReAddsAsTheSameRecord) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);

  std::array<std::uint32_t, 5> indices{};
  for (std::size_t i = 0; i < kProtectionFixture.size(); ++i) {
    const fm_dxf_t record = DxfWith(kProtectionFixture[i]);
    ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &record, &indices[i]), 0) << i;
    fm_dxf_t got{};
    ASSERT_EQ(fm_workbook_get_dxf_at(wb.handle, indices[i], &got), 0) << i;
    EXPECT_EQ(got.has_protection, kProtectionFixture[i].has_element ? 1 : 0) << i;
    ExpectSameProtection(got.protection, kProtectionFixture[i].protection);

    std::uint32_t again = 0xFFFFFFFFU;
    ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &got, &again), 0) << i;
    EXPECT_EQ(again, indices[i]) << i;

    EXPECT_EQ(wb.handle->workbook().styles().dxfs[indices[i]].protection_xml, kProtectionFixture[i].element) << i;
  }
  for (std::size_t i = 0; i < indices.size(); ++i) {
    for (std::size_t j = i + 1U; j < indices.size(); ++j) {
      EXPECT_NE(indices[i], indices[j]) << i << " " << j;
    }
  }

  // The record is overwritten in place with the same fields.
  const fm_dxf_t replacement = DxfWith(kProtectionFixture[3]);
  ASSERT_EQ(fm_workbook_set_dxf(wb.handle, indices[0], &replacement), 0);
  fm_dxf_t replaced{};
  ASSERT_EQ(fm_workbook_get_dxf_at(wb.handle, indices[0], &replaced), 0);
  ExpectSameProtection(replaced.protection, kProtectionFixture[3].protection);
}

TEST(FormulonCApiStyles, DxfProtectionSurvivesASaveAndLoad) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::array<std::uint32_t, 5> indices{};
  for (std::size_t i = 0; i < kProtectionFixture.size(); ++i) {
    const fm_dxf_t record = DxfWith(kProtectionFixture[i]);
    ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &record, &indices[i]), 0);
  }
  UseEveryDxf(wb.handle);
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(wb.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0);
  const std::string styles_xml = ExtractStylesXml(saved);
  for (const ProtectionCase& fixture : kProtectionFixture) {
    if (fixture.has_element) {
      EXPECT_NE(styles_xml.find(fixture.element), std::string::npos) << fixture.element << "\n" << styles_xml;
    }
  }

  WorkbookGuard reloaded;
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &reloaded.handle), 0);
  for (std::size_t i = 0; i < kProtectionFixture.size(); ++i) {
    fm_dxf_t got{};
    ASSERT_EQ(fm_workbook_get_dxf_at(reloaded.handle, indices[i], &got), 0) << i;
    EXPECT_EQ(got.has_protection, kProtectionFixture[i].has_element ? 1 : 0) << i;
    ExpectSameProtection(got.protection, kProtectionFixture[i].protection);
    std::uint32_t again = 0xFFFFFFFFU;
    ASSERT_EQ(fm_workbook_add_dxf(reloaded.handle, &got, &again), 0) << i;
    EXPECT_EQ(again, indices[i]) << i;
  }
}

TEST(FormulonCApiStyles, DxfStoredProtectionReadsTypedAndDedupsByWhatItStates) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  formulon::DifferentialFormat reordered;
  reordered.protection_xml = "<protection hidden=\"true\" locked=\"false\"/>";
  formulon::DifferentialFormat not_boolean;
  not_boolean.protection_xml = "<protection locked=\"maybe\" hidden=\"1\"/>";
  auto& dxfs = wb.handle->workbook().mutable_styles().dxfs;
  const auto base = static_cast<std::uint32_t>(dxfs.size());
  dxfs.push_back(reordered);
  dxfs.push_back(not_boolean);

  // Attribute order and the boolean's lexical form do not make a different record.
  fm_dxf_t got{};
  ASSERT_EQ(fm_workbook_get_dxf_at(wb.handle, base, &got), 0);
  ASSERT_EQ(got.has_protection, 1);
  ExpectSameProtection(got.protection, kProtectionFixture[3].protection);
  std::uint32_t index = 0xFFFFFFFFU;
  ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &got, &index), 0);
  EXPECT_EQ(index, base);

  // An attribute that is not a boolean reads as omitted, and the record it reads as is a new one.
  fm_dxf_t partial{};
  ASSERT_EQ(fm_workbook_get_dxf_at(wb.handle, base + 1U, &partial), 0);
  ASSERT_EQ(partial.has_protection, 1);
  EXPECT_EQ(partial.protection.has_locked, 0);
  EXPECT_EQ(partial.protection.locked, 1);
  EXPECT_EQ(partial.protection.has_hidden, 1);
  EXPECT_EQ(partial.protection.hidden, 1);
  ASSERT_EQ(fm_workbook_add_dxf(wb.handle, &partial, &index), 0);
  EXPECT_NE(index, base + 1U);
}

TEST(FormulonCApiStyles, CellXfAndProtectionFlagsOutsideZeroOrOneAreRefused) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::size_t before = 0;
  ASSERT_EQ(fm_workbook_get_cell_xf_count(wb.handle, &before), 0);
  std::uint32_t index = 0;

  fm_cell_xf_t xf{};
  xf.quote_prefix = 2;
  EXPECT_EQ(fm_workbook_add_cell_xf(wb.handle, &xf, &index), FM_STATUS_INVALID_ARGUMENT);
  xf.quote_prefix = 0;
  xf.has_protection = 2;
  EXPECT_EQ(fm_workbook_add_cell_xf(wb.handle, &xf, &index), FM_STATUS_INVALID_ARGUMENT);
  xf.has_protection = 1;
  xf.protection.has_locked = 1;
  xf.protection.locked = 2;
  EXPECT_EQ(fm_workbook_add_cell_xf(wb.handle, &xf, &index), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(fm_workbook_set_cell_xf(wb.handle, 0, &xf), FM_STATUS_INVALID_ARGUMENT);

  std::size_t after = 0;
  ASSERT_EQ(fm_workbook_get_cell_xf_count(wb.handle, &after), 0);
  EXPECT_EQ(after, before);
  fm_cell_xf_t first{};
  ASSERT_EQ(fm_workbook_get_cell_xf_at(wb.handle, 0, &first), 0);
  EXPECT_EQ(first.has_protection, 0);

  xf.protection.locked = 1;
  xf.protection.hidden = 7;  // unstated
  EXPECT_EQ(fm_workbook_add_cell_xf(wb.handle, &xf, &index), 0) << fm_get_last_error_message();
}
