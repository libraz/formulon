// Stable C ABI: pivot filters and subtotal functions survive save + reload.

#include <cmath>
#include <cstdint>
#include <limits>
#include <set>
#include <string>
#include <string_view>
#include <tuple>
#include <vector>

#include "formulon_c_out_index.h"
#include "formulon_c_pivot_test_helpers.h"

namespace {

// Region / Date / Amount over four records:
//   North 45300 100, South 45400 200, East 45500 50, North 45310 300.
// Region sums: North 400, South 200, East 50.
std::vector<std::uint8_t> BuildFilterPackage(std::string_view region_field_attrs, std::string_view filters_xml) {
  const std::string content_types =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
      "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
      "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
      "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
      "<Override PartName=\"/xl/workbook.xml\" "
      "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"
      "<Override PartName=\"/xl/worksheets/sheet1.xml\" "
      "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"
      "<Override PartName=\"/xl/pivotCache/pivotCacheDefinition1.xml\" "
      "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml\"/>"
      "<Override PartName=\"/xl/pivotCache/pivotCacheRecords1.xml\" "
      "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml\"/>"
      "<Override PartName=\"/xl/pivotTables/pivotTable1.xml\" "
      "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml\"/>"
      "</Types>";
  const std::string package_rels =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
      "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
      "<Relationship Id=\"rId1\" "
      "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" "
      "Target=\"xl/workbook.xml\"/></Relationships>";
  const std::string workbook_xml =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
      "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
      "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
      "<sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets>"
      "<pivotCaches><pivotCache cacheId=\"0\" r:id=\"rId2\"/></pivotCaches></workbook>";
  const std::string workbook_rels =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
      "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
      "<Relationship Id=\"rId1\" "
      "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" "
      "Target=\"worksheets/sheet1.xml\"/>"
      "<Relationship Id=\"rId2\" "
      "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition\" "
      "Target=\"pivotCache/pivotCacheDefinition1.xml\"/></Relationships>";
  const std::string sheet_xml =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
      "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData/></worksheet>";
  const std::string sheet_rels =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
      "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
      "<Relationship Id=\"rId1\" "
      "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable\" "
      "Target=\"../pivotTables/pivotTable1.xml\"/></Relationships>";
  const std::string cache_def =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
      "<pivotCacheDefinition xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
      "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rId1\" "
      // Excel's own root attributes: the records stand as written, and a reload does not refresh them.
      "refreshedBy=\"Author\" refreshedDate=\"45400\" createdVersion=\"8\" refreshedVersion=\"8\" "
      "minRefreshableVersion=\"3\" recordCount=\"4\"><cacheSource type=\"worksheet\">"
      "<worksheetSource ref=\"A1:C5\" sheet=\"Sheet1\"/>"
      "</cacheSource><cacheFields count=\"3\">"
      "<cacheField name=\"Region\"><sharedItems count=\"3\"><s v=\"North\"/><s v=\"South\"/><s v=\"East\"/>"
      "</sharedItems></cacheField>"
      "<cacheField name=\"Date\" numFmtId=\"14\"><sharedItems containsSemiMixedTypes=\"0\" containsNonDate=\"0\" "
      "containsDate=\"1\" containsString=\"0\" minDate=\"2024-01-09T00:00:00\" maxDate=\"2024-07-28T00:00:00\"/>"
      "</cacheField>"
      "<cacheField name=\"Amount\"><sharedItems containsNumber=\"1\"/></cacheField>"
      "</cacheFields></pivotCacheDefinition>";
  const std::string cache_rels =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
      "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
      "<Relationship Id=\"rId1\" "
      "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords\" "
      "Target=\"pivotCacheRecords1.xml\"/></Relationships>";
  const std::string cache_records =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
      "<pivotCacheRecords xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"4\">"
      "<r><x v=\"0\"/><d v=\"2024-01-09T00:00:00\"/><n v=\"100\"/></r>"
      "<r><x v=\"1\"/><d v=\"2024-04-18T00:00:00\"/><n v=\"200\"/></r>"
      "<r><x v=\"2\"/><d v=\"2024-07-27T00:00:00\"/><n v=\"50\"/></r>"
      "<r><x v=\"0\"/><d v=\"2024-01-19T00:00:00\"/><n v=\"300\"/></r>"
      "</pivotCacheRecords>";
  std::string table_def =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
      "<pivotTableDefinition xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
      "name=\"PT\" cacheId=\"0\" dataCaption=\"Values\" updatedVersion=\"8\">"
      "<location ref=\"E1:F5\" firstHeaderRow=\"1\" firstDataRow=\"1\" firstDataCol=\"1\"/>"
      "<pivotFields count=\"3\"><pivotField axis=\"axisRow\" showAll=\"0\"";
  table_def.append(region_field_attrs);
  table_def.append(
      "><items count=\"4\"><item x=\"0\"/><item x=\"1\"/><item x=\"2\"/><item t=\"default\"/></items>"
      "</pivotField><pivotField showAll=\"0\"/><pivotField dataField=\"1\" showAll=\"0\"/></pivotFields>"
      "<rowFields count=\"1\"><field x=\"0\"/></rowFields>"
      "<dataFields count=\"1\"><dataField name=\"Sum of Amount\" fld=\"2\" baseField=\"0\" baseItem=\"0\"/>"
      "</dataFields>"
      "<pivotTableStyleInfo name=\"PivotStyleLight16\" showRowHeaders=\"1\" showColHeaders=\"1\" "
      "showRowStripes=\"0\" showColStripes=\"0\" showLastColumn=\"1\"/>");
  table_def.append(filters_xml);
  table_def.append("</pivotTableDefinition>");
  return BuildZip({
      {"[Content_Types].xml", content_types},
      {"_rels/.rels", package_rels},
      {"xl/workbook.xml", workbook_xml},
      {"xl/_rels/workbook.xml.rels", workbook_rels},
      {"xl/worksheets/sheet1.xml", sheet_xml},
      {"xl/worksheets/_rels/sheet1.xml.rels", sheet_rels},
      {"xl/pivotCache/pivotCacheDefinition1.xml", cache_def},
      {"xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels", cache_rels},
      {"xl/pivotCache/pivotCacheRecords1.xml", cache_records},
      {"xl/pivotTables/pivotTable1.xml", table_def},
  });
}

std::set<std::string> RowLabels(fm_workbook_t* wb) {
  PivotCellsGuard projected;
  EXPECT_EQ(fm_sheet_get_pivot_layout(wb, 0, 0, &projected.handle), 0) << fm_get_last_error_message();
  std::set<std::string> out;
  for (const fm_pivot_cell_info_t& cell : CollectCells(projected.handle)) {
    if (cell.kind == FM_PIVOT_CELL_KIND_ROW_LABEL && cell.value.kind == FM_VALUE_KIND_TEXT &&
        cell.value.u.text != nullptr) {
      out.insert(cell.value.u.text);
    }
  }
  return out;
}

std::vector<std::uint8_t> Save(fm_workbook_t* wb) {
  BufferGuard saved;
  EXPECT_EQ(fm_workbook_save(wb, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0) << fm_get_last_error_message();
  return std::vector<std::uint8_t>(saved.data, saved.data + saved.len);
}

std::string FiltersBlock(const std::string& xml) {
  const std::size_t begin = xml.find("<filters");
  const std::size_t end = xml.rfind("</filters>");
  if (begin == std::string::npos || end == std::string::npos) {
    return {};
  }
  return xml.substr(begin, end + std::string_view("</filters>").size() - begin);
}

fm_pivot_filter_t TextSpec(fm_pivot_filter_kind_t type, std::uint32_t field, const char* text) {
  fm_pivot_filter_t spec = FM_STRUCT_INIT(fm_pivot_filter_t);
  spec.field_index = field;
  spec.kind = type;
  spec.value_kind = FM_PIVOT_FILTER_OPERAND_KIND_TEXT;
  spec.value_text = text;
  spec.value_high_kind = FM_PIVOT_FILTER_OPERAND_KIND_ABSENT;
  return spec;
}

fm_pivot_filter_t NumberSpec(fm_pivot_filter_kind_t type, std::uint32_t field, double low, double high) {
  fm_pivot_filter_t spec = FM_STRUCT_INIT(fm_pivot_filter_t);
  spec.field_index = field;
  spec.kind = type;
  spec.value_kind = FM_PIVOT_FILTER_OPERAND_KIND_DOUBLE;
  spec.value_double = low;
  spec.value_high_kind = std::isnan(high) ? FM_PIVOT_FILTER_OPERAND_KIND_ABSENT : FM_PIVOT_FILTER_OPERAND_KIND_DOUBLE;
  spec.value_high_double = std::isnan(high) ? 0.0 : high;
  return spec;
}

struct FilterCase {
  const char* label;
  fm_pivot_filter_t spec;
  std::set<std::string> kept;
};

}  // namespace

// Each public filter type, added to a loaded pivot, is saved, reads back with
// the same spec, and filters the reloaded report the same way.
TEST(FormulonCApiPivotFilterPersistence, EachFilterTypeSurvivesSaveAndReload) {
  const double kNone = std::numeric_limits<double>::quiet_NaN();
  fm_pivot_filter_t top = NumberSpec(FM_PIVOT_FILTER_KIND_VALUE_TOP_COUNT, 0U, 0.0, kNone);
  top.value_kind = FM_PIVOT_FILTER_OPERAND_KIND_INT;
  top.value_int = 1;
  const FilterCase cases[] = {
      {"contains", TextSpec(FM_PIVOT_FILTER_KIND_LABEL_CONTAINS, 0U, "orth"), {"North"}},
      {"begins", TextSpec(FM_PIVOT_FILTER_KIND_LABEL_BEGINS_WITH, 0U, "S"), {"South"}},
      {"top", top, {"North"}},
      {"greater", NumberSpec(FM_PIVOT_FILTER_KIND_VALUE_GREATER_THAN, 0U, 150.0, kNone), {"North", "South"}},
      {"between", NumberSpec(FM_PIVOT_FILTER_KIND_VALUE_BETWEEN, 0U, 100.0, 250.0), {"South"}},
      {"date", NumberSpec(FM_PIVOT_FILTER_KIND_DATE_BETWEEN, 1U, 45390.0, 45410.0), {"South"}},
  };
  const std::vector<std::uint8_t> package = BuildFilterPackage("", "");
  for (const FilterCase& c : cases) {
    SCOPED_TRACE(c.label);
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_load(package.data(), package.size(), nullptr, &wb.handle), 0) << fm_get_last_error_message();
    if (c.spec.field_index == 1U) {
      // The date field sits on no axis in the fixture; a filter takes its field's axis.
      ASSERT_EQ(fm_sheet_set_pivot_field_axis(wb.handle, 0, 0, 1, FM_PIVOT_AXIS_PAGE), 0)
          << fm_get_last_error_message();
    }
    ASSERT_EQ(fm_sheet_add_pivot_filter(wb.handle, 0, 0, &c.spec, ignored_index()), 0) << fm_get_last_error_message();
    EXPECT_EQ(RowLabels(wb.handle), c.kept);

    const std::vector<std::uint8_t> saved = Save(wb.handle);
    const std::string saved_xml = ExtractZipEntry(saved, "xl/pivotTables/pivotTable1.xml");
    EXPECT_NE(saved_xml.find("<filters count=\"1\">"), std::string::npos) << saved_xml;

    WorkbookGuard back;
    ASSERT_EQ(fm_workbook_load(saved.data(), saved.size(), nullptr, &back.handle), 0) << fm_get_last_error_message();
    std::size_t count = 0;
    ASSERT_EQ(fm_sheet_get_pivot_filter_count(back.handle, 0, 0, &count), 0);
    ASSERT_EQ(count, 1U);
    fm_pivot_filter_t read = FM_STRUCT_INIT(fm_pivot_filter_t);
    ASSERT_EQ(fm_sheet_get_pivot_filter_at(back.handle, 0, 0, 0, &read), 0) << fm_get_last_error_message();
    EXPECT_EQ(read.kind, c.spec.kind);
    EXPECT_EQ(read.field_index, c.spec.field_index);
    EXPECT_EQ(read.value_kind, c.spec.value_kind);
    EXPECT_EQ(read.value_int, c.spec.value_int);
    EXPECT_EQ(read.value_double, c.spec.value_double);
    if (c.spec.value_kind == FM_PIVOT_FILTER_OPERAND_KIND_TEXT) {
      EXPECT_STREQ(read.value_text, c.spec.value_text);
    }
    EXPECT_EQ(read.value_high_kind, c.spec.value_high_kind);
    EXPECT_EQ(read.value_high_double, c.spec.value_high_double);
    EXPECT_EQ(read.data_field_index, c.spec.data_field_index);
    EXPECT_EQ(RowLabels(back.handle), c.kept);
    // A second save re-emits the decoded entry byte for byte.
    EXPECT_EQ(FiltersBlock(ExtractZipEntry(Save(back.handle), "xl/pivotTables/pivotTable1.xml")),
              FiltersBlock(saved_xml));
  }
}

// A pivot assembled entirely through the C ABI persists its filter too.
TEST(FormulonCApiPivotFilterPersistence, ScratchPivotFilterSurvivesSaveAndReload) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  FillScratchSource(wb.handle);
  const fm_pivot_filter_t spec = TextSpec(FM_PIVOT_FILTER_KIND_LABEL_BEGINS_WITH, 0U, "N");
  ASSERT_EQ(fm_sheet_add_pivot_filter(wb.handle, 0, pivot_index, &spec, ignored_index()), 0)
      << fm_get_last_error_message();
  const std::vector<std::uint8_t> saved = Save(wb.handle);

  WorkbookGuard back;
  ASSERT_EQ(fm_workbook_load(saved.data(), saved.size(), nullptr, &back.handle), 0) << fm_get_last_error_message();
  std::size_t count = 0;
  ASSERT_EQ(fm_sheet_get_pivot_filter_count(back.handle, 0, 0, &count), 0);
  EXPECT_EQ(count, 1U);
  EXPECT_TRUE(LayoutHasText(back.handle, 0, "North"));
  EXPECT_FALSE(LayoutHasText(back.handle, 0, "South"));
}

namespace {

constexpr std::string_view kMixedFilters =
    "<filters count=\"4\">"
    "<filter fld=\"0\" type=\"captionNotEqual\" evalOrder=\"-1\" id=\"1\" stringValue1=\"East\"><autoFilter "
    "ref=\"A1\"><filterColumn colId=\"0\"><customFilters><customFilter operator=\"notEqual\" val=\"East\"/>"
    "</customFilters></filterColumn></autoFilter></filter>"
    "<filter fld=\"0\" type=\"count\" evalOrder=\"-1\" id=\"2\" iMeasureFld=\"0\"><autoFilter ref=\"A1\">"
    "<filterColumn colId=\"0\"><top10 val=\"2\" filterVal=\"2\"/></filterColumn></autoFilter></filter>"
    "<filter fld=\"0\" type=\"percent\" evalOrder=\"-1\" id=\"3\" iMeasureFld=\"0\"><autoFilter ref=\"A1\">"
    "<filterColumn colId=\"0\"><top10 percent=\"1\" val=\"50\" filterVal=\"50\"/></filterColumn></autoFilter>"
    "</filter>"
    "<filter fld=\"1\" type=\"someFutureFamily\" evalOrder=\"-1\" id=\"4\"><autoFilter ref=\"A1\"/></filter>"
    "</filters>";

}  // namespace

// Every decodable entry is listed and evaluated, an unknown one is kept as
// is, and the whole block is saved byte for byte; removing the listed
// entries leaves the unknown one in place.
TEST(FormulonCApiPivotFilterPersistence, LoadedUnsupportedFiltersAreKeptVerbatim) {
  const std::vector<std::uint8_t> package = BuildFilterPackage("", kMixedFilters);
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_load(package.data(), package.size(), nullptr, &wb.handle), 0) << fm_get_last_error_message();
  std::size_t count = 0;
  ASSERT_EQ(fm_sheet_get_pivot_filter_count(wb.handle, 0, 0, &count), 0);
  ASSERT_EQ(count, 3U);
  const fm_pivot_filter_kind_t types[] = {FM_PIVOT_FILTER_KIND_LABEL_NOT_EQUAL, FM_PIVOT_FILTER_KIND_VALUE_TOP_COUNT,
                                          FM_PIVOT_FILTER_KIND_VALUE_TOP_PERCENT};
  for (std::size_t i = 0; i < 3U; ++i) {
    fm_pivot_filter_t read = FM_STRUCT_INIT(fm_pivot_filter_t);
    ASSERT_EQ(fm_sheet_get_pivot_filter_at(wb.handle, 0, 0, i, &read), 0) << fm_get_last_error_message();
    EXPECT_EQ(read.kind, types[i]);
    EXPECT_EQ(read.field_index, 0U);
  }
  fm_pivot_filter_t top = FM_STRUCT_INIT(fm_pivot_filter_t);
  ASSERT_EQ(fm_sheet_get_pivot_filter_at(wb.handle, 0, 0, 1, &top), 0) << fm_get_last_error_message();
  EXPECT_EQ(top.value_kind, FM_PIVOT_FILTER_OPERAND_KIND_INT);
  EXPECT_EQ(top.value_int, 2);
  // not-East, then top 2 of North 400 / South 200, then the top 50% of 600.
  const std::set<std::string> kept = {"North"};
  EXPECT_EQ(RowLabels(wb.handle), kept);

  const std::vector<std::uint8_t> saved = Save(wb.handle);
  EXPECT_EQ(FiltersBlock(ExtractZipEntry(saved, "xl/pivotTables/pivotTable1.xml")), std::string(kMixedFilters));
  WorkbookGuard back;
  ASSERT_EQ(fm_workbook_load(saved.data(), saved.size(), nullptr, &back.handle), 0) << fm_get_last_error_message();
  EXPECT_EQ(RowLabels(back.handle), kept);

  ASSERT_EQ(fm_sheet_remove_pivot_filter(back.handle, 0, 0, 1), 0) << fm_get_last_error_message();
  const std::string edited = FiltersBlock(SavedPivotXml(back.handle));
  EXPECT_EQ(edited.rfind("<filters count=\"3\">", 0), 0U) << edited;
  EXPECT_EQ(edited.find("type=\"count\""), std::string::npos) << edited;
  EXPECT_LT(edited.find("captionNotEqual"), edited.find("percent"));
  EXPECT_LT(edited.find("percent"), edited.find("someFutureFamily"));
  ASSERT_EQ(fm_sheet_clear_pivot_filters(back.handle, 0, 0), 0);
  const std::string cleared = FiltersBlock(SavedPivotXml(back.handle));
  EXPECT_EQ(cleared.rfind("<filters count=\"1\">", 0), 0U) << cleared;
  EXPECT_NE(cleared.find("someFutureFamily"), std::string::npos) << cleared;
  EXPECT_EQ(cleared.find("captionNotEqual"), std::string::npos) << cleared;
}

// A sum filter read at -1 is added back as stored while the table holds it; once cleared, the amount meets the bound.
TEST(FormulonCApiPivotFilterPersistence, ReadTopAmountAddedBackIsKeptAsStored) {
  const std::vector<std::uint8_t> package = BuildFilterPackage(
      "",
      "<filters count=\"1\"><filter fld=\"0\" type=\"sum\" evalOrder=\"-1\" id=\"1\" iMeasureFld=\"0\">"
      "<autoFilter ref=\"A1\"><filterColumn colId=\"0\"><top10 val=\"-1\" filterVal=\"-1\"/></filterColumn>"
      "</autoFilter></filter></filters>");
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_load(package.data(), package.size(), nullptr, &wb.handle), 0) << fm_get_last_error_message();
  fm_pivot_filter_t read = FM_STRUCT_INIT(fm_pivot_filter_t);
  ASSERT_EQ(fm_sheet_get_pivot_filter_at(wb.handle, 0, 0, 0, &read), 0) << fm_get_last_error_message();
  EXPECT_EQ(read.kind, FM_PIVOT_FILTER_KIND_VALUE_TOP_SUM);
  std::size_t index = 0;
  ASSERT_EQ(fm_sheet_add_pivot_filter(wb.handle, 0, 0, &read, &index), 0) << fm_get_last_error_message();
  EXPECT_EQ(index, 1U);
  fm_pivot_filter_t back = FM_STRUCT_INIT(fm_pivot_filter_t);
  ASSERT_EQ(fm_sheet_get_pivot_filter_at(wb.handle, 0, 0, 1, &back), 0) << fm_get_last_error_message();
  EXPECT_EQ(back.value_kind, read.value_kind);
  EXPECT_EQ(back.value_int, read.value_int);
  EXPECT_EQ(back.value_double, read.value_double);
  fm_pivot_filter_t other = read;
  other.value_kind = FM_PIVOT_FILTER_OPERAND_KIND_DOUBLE;
  other.value_double = -2.0;
  EXPECT_EQ(fm_sheet_add_pivot_filter(wb.handle, 0, 0, &other, &index), FM_STATUS_INVALID_ARGUMENT);
  ASSERT_EQ(fm_sheet_clear_pivot_filters(wb.handle, 0, 0), 0);
  EXPECT_EQ(fm_sheet_add_pivot_filter(wb.handle, 0, 0, &read, &index), FM_STATUS_INVALID_ARGUMENT);
}

// The subtotal selection reads back before a save, after one, and from a
// file that carries it.
TEST(FormulonCApiPivotFilterPersistence, SubtotalFunctionsReadBack) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), 0);
  std::uint32_t cache_id = 0;
  std::size_t pivot_index = 0;
  ASSERT_EQ(BuildScratchPivot(wb.handle, &cache_id, &pivot_index), 0) << fm_get_last_error_message();
  FillScratchSource(wb.handle);
  fm_pivot_field_info_t info = FM_STRUCT_INIT(fm_pivot_field_info_t);
  ASSERT_EQ(fm_sheet_get_pivot_field_at(wb.handle, 0, pivot_index, 0, &info), 0);
  EXPECT_EQ(info.default_subtotal, 1);
  EXPECT_EQ(info.subtotal_functions, 0U);

  const int32_t count_and_sum[] = {FM_PIVOT_AGGREGATION_COUNT, FM_PIVOT_AGGREGATION_SUM};
  ASSERT_EQ(fm_sheet_set_pivot_field_subtotal_functions(wb.handle, 0, pivot_index, 0, count_and_sum, 2), 0);
  ASSERT_EQ(fm_sheet_get_pivot_field_at(wb.handle, 0, pivot_index, 0, &info), 0);
  const std::uint32_t sum_count = (1U << FM_PIVOT_AGGREGATION_SUM) | (1U << FM_PIVOT_AGGREGATION_COUNT);
  EXPECT_EQ(info.default_subtotal, 0);
  EXPECT_EQ(info.subtotal_functions, sum_count);

  const std::vector<std::uint8_t> saved = Save(wb.handle);
  WorkbookGuard back;
  ASSERT_EQ(fm_workbook_load(saved.data(), saved.size(), nullptr, &back.handle), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_get_pivot_field_at(back.handle, 0, 0, 0, &info), 0);
  EXPECT_EQ(info.default_subtotal, 0);
  EXPECT_EQ(info.subtotal_functions, sum_count);
  // The value field carries the default.
  ASSERT_EQ(fm_sheet_get_pivot_field_at(back.handle, 0, 0, 1, &info), 0);
  EXPECT_EQ(info.default_subtotal, 1);
  EXPECT_EQ(info.subtotal_functions, 0U);

  for (const auto& [attrs, want_default, want_fns] :
       {std::tuple<std::string_view, std::int32_t, std::uint32_t>{" defaultSubtotal=\"0\"", 0, 0U},
        std::tuple<std::string_view, std::int32_t, std::uint32_t>{
            " avgSubtotal=\"1\" maxSubtotal=\"1\"", 0,
            (1U << FM_PIVOT_AGGREGATION_AVERAGE) | (1U << FM_PIVOT_AGGREGATION_MAX)}}) {
    SCOPED_TRACE(std::string(attrs));
    const std::vector<std::uint8_t> package = BuildFilterPackage(attrs, "");
    WorkbookGuard loaded;
    ASSERT_EQ(fm_workbook_load(package.data(), package.size(), nullptr, &loaded.handle), 0)
        << fm_get_last_error_message();
    ASSERT_EQ(fm_sheet_get_pivot_field_at(loaded.handle, 0, 0, 0, &info), 0);
    EXPECT_EQ(info.default_subtotal, want_default);
    EXPECT_EQ(info.subtotal_functions, want_fns);
  }
}
