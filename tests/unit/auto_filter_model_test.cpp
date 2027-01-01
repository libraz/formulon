#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <regex>
#include <string>
#include <string_view>
#include <tuple>
#include <utility>
#include <vector>

#include "auto_filter.h"
#include "defined_name.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "io/auto_filter_xml.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/styles_writer.h"
#include "io/xlsb/writer.h"
#include "io/xml_utils.h"
#include "io/zip_reader.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "table.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace {

constexpr std::string_view kFilterDatabase = "_xlnm._FilterDatabase";

// The structure-edit setup: header row 2 of B2:F12, filters on c2
// (colId 1, value `1`) and c4 (colId 3, value `2`).
constexpr const char* kProbeFilter =
    "<autoFilter ref=\"B2:F12\"><filterColumn colId=\"1\"><filters><filter val=\"1\"/></filters></filterColumn>"
    "<filterColumn colId=\"3\"><filters><filter val=\"2\"/></filters></filterColumn></autoFilter>";

std::vector<std::uint8_t> ReadFileBytes(const std::string& path) {
  std::vector<std::uint8_t> out;
  FILE* file = std::fopen(path.c_str(), "rb");
  if (file == nullptr) {
    ADD_FAILURE() << "could not open fixture: " << path;
    return out;
  }
  std::fseek(file, 0, SEEK_END);
  const long size = std::ftell(file);
  std::fseek(file, 0, SEEK_SET);
  out.resize(size > 0 ? static_cast<std::size_t>(size) : 0U);
  if (std::fread(out.data(), 1, out.size(), file) != out.size()) {
    ADD_FAILURE() << "short read on fixture: " << path;
  }
  std::fclose(file);
  return out;
}

std::vector<std::uint8_t> FixtureBytes() {
  return ReadFileBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/auto_filter_kinds.xlsx");
}

Workbook Load(const std::vector<std::uint8_t>& bytes) {
  auto result = io::read_ooxml(io::ByteSpan{bytes.data(), bytes.size()});
  EXPECT_TRUE(static_cast<bool>(result)) << (result ? "" : result.error().message());
  return result ? std::move(result.value().workbook) : Workbook::create_empty();
}

std::vector<std::uint8_t> Save(const Workbook& wb) {
  auto saved = io::write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message());
  return saved ? std::move(saved.value()) : std::vector<std::uint8_t>();
}

/// Every `<autoFilter>` element in the package's worksheet parts, as written.
/// `xml` with each dxfId replaced by the dxf it names in `wb`: Excel numbers a
/// saved dxf table in its own registration order, which a re-save of the same
/// filters need not reproduce.
std::string ResolveDxfIds(const std::string& xml, const Workbook& wb) {
  static const std::regex kDxfId("dxfId=\"(\\d+)\"");
  std::string out;
  auto cursor = xml.cbegin();
  for (std::sregex_iterator it(xml.begin(), xml.end(), kDxfId), end; it != end; ++it) {
    out.append(cursor, (*it)[0].first);
    const std::size_t index = std::stoul((*it)[1].str());
    out += "dxf=\"" +
           (index < wb.styles().dxfs.size() ? io::dxf_body_fragment(wb.styles().dxfs[index]) : std::string("?")) + "\"";
    cursor = (*it)[0].second;
  }
  out.append(cursor, xml.cend());
  return out;
}

std::vector<std::string> WorksheetAutoFilters(const std::vector<std::uint8_t>& package) {
  const Workbook wb = Load(package);
  io::ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(io::ByteSpan{package.data(), package.size()})));
  std::vector<std::string> out;
  for (const std::string& name : zip.list_entries()) {
    if (name.rfind("xl/worksheets/sheet", 0) != 0) {
      continue;
    }
    auto bytes = zip.read_entry(name);
    EXPECT_TRUE(static_cast<bool>(bytes));
    const std::string xml(bytes.value().begin(), bytes.value().end());
    const std::size_t begin = xml.find("<autoFilter");
    if (begin == std::string::npos) {
      continue;
    }
    const std::size_t tag_end = xml.find('>', begin);
    const std::size_t end = xml[tag_end - 1U] == '/'
                                ? tag_end + 1U
                                : xml.find("</autoFilter>", begin) + std::string("</autoFilter>").size();
    out.push_back(ResolveDxfIds(xml.substr(begin, end - begin), wb));
  }
  std::sort(out.begin(), out.end());
  return out;
}

std::vector<std::string> ModelAutoFilters(const Workbook& wb) {
  std::vector<std::string> out;
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    if (wb.sheet(i).has_auto_filter()) {
      out.push_back(ResolveDxfIds(io::auto_filter_xml(wb.sheet(i).auto_filter()), wb));
    }
  }
  std::sort(out.begin(), out.end());
  return out;
}

const AutoFilter& SheetFilter(const Workbook& wb, std::string_view sheet_name) {
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    if (wb.sheet(i).name() == sheet_name && wb.sheet(i).auto_filter() != nullptr) {
      return *wb.sheet(i).auto_filter();
    }
  }
  ADD_FAILURE() << "no AutoFilter on sheet " << sheet_name;
  static const AutoFilter kEmpty;
  return kEmpty;
}

/// `B2:E12; colId 2: 2` — the shape of the expectation table.
std::string Describe(const AutoFilter* filter) {
  if (filter == nullptr) {
    return "none";
  }
  std::string out;
  append_a1_rectangle(out, filter->range);
  for (const FilterColumn& col : filter->columns) {
    out += "; colId " + std::to_string(col.col_id) + ":";
    for (const std::string& value : col.values.values) {
      out += " " + value;
    }
  }
  return out;
}

Workbook NewWorkbook() {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  return wb;
}

Workbook ProbeWorkbook() {
  Workbook wb = NewWorkbook();
  wb.sheet(0).set_auto_filter(io::auto_filter_from_xml(kProbeFilter));
  return wb;
}

Workbook ProbeTableWorkbook() {
  Workbook wb = NewWorkbook();
  TableMetadata table;
  table.id = 1;
  table.name = "Table1";
  table.display_name = "Table1";
  table.ref = "B2:F12";
  table.sheet_index = 0;
  for (std::uint32_t i = 1; i <= 5; ++i) {
    table.columns.emplace_back(i, "c" + std::to_string(i), "", "", "");
  }
  table.auto_filter_xml.set(io::auto_filter_from_xml(kProbeFilter));
  wb.mutable_tables().push_back(std::move(table));
  return wb;
}

const DefinedName* FilterDatabaseName(const Workbook& wb, std::int32_t sheet) {
  for (const DefinedName& name : wb.defined_names()) {
    if (name.name == kFilterDatabase && name.local_sheet_id == sheet) {
      return &name;
    }
  }
  return nullptr;
}

TEST(AutoFilterModel, DomReaderMatchesStringReaderWithRetainedExtensionNodes) {
  const char* fragments[] = {
      "<autoFilter ref=\"A1:A3\"><filterColumn colId=\"0\"><filters><filter val=\"x\"/>"
      "</filters></filterColumn></autoFilter>",
      "<autoFilter ref=\"A1:A3\"><!--top--><extLst><ext uri=\"urn:x\"><!--nested-->"
      "<?probe x?><x> </x></ext></extLst></autoFilter>",
      "<autoFilter ref=\"A1:A3\"><extLst><ext uri=\"urn:x\"><x> </x></ext></extLst></autoFilter>",
      "<autoFilter ref=\"A1:A3\"><!--keep--><unsupported/></autoFilter>", "<wrong ref=\"A1:A3\"/>"};
  for (const char* fragment : fragments) {
    SCOPED_TRACE(fragment);
    pugi::xml_document doc;
    ASSERT_TRUE(doc.load_string(
        fragment, pugi::parse_default | pugi::parse_comments | pugi::parse_pi | pugi::parse_ws_pcdata_single));
    const std::string raw = io::raw_xml(doc.first_child());
    const AutoFilter from_string = io::auto_filter_from_xml(raw);
    const AutoFilter from_node = io::auto_filter_from_node(doc.first_child());
    EXPECT_EQ(from_node.is_opaque(), from_string.is_opaque());
    EXPECT_EQ(io::serialize_auto_filter(from_node), io::serialize_auto_filter(from_string));
    if (from_node.is_opaque()) {
      EXPECT_EQ(from_node.opaque_xml, raw);
    }
  }
}

TEST(AutoFilterModel, StringReaderStillRequiresOneWellFormedRoot) {
  EXPECT_FALSE(io::parse_auto_filter_xml("<autoFilter ref=\"A1:A3\"/><extra/>"));
  EXPECT_FALSE(io::parse_auto_filter_xml("<autoFilter"));
  EXPECT_FALSE(io::parse_auto_filter_xml(""));
}

TEST(AutoFilterModel, EveryFixtureKindRoundTrips) {
  const std::vector<std::uint8_t> fixture = FixtureBytes();
  const std::vector<std::string> written = WorksheetAutoFilters(fixture);
  ASSERT_EQ(written.size(), 60U);
  const Workbook wb = Load(fixture);
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    if (const AutoFilter* filter = wb.sheet(i).auto_filter()) {
      EXPECT_FALSE(filter->is_opaque()) << wb.sheet(i).name();
    }
  }
  EXPECT_EQ(ModelAutoFilters(wb), written);

  const std::vector<std::uint8_t> saved = Save(wb);
  EXPECT_EQ(WorksheetAutoFilters(saved), written);
  EXPECT_EQ(ModelAutoFilters(Load(saved)), written);
}

TEST(AutoFilterModel, FixtureKindsParseIntoTypedCriteria) {
  const Workbook wb = Load(FixtureBytes());

  const FilterColumn& values = SheetFilter(wb, "val_multi_a_c").columns.at(0);
  EXPECT_EQ(values.kind, FilterKind::kValues);
  EXPECT_EQ(values.values.values, (std::vector<std::string>{"a", "ab"}));
  EXPECT_TRUE(SheetFilter(wb, "val_blank_eq").columns.at(0).values.blank);

  const FilterColumn& custom = SheetFilter(wb, "cus_and_gt2_lt5").columns.at(0);
  ASSERT_EQ(custom.kind, FilterKind::kCustom);
  EXPECT_TRUE(custom.custom.and_join);
  ASSERT_EQ(custom.custom.filters.size(), 2U);
  EXPECT_EQ(custom.custom.filters[0].op, FilterOperator::kGreaterThan);
  EXPECT_EQ(custom.custom.filters[0].val, "2");
  EXPECT_EQ(custom.custom.filters[1].op, FilterOperator::kLessThan);
  EXPECT_EQ(SheetFilter(wb, "cus_ne_x").columns.at(0).custom.filters.at(0).op, FilterOperator::kNotEqual);

  const FilterColumn& bottom = SheetFilter(wb, "bottom_pct_10_n15").columns.at(0);
  ASSERT_EQ(bottom.kind, FilterKind::kTop10);
  EXPECT_FALSE(bottom.top10.top);
  EXPECT_TRUE(bottom.top10.percent);
  EXPECT_EQ(bottom.top10.val, 10.0);
  EXPECT_EQ(bottom.top10.filter_val, -1.0);

  const FilterColumn& week = SheetFilter(wb, "dyn_thisWeek").columns.at(0);
  ASSERT_EQ(week.kind, FilterKind::kDynamic);
  EXPECT_EQ(week.dynamic.type, DynamicFilterType::kThisWeek);
  EXPECT_EQ(week.dynamic.val, 46299.0);
  EXPECT_EQ(week.dynamic.max_val, 46306.0);
  EXPECT_EQ(SheetFilter(wb, "dyn_Oct").columns.at(0).dynamic.type, DynamicFilterType::kM10);
  EXPECT_FALSE(SheetFilter(wb, "dyn_Q4").columns.at(0).dynamic.val.has_value());

  const FilterColumn& hour = SheetFilter(wb, "dgi_hour_2025_03_03_12").columns.at(0);
  ASSERT_EQ(hour.kind, FilterKind::kValues);
  ASSERT_EQ(hour.values.date_groups.size(), 1U);
  EXPECT_EQ(hour.values.date_groups[0].year, 2025U);
  EXPECT_EQ(hour.values.date_groups[0].month, 3U);
  EXPECT_EQ(hour.values.date_groups[0].day, 3U);
  EXPECT_EQ(hour.values.date_groups[0].hour, 12U);
  EXPECT_EQ(hour.values.date_groups[0].grouping, DateTimeGrouping::kHour);
  EXPECT_TRUE(hour.ext_xml.empty());

  const FilterColumn& font = SheetFilter(wb, "col_font_red").columns.at(0);
  ASSERT_EQ(font.kind, FilterKind::kColor);
  EXPECT_EQ(font.color.dxf_id, 1U);
  EXPECT_FALSE(font.color.cell_color);
  EXPECT_TRUE(SheetFilter(wb, "col_cell_yellow").columns.at(0).color.cell_color);

  // Excel-saved filters carry `xr:uid`, retained as an unmodelled attribute.
  ASSERT_EQ(SheetFilter(wb, "top_items_1").extra_attrs.size(), 1U);
  EXPECT_EQ(SheetFilter(wb, "top_items_1").extra_attrs[0].first, "xr:uid");
}

TEST(AutoFilterModel, ColIdShiftsOnColumnInsert) {
  struct Case {
    std::uint32_t col;
    const char* expected;
  };
  // O5a sheet_insert_col_* rows.
  const Case cases[] = {
      {0U, "C2:G12; colId 1: 1; colId 3: 2"},  // A, outside left
      {1U, "C2:G12; colId 1: 1; colId 3: 2"},  // B, left edge
      {2U, "B2:G12; colId 2: 1; colId 4: 2"},  // C, inside
      {4U, "B2:G12; colId 1: 1; colId 4: 2"},  // E, between filters
      {6U, "B2:F12; colId 1: 1; colId 3: 2"},  // G, outside right
  };
  for (const Case& c : cases) {
    Workbook wb = ProbeWorkbook();
    ASSERT_TRUE(static_cast<bool>(wb.insert_cols(0, c.col, 1U)));
    EXPECT_EQ(Describe(wb.sheet(0).auto_filter()), c.expected) << "insert at column " << c.col;
  }
}

TEST(AutoFilterModel, LargeColumnInsertDropsFiltersShiftedOffGrid) {
  for (const std::uint32_t count : {UINT32_MAX, UINT32_MAX - 1U}) {
    Workbook sheet_filter = ProbeWorkbook();
    ASSERT_TRUE(static_cast<bool>(sheet_filter.insert_cols(0, 2U, count)));
    EXPECT_EQ(Describe(sheet_filter.sheet(0).auto_filter()), "B2:XFD12");

    // A table would be pushed off the sheet, so the insert is refused.
    Workbook table_filter = ProbeTableWorkbook();
    const auto refused = table_filter.insert_cols(0, 2U, count);
    ASSERT_FALSE(static_cast<bool>(refused));
    EXPECT_EQ(refused.error().code, FormulonErrorCode::kPreconditionFailed);
    EXPECT_EQ(Describe(table_filter.tables()[0].auto_filter_xml.get()), "B2:F12; colId 1: 1; colId 3: 2");
  }
}

TEST(AutoFilterModel, ColumnInsertAtLastValidFilterIdKeepsThatCriterion) {
  // The c2 filter lands in XFD while the c4 filter moves just beyond the grid.
  constexpr std::uint32_t count = Sheet::kMaxCols - 3U;

  Workbook sheet_filter = ProbeWorkbook();
  ASSERT_TRUE(static_cast<bool>(sheet_filter.insert_cols(0, 2U, count)));
  EXPECT_EQ(Describe(sheet_filter.sheet(0).auto_filter()), "B2:XFD12; colId 16382: 1");

  Workbook table_filter = ProbeTableWorkbook();
  const auto refused = table_filter.insert_cols(0, 2U, count);
  ASSERT_FALSE(static_cast<bool>(refused));
  EXPECT_EQ(refused.error().code, FormulonErrorCode::kPreconditionFailed);
  EXPECT_EQ(table_filter.tables()[0].ref, "B2:F12");
}

TEST(AutoFilterModel, ColumnDeleteRemovesCriterionAndRenumbers) {
  struct Case {
    std::uint32_t col;
    std::uint32_t count;
    const char* expected;
  };
  // O5a sheet_delete_col_* rows.
  const Case cases[] = {
      {1U, 1U, "B2:E12; colId 0: 1; colId 2: 2"},  // B, first
      {2U, 1U, "B2:E12; colId 2: 2"},              // C, filtered c2
      {3U, 1U, "B2:E12; colId 1: 1; colId 2: 2"},  // D, unfiltered
      {4U, 1U, "B2:E12; colId 1: 1"},              // E, filtered c4
      {5U, 1U, "B2:E12; colId 1: 1; colId 3: 2"},  // F, last
      {2U, 2U, "B2:D12; colId 1: 2"},              // C:D
  };
  for (const Case& c : cases) {
    Workbook wb = ProbeWorkbook();
    ASSERT_TRUE(static_cast<bool>(wb.delete_cols(0, c.col, c.count)));
    EXPECT_EQ(Describe(wb.sheet(0).auto_filter()), c.expected) << "delete at column " << c.col;
  }
}

TEST(AutoFilterModel, RowEditsMoveTheSheetFilter) {
  struct Case {
    bool is_delete;
    std::uint32_t row;
    const char* expected;
  };
  // O5a sheet_*_row_* rows (0-based row indices).
  const Case cases[] = {
      {true, 1U, "none"},                             // header row
      {true, 11U, "B2:F11; colId 1: 1; colId 3: 2"},  // last body row
      {true, 0U, "B1:F11; colId 1: 1; colId 3: 2"},   // above the range
      {true, 4U, "B2:F11; colId 1: 1; colId 3: 2"},   // in the body
      {false, 1U, "B3:F13; colId 1: 1; colId 3: 2"},  // above the header
      {false, 4U, "B2:F13; colId 1: 1; colId 3: 2"},  // in the body
  };
  for (const Case& c : cases) {
    Workbook wb = ProbeWorkbook();
    ASSERT_TRUE(static_cast<bool>(c.is_delete ? wb.delete_rows(0, c.row, 1U) : wb.insert_rows(0, c.row, 1U)));
    EXPECT_EQ(Describe(wb.sheet(0).auto_filter()), c.expected) << (c.is_delete ? "delete" : "insert") << c.row;
  }
}

TEST(AutoFilterModel, HeaderRowDeleteRemovesFilterDatabaseName) {
  Workbook wb = NewWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.set_sheet_auto_filter_xml(0, kProbeFilter)));
  ASSERT_NE(FilterDatabaseName(wb, 0), nullptr);
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, 1U, 1U)));
  EXPECT_FALSE(wb.sheet(0).has_auto_filter());
  EXPECT_EQ(FilterDatabaseName(wb, 0), nullptr);
}

TEST(AutoFilterModel, TableFilterFollowsRowDelete) {
  // O5a tbl_delete_row_in_body: table and filter shrink, colIds stay.
  Workbook wb = ProbeTableWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0, 4U, 1U)));
  EXPECT_EQ(wb.tables()[0].ref, "B2:F11");
  EXPECT_EQ(Describe(wb.tables()[0].auto_filter_xml.get()), "B2:F11; colId 1: 1; colId 3: 2");

  // O5a tbl_delete_col_C_filtered(c2).
  Workbook cols = ProbeTableWorkbook();
  ASSERT_TRUE(static_cast<bool>(cols.delete_cols(0, 2U, 1U)));
  EXPECT_EQ(Describe(cols.tables()[0].auto_filter_xml.get()), "B2:E12; colId 2: 2");

  // O5a tbl_insert_col_at_C_inside.
  Workbook inserted = ProbeTableWorkbook();
  ASSERT_TRUE(static_cast<bool>(inserted.insert_cols(0, 2U, 1U)));
  EXPECT_EQ(Describe(inserted.tables()[0].auto_filter_xml.get()), "B2:G12; colId 2: 1; colId 4: 2");

  // A row deleted above the table moves the table and its filter up.
  Workbook above = ProbeTableWorkbook();
  ASSERT_TRUE(static_cast<bool>(above.delete_rows(0, 0U, 1U)));
  EXPECT_EQ(above.tables()[0].ref, "B1:F11");
  EXPECT_EQ(Describe(above.tables()[0].auto_filter_xml.get()), "B1:F11; colId 1: 1; colId 3: 2");
  EXPECT_TRUE(above.defined_names().empty());

  // Deleting the header row alone is refused, and the filter stays as it was.
  Workbook header = ProbeTableWorkbook();
  const auto refused = header.delete_rows(0, 1U, 1U);
  ASSERT_FALSE(refused.has_value());
  EXPECT_EQ(refused.error().code, FormulonErrorCode::kPreconditionFailed);
  EXPECT_EQ(header.tables()[0].ref, "B2:F12");
  EXPECT_EQ(Describe(header.tables()[0].auto_filter_xml.get()), "B2:F12; colId 1: 1; colId 3: 2");
}

TEST(AutoFilterModel, OpaqueFragmentSurvives) {
  const std::string unknown_type =
      "<autoFilter ref=\"A1:B5\"><filterColumn colId=\"0\"><dynamicFilter type=\"fortnight\"/></filterColumn>"
      "</autoFilter>";
  const std::string qualified_ref = "<autoFilter ref=\"Sheet1!D6:E7\"/>";
  for (const std::string& xml : {unknown_type, qualified_ref}) {
    EXPECT_EQ(io::parse_auto_filter_xml(xml).error().code, FormulonErrorCode::kAutoFilterInvalid) << xml;
    Workbook wb = NewWorkbook();
    ASSERT_TRUE(static_cast<bool>(wb.set_sheet_auto_filter_xml(0, xml)));
    ASSERT_NE(wb.sheet(0).auto_filter(), nullptr);
    EXPECT_TRUE(wb.sheet(0).auto_filter()->is_opaque());
    EXPECT_EQ(io::auto_filter_xml(wb.sheet(0).auto_filter()), xml);
    EXPECT_EQ(FilterDatabaseName(wb, 0), nullptr);

    ASSERT_TRUE(static_cast<bool>(wb.insert_cols(0, 0U, 1U)));
    EXPECT_EQ(io::auto_filter_xml(wb.sheet(0).auto_filter()), xml);
    EXPECT_EQ(io::auto_filter_xml(Load(Save(wb)).sheet(0).auto_filter()), xml);

    const auto typed = wb.set_sheet_auto_filter(0, *wb.sheet(0).auto_filter());
    ASSERT_FALSE(static_cast<bool>(typed));
    EXPECT_EQ(typed.error().code, FormulonErrorCode::kAutoFilterInvalid);
  }
}

TEST(AutoFilterModel, UnknownColumnContentIsRetainedTyped) {
  const std::string xml =
      "<autoFilter ref=\"A1:C9\" xr:uid=\"{00000000-0000-0000-0000-000000000001}\">"
      "<filterColumn colId=\"2\" hiddenButton=\"1\" x:future=\"7\"><filters><filter val=\"x\"/></filters>"
      "<futureChild a=\"1\"/></filterColumn></autoFilter>";
  auto parsed = io::parse_auto_filter_xml(xml);
  ASSERT_TRUE(static_cast<bool>(parsed)) << parsed.error().message();
  const FilterColumn& col = parsed.value().columns.at(0);
  EXPECT_TRUE(col.hidden_button);
  ASSERT_EQ(col.extra_attrs.size(), 1U);
  EXPECT_EQ(col.extra_attrs[0].first, "x:future");
  EXPECT_EQ(col.extra_xml, "<futureChild a=\"1\"/>");
  EXPECT_EQ(io::serialize_auto_filter(parsed.value()), xml);
}

TEST(AutoFilterModel, ExtLstRoundTrips) {
  // Date groups lift out of the richdata2 extension; another extension in
  // the same column and the AutoFilter's own extLst stay verbatim.
  const std::string xml =
      "<autoFilter ref=\"A1:A10\"><filterColumn colId=\"0\"><extLst>"
      "<ext uri=\"{1AD28BCE-077C-4C59-8B6E-1921CE8616D4}\" "
      "xmlns:xlrd2=\"http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2\"><xlrd2:filterColumn>"
      "<xlrd2:filters><xlrd2:dateGroupItem year=\"2025\" month=\"3\" dateTimeGrouping=\"month\"/></xlrd2:filters>"
      "</xlrd2:filterColumn></ext><ext uri=\"{00000000-0000-0000-0000-00000000FFFF}\"><y:other/></ext></extLst>"
      "</filterColumn><extLst><ext uri=\"{00000000-0000-0000-0000-00000000EEEE}\"/></extLst></autoFilter>";
  auto parsed = io::parse_auto_filter_xml(xml);
  ASSERT_TRUE(static_cast<bool>(parsed)) << parsed.error().message();
  const FilterColumn& col = parsed.value().columns.at(0);
  ASSERT_EQ(col.kind, FilterKind::kValues);
  ASSERT_EQ(col.values.date_groups.size(), 1U);
  EXPECT_EQ(col.values.date_groups[0].year, 2025U);
  EXPECT_EQ(col.values.date_groups[0].month, 3U);
  EXPECT_EQ(col.values.date_groups[0].grouping, DateTimeGrouping::kMonth);
  EXPECT_EQ(col.ext_xml, "<ext uri=\"{00000000-0000-0000-0000-00000000FFFF}\"><y:other/></ext>");
  EXPECT_EQ(parsed.value().ext_lst_xml, "<extLst><ext uri=\"{00000000-0000-0000-0000-00000000EEEE}\"/></extLst>");
  EXPECT_EQ(io::serialize_auto_filter(parsed.value()), xml);

  EXPECT_FALSE(col.values.plain_date_groups);

  // A plain `<filters><dateGroupItem>` is written back plain, as Excel keeps it.
  const std::string plain =
      "<autoFilter ref=\"A1:A10\"><filterColumn colId=\"0\"><filters>"
      "<dateGroupItem year=\"2024\" dateTimeGrouping=\"year\"/></filters></filterColumn></autoFilter>";
  auto legacy = io::parse_auto_filter_xml(plain);
  ASSERT_TRUE(static_cast<bool>(legacy));
  EXPECT_TRUE(legacy.value().columns.at(0).values.plain_date_groups);
  EXPECT_EQ(io::serialize_auto_filter(legacy.value()), plain);
}

TEST(AutoFilterModel, SortStateRoundTripsAndMoves) {
  const std::string xml =
      "<autoFilter ref=\"A1:C9\"><sortState caseSensitive=\"1\" ref=\"A2:C9\">"
      "<sortCondition descending=\"1\" ref=\"B2:B9\"/><sortCondition sortBy=\"icon\" ref=\"C2:C9\" "
      "iconSet=\"3Flags\" iconId=\"2\"/></sortState></autoFilter>";
  auto parsed = io::parse_auto_filter_xml(xml);
  ASSERT_TRUE(static_cast<bool>(parsed)) << parsed.error().message();
  ASSERT_TRUE(parsed.value().sort.has_value());
  EXPECT_EQ(parsed.value().sort->conditions.at(1).icon_set, cf::IconSetName::Three_Flags);
  EXPECT_EQ(io::serialize_auto_filter(parsed.value()), xml);

  AutoFilter shifted = parsed.value();
  ASSERT_TRUE(shift_auto_filter(shifted, 1U, 1U, /*is_delete=*/true, /*row_axis=*/false,
                                /*header_delete_removes=*/true));
  EXPECT_EQ(io::serialize_auto_filter(shifted),
            "<autoFilter ref=\"A1:B9\"><sortState caseSensitive=\"1\" ref=\"A2:B9\">"
            "<sortCondition sortBy=\"icon\" ref=\"B2:B9\" iconSet=\"3Flags\" iconId=\"2\"/></sortState></autoFilter>");
}

TEST(AutoFilterModel, FilterDatabaseNameCreatedAndRemoved) {
  Workbook wb = NewWorkbook();
  const std::size_t quoted = wb.add_sheet("My Data");
  ASSERT_TRUE(static_cast<bool>(wb.set_sheet_auto_filter_xml(0, kProbeFilter)));
  const DefinedName* name = FilterDatabaseName(wb, 0);
  ASSERT_NE(name, nullptr);
  EXPECT_TRUE(name->hidden);
  EXPECT_EQ(name->formula, "Sheet1!$B$2:$F$12");

  auto narrowed = io::parse_auto_filter_xml("<autoFilter ref=\"A1:A16\"/>");
  ASSERT_TRUE(static_cast<bool>(narrowed));
  ASSERT_TRUE(static_cast<bool>(wb.set_sheet_auto_filter(quoted, narrowed.value())));
  ASSERT_NE(FilterDatabaseName(wb, static_cast<std::int32_t>(quoted)), nullptr);
  EXPECT_EQ(FilterDatabaseName(wb, static_cast<std::int32_t>(quoted))->formula, "'My Data'!$A$1:$A$16");
  ASSERT_TRUE(static_cast<bool>(wb.set_sheet_auto_filter(0, narrowed.value())));
  EXPECT_EQ(FilterDatabaseName(wb, 0)->formula, "Sheet1!$A$1:$A$16");
  EXPECT_EQ(wb.defined_names().size(), 2U);

  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet_auto_filter(0)));
  EXPECT_FALSE(wb.sheet(0).has_auto_filter());
  EXPECT_EQ(FilterDatabaseName(wb, 0), nullptr);
  ASSERT_TRUE(static_cast<bool>(wb.set_sheet_auto_filter_xml(quoted, "")));
  EXPECT_TRUE(wb.defined_names().empty());

  // Tables carry no `_FilterDatabase` name.
  Workbook tables = ProbeTableWorkbook();
  auto probe = io::parse_auto_filter_xml(kProbeFilter);
  ASSERT_TRUE(static_cast<bool>(tables.set_table_auto_filter(0, probe.value())));
  EXPECT_TRUE(tables.defined_names().empty());
}

TEST(AutoFilterModel, SetDefinedNameHiddenTogglesTheFlag) {
  Workbook wb = NewWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("Data", "Sheet1!$A$1", 0)));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_hidden("data", 0, true)));
  EXPECT_TRUE(wb.defined_names()[0].hidden);
  const auto missing = wb.set_defined_name_hidden("Data", -1, true);
  ASSERT_FALSE(static_cast<bool>(missing));
  EXPECT_EQ(missing.error().code, FormulonErrorCode::kInvalidArgument);
}

TEST(AutoFilterModel, ValidationRejectsMalformedModels) {
  auto base = io::parse_auto_filter_xml(kProbeFilter);
  ASSERT_TRUE(static_cast<bool>(base));
  EXPECT_TRUE(static_cast<bool>(validate_auto_filter(base.value())));

  AutoFilter outside = base.value();
  outside.columns[1].col_id = 5U;  // B..F is five columns wide.
  AutoFilter unordered = base.value();
  std::swap(unordered.columns[0], unordered.columns[1]);
  AutoFilter empty_custom = base.value();
  empty_custom.columns[0].kind = FilterKind::kCustom;
  for (const AutoFilter& bad : {outside, unordered, empty_custom}) {
    Workbook wb = NewWorkbook();
    const auto result = wb.set_sheet_auto_filter(0, bad);
    ASSERT_FALSE(static_cast<bool>(result));
    EXPECT_EQ(result.error().code, FormulonErrorCode::kAutoFilterInvalid);
    EXPECT_FALSE(wb.sheet(0).has_auto_filter());
  }
}

TEST(AutoFilterModel, AnEmptyValueBesideRichDateGroupsIsRefusedAtEntryAndKeptOnLoad) {
  // Excel refuses to open a rich-data date-group column that also lists an empty text value.
  const std::string xml =
      "<autoFilter ref=\"A1:A10\"><filterColumn colId=\"0\"><extLst>"
      "<ext uri=\"{1AD28BCE-077C-4C59-8B6E-1921CE8616D4}\" "
      "xmlns:xlrd2=\"http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2\"><xlrd2:filterColumn>"
      "<xlrd2:filters><xlrd2:filter val=\"\"/><xlrd2:dateGroupItem year=\"2024\" dateTimeGrouping=\"year\"/>"
      "</xlrd2:filters></xlrd2:filterColumn></ext></extLst></filterColumn></autoFilter>";
  auto loaded = io::parse_auto_filter_xml(xml);
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  const AutoFilter& refused = loaded.value();
  ASSERT_EQ(refused.columns.at(0).values.values, std::vector<std::string>{""});
  EXPECT_TRUE(static_cast<bool>(validate_auto_filter(refused)));
  EXPECT_FALSE(static_cast<bool>(validate_auto_filter_entry(refused)));

  Workbook wb = NewWorkbook();
  const auto set = wb.set_sheet_auto_filter(0, refused);
  ASSERT_FALSE(static_cast<bool>(set));
  EXPECT_EQ(set.error().code, FormulonErrorCode::kAutoFilterInvalid);
  EXPECT_FALSE(wb.sheet(0).has_auto_filter());
  ASSERT_TRUE(static_cast<bool>(wb.set_sheet_auto_filter_xml(0, xml)));
  ASSERT_NE(wb.sheet(0).auto_filter(), nullptr);
  EXPECT_EQ(wb.sheet(0).auto_filter()->columns.at(0).values.values, std::vector<std::string>{""});

  AutoFilter text = refused;
  text.columns[0].values.values = {"x"};
  AutoFilter plain = refused;
  plain.columns[0].values.plain_date_groups = true;
  AutoFilter no_groups = refused;
  no_groups.columns[0].values.date_groups.clear();
  for (const AutoFilter& accepted : {text, plain, no_groups}) {
    EXPECT_TRUE(static_cast<bool>(validate_auto_filter_entry(accepted)));
  }
}

TEST(AutoFilterModel, DateGroupItemLoadsExactlyWhenItsStatedFieldsAreInRange) {
  struct Case {
    const char* attrs;
    bool loads;
  };
  const Case kCases[] = {
      {"year=\"0\" dateTimeGrouping=\"year\"", true},
      {"year=\"32767\" dateTimeGrouping=\"year\"", true},
      {"year=\"32768\" dateTimeGrouping=\"year\"", false},
      {"year=\"65536\" dateTimeGrouping=\"year\"", false},
      {"year=\"-1\" dateTimeGrouping=\"year\"", false},
      {"month=\"3\" dateTimeGrouping=\"month\"", false},
      {"year=\"2026\" month=\"0\" dateTimeGrouping=\"month\"", false},
      {"year=\"2026\" month=\"13\" dateTimeGrouping=\"month\"", false},
      {"year=\"2026\" month=\"2\" day=\"30\" dateTimeGrouping=\"day\"", true},
      {"year=\"2026\" month=\"1\" day=\"0\" dateTimeGrouping=\"day\"", false},
      {"year=\"2026\" month=\"1\" day=\"32\" dateTimeGrouping=\"day\"", false},
      {"year=\"2026\" month=\"1\" day=\"1\" hour=\"24\" dateTimeGrouping=\"hour\"", false},
      {"year=\"2026\" month=\"1\" day=\"1\" hour=\"0\" minute=\"60\" dateTimeGrouping=\"minute\"", false},
      {"year=\"2026\" month=\"1\" day=\"1\" hour=\"0\" minute=\"0\" second=\"60\" dateTimeGrouping=\"second\"", false},
      {"year=\"2026\" month=\"13\" dateTimeGrouping=\"year\"", true},
      {"year=\"2026\" month=\"5\" day=\"10\" dateTimeGrouping=\"year\"", true},
      {"year=\"2026\" month=\"65536\" dateTimeGrouping=\"year\"", false},
      {"year=\"2026\" day=\"4294967296\" dateTimeGrouping=\"year\"", false},
  };
  for (const Case& c : kCases) {
    const std::string xml =
        std::string("<autoFilter ref=\"A1:A5\"><filterColumn colId=\"0\"><filters><dateGroupItem ") + c.attrs +
        "/></filters></filterColumn></autoFilter>";
    EXPECT_EQ(static_cast<bool>(io::parse_auto_filter_xml(xml)), c.loads) << xml;
  }
}

// Excel refuses to open a book whose dateGroupItem has no year; the reader keeps such a filter as read.
TEST(AutoFilterModel, DateGroupItemWithoutAYearStaysOpaque) {
  for (const char* attrs : {"dateTimeGrouping=\"year\"", "month=\"3\" dateTimeGrouping=\"month\"",
                            "month=\"3\" day=\"9\" dateTimeGrouping=\"day\""}) {
    const std::string xml =
        std::string("<autoFilter ref=\"A1:A5\"><filterColumn colId=\"0\"><filters><dateGroupItem ") + attrs +
        "/></filters></filterColumn></autoFilter>";
    Workbook wb = NewWorkbook();
    ASSERT_TRUE(static_cast<bool>(wb.set_sheet_auto_filter_xml(0, xml))) << xml;
    ASSERT_NE(wb.sheet(0).auto_filter(), nullptr);
    EXPECT_TRUE(wb.sheet(0).auto_filter()->is_opaque()) << xml;
    const Workbook loaded = Load(Save(wb));
    ASSERT_NE(loaded.sheet(0).auto_filter(), nullptr);
    EXPECT_TRUE(loaded.sheet(0).auto_filter()->is_opaque()) << xml;
    EXPECT_EQ(io::auto_filter_xml(loaded.sheet(0).auto_filter()), xml);
  }
}

TEST(AutoFilterModel, DateGroupItemFillsAFieldMissingWithinItsGrouping) {
  const auto parsed = io::parse_auto_filter_xml(
      "<autoFilter ref=\"A1:A5\"><filterColumn colId=\"0\"><filters>"
      "<dateGroupItem year=\"2026\" dateTimeGrouping=\"month\"/>"
      "<dateGroupItem year=\"2026\" month=\"4\" dateTimeGrouping=\"day\"/>"
      "<dateGroupItem year=\"2026\" month=\"4\" day=\"9\" dateTimeGrouping=\"second\"/>"
      "</filters></filterColumn></autoFilter>");
  ASSERT_TRUE(static_cast<bool>(parsed)) << parsed.error().message();
  const std::vector<DateGroupItem>& groups = parsed.value().columns.at(0).values.date_groups;
  ASSERT_EQ(groups.size(), 3U);
  EXPECT_EQ(groups[0].month, 1U);
  EXPECT_EQ(groups[1].day, 1U);
  EXPECT_EQ(std::make_tuple(groups[2].hour, groups[2].minute, groups[2].second), std::make_tuple(0, 0, 0));
  // The filled fields are written as stated ones, as Excel does.
  const std::string written = io::serialize_auto_filter(parsed.value());
  EXPECT_NE(written.find("<dateGroupItem year=\"2026\" month=\"1\" dateTimeGrouping=\"month\"/>"), std::string::npos)
      << written;
}

TEST(AutoFilterModel, ChangesDirtySubtotalDependents) {
  Workbook wb = NewWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0U, 0U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0U, 2U, "=SUBTOTAL(9,A1:A3)")));
  const auto evaluated = [&wb]() {
    auto stats = wb.recalc(eval::default_registry());
    EXPECT_TRUE(static_cast<bool>(stats));
    return stats ? stats.value().cells_evaluated : 0U;
  };
  evaluated();
  ASSERT_EQ(evaluated(), 0U);

  auto probe = io::parse_auto_filter_xml(kProbeFilter);
  ASSERT_TRUE(static_cast<bool>(wb.set_sheet_auto_filter(0, probe.value())));
  EXPECT_EQ(evaluated(), 1U) << "set";
  ASSERT_TRUE(static_cast<bool>(wb.set_sheet_auto_filter_xml(0, kProbeFilter)));
  EXPECT_EQ(evaluated(), 1U) << "xml view";
  ASSERT_TRUE(static_cast<bool>(wb.delete_cols(0, 3U, 1U)));
  EXPECT_GE(evaluated(), 1U) << "structural edit";
  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet_auto_filter(0)));
  EXPECT_EQ(evaluated(), 1U) << "remove";

  TableMetadata table;
  table.name = "T";
  table.display_name = "T";
  table.ref = "E1:F4";
  wb.mutable_tables().push_back(std::move(table));
  ASSERT_TRUE(static_cast<bool>(wb.set_table_auto_filter(0, probe.value())));
  EXPECT_EQ(evaluated(), 1U) << "table set";
  ASSERT_TRUE(static_cast<bool>(wb.remove_table_auto_filter(0)));
  EXPECT_EQ(evaluated(), 1U) << "table remove";
}

TEST(AutoFilterModel, XlsbSaveWritesTheFilterAndReportsWhatItCannotHold) {
  Workbook wb = NewWorkbook();
  auto probe = io::parse_auto_filter_xml(kProbeFilter);
  ASSERT_TRUE(static_cast<bool>(wb.set_sheet_auto_filter(0, probe.value())));
  auto written = io::xlsb::write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  EXPECT_EQ(written.value().diagnostics.deferred_feature_count, 0U);

  // A top-ten criterion Excel has not applied carries no threshold, which the record cannot leave out.
  auto unapplied = io::parse_auto_filter_xml(
      "<autoFilter ref=\"B2:F12\"><filterColumn colId=\"1\"><top10 val=\"5\"/></filterColumn></autoFilter>");
  ASSERT_TRUE(static_cast<bool>(unapplied)) << unapplied.error().message();
  ASSERT_TRUE(static_cast<bool>(wb.set_sheet_auto_filter(0, unapplied.value())));
  written = io::xlsb::write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(written)) << written.error().message();
  EXPECT_EQ(written.value().diagnostics.deferred_feature_count, 1U);
}

}  // namespace
}  // namespace formulon
