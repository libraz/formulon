// XLSB writer round-trip tests: layout, hyperlinks, and styles.

#include <array>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <limits>
#include <map>
#include <string>
#include <utility>
#include <vector>

#include "cell.h"
#include "gtest/gtest.h"
#include "io/auto_filter_xml.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/brt_color.h"
#include "io/xlsb/protection_records.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/styles_writer.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "passthrough_part.h"
#include "sheet.h"
#include "styles.h"
#include "support/roundtrip_symmetry.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"
#include "writer_test_helpers.h"
namespace formulon {
namespace io {
namespace xlsb {
namespace {

TEST(XlsbWriter, BrtColorTintEncodesNonFiniteAsNoTint) {
  ColorSpec spec;
  spec.kind = ColorSpec::Kind::kTheme;
  spec.theme = 4U;
  spec.tint = std::numeric_limits<double>::quiet_NaN();
  const auto nan_bytes = encode_brt_color(0xFF000000U, spec);
  EXPECT_EQ(nan_bytes[2], 0U);
  EXPECT_EQ(nan_bytes[3], 0U);

  spec.tint = std::numeric_limits<double>::infinity();
  const auto inf_bytes = encode_brt_color(0xFF000000U, spec);
  EXPECT_EQ(inf_bytes[2], 0xFFU);
  EXPECT_EQ(inf_bytes[3], 0x7FU);
}

TEST(XlsbWriter, SheetVisibilitySurvivesRoundTrip) {
  // A hidden sheet must stay hidden across write -> read. The Sheet model
  // tracks visibility via `view().tab_hidden`, which the writer maps to
  // BrtBundleSh hsState and the reader maps back.
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Visible");
  wb.add_sheet("Hidden");
  wb.sheet(1).mutable_view().tab_hidden = true;

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();

  auto read_or = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();
  const Workbook& rt = read_or.value().workbook;
  ASSERT_EQ(rt.sheet_count(), 2U);
  EXPECT_FALSE(rt.sheet(0).view().tab_hidden);
  EXPECT_TRUE(rt.sheet(1).view().tab_hidden);
}

TEST(XlsbWriter, Date1904SurvivesRoundTrip) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Dates");
  wb.set_date1904(true);

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();

  auto read_or = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();
  EXPECT_TRUE(read_or.value().workbook.date1904());
}

TEST(XlsbWriter, RowAndColumnLayoutSurviveRoundTrip) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Layout"));
  sheet.mutable_layout().columns.push_back(ColumnLayout{1U, 3U, 17.25, true, 2U});
  sheet.mutable_layout().row_overrides.push_back(RowLayout{4U, 28.5, true, 3U, true, true});

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();
  auto read_or = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();
  const SheetLayout& layout = read_or.value().workbook.sheet(0).layout();
  ASSERT_EQ(layout.columns.size(), 1U);
  EXPECT_EQ(layout.columns[0].first, 1U);
  EXPECT_EQ(layout.columns[0].last, 3U);
  EXPECT_EQ(layout.columns[0].width, 17.25);
  EXPECT_TRUE(layout.columns[0].has_width);
  // BrtColInfo always carries ixfe, so XLSB canonicalizes a width-only
  // aggregate span to effective style 0 on read.
  EXPECT_TRUE(layout.columns[0].has_style);
  EXPECT_EQ(layout.columns[0].style_xf, 0U);
  EXPECT_TRUE(layout.columns[0].hidden);
  EXPECT_EQ(layout.columns[0].outline_level, 2U);
  ASSERT_EQ(layout.row_overrides.size(), 1U);
  EXPECT_EQ(layout.row_overrides[0].row, 4U);
  EXPECT_EQ(layout.row_overrides[0].height, 28.5);
  EXPECT_TRUE(layout.row_overrides[0].hidden);
  EXPECT_EQ(layout.row_overrides[0].outline_level, 3U);
}

TEST(XlsbWriter, ZeroHeightVisibleRowsSurviveSaveLoadSave) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("ZeroHeight"));
  sheet.mutable_format_defaults().zero_height = true;
  sheet.set_cell_value(2U, 0U, Value::number(7.0));
  RowLayout visible;
  visible.row = 4U;
  sheet.mutable_layout().row_overrides.push_back(visible);

  const auto find_row = [](const Sheet& candidate, std::uint32_t row) -> const RowLayout* {
    for (const RowLayout& layout : candidate.layout().row_overrides) {
      if (layout.row == row) {
        return &layout;
      }
    }
    return nullptr;
  };
  const auto assert_loaded = [&find_row](const Workbook& candidate) {
    const Sheet& loaded = candidate.sheet(0);
    ASSERT_TRUE(loaded.format_defaults().zero_height);
    // A row with cells but no override inherits the hidden default.
    const RowLayout* stored_row = find_row(loaded, 2U);
    ASSERT_NE(stored_row, nullptr);
    EXPECT_TRUE(stored_row->hidden);
    const RowLayout* explicit_row = find_row(loaded, 4U);
    ASSERT_NE(explicit_row, nullptr);
    EXPECT_FALSE(explicit_row->hidden);
    EXPECT_EQ(find_row(loaded, 5U), nullptr);
  };

  auto first_write = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(first_write)) << first_write.error().message();
  auto first_read = read_xlsb(SpanOf(first_write.value()));
  ASSERT_TRUE(static_cast<bool>(first_read)) << first_read.error().message();
  assert_loaded(first_read.value().workbook);

  auto second_write = write_xlsb(first_read.value().workbook);
  ASSERT_TRUE(static_cast<bool>(second_write)) << second_write.error().message();
  auto second_read = read_xlsb(SpanOf(second_write.value()));
  ASSERT_TRUE(static_cast<bool>(second_read)) << second_read.error().message();
  assert_loaded(second_read.value().workbook);
}

TEST(XlsbWriter, RowStyleFlagCarriesExplicitZeroAndNonZeroStyles) {
  Workbook wb = Workbook::create_empty();
  // A second cell format, so style index 1 names an entry of the table.
  CellXf numbered;
  numbered.num_fmt_id = 1U;
  numbered.apply_number_format = true;
  wb.mutable_styles().cell_xfs.push_back(numbered);
  Sheet& sheet = wb.sheet(wb.add_sheet("RowStyles"));
  RowLayout style_zero;
  style_zero.row = 2U;
  style_zero.has_style = true;
  style_zero.style_xf = 0U;
  RowLayout style_one;
  style_one.row = 3U;
  style_one.has_style = true;
  style_one.style_xf = 1U;
  sheet.mutable_layout().row_overrides = {style_zero, style_one};

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(bytes_or.value()))));
  auto sheet_or = zip.read_entry("xl/worksheets/sheet1.bin");
  ASSERT_TRUE(static_cast<bool>(sheet_or));

  std::map<std::uint32_t, std::pair<std::uint32_t, std::uint8_t>> raw;
  ByteSpan cursor = SpanOf(sheet_or.value());
  while (cursor.size > 0U) {
    auto record_or = read_record(cursor);
    ASSERT_TRUE(static_cast<bool>(record_or));
    if (record_or.value().type != static_cast<std::uint16_t>(XlsbRecordType::BrtRowHdr)) {
      continue;
    }
    ByteSpan payload = record_or.value().payload;
    auto row_or = read_u32(payload);
    auto style_or = read_u32(payload);
    ASSERT_TRUE(row_or && style_or);
    ASSERT_TRUE(read_u16(payload));
    ASSERT_TRUE(read_u8(payload));
    auto flags_or = read_u8(payload);
    ASSERT_TRUE(read_u8(payload));
    ASSERT_TRUE(flags_or);
    raw[row_or.value()] = {style_or.value(), flags_or.value()};
  }
  ASSERT_EQ(raw.size(), 2U);
  EXPECT_EQ(raw.at(2U).first, 0U);
  EXPECT_NE(raw.at(2U).second & 0x40U, 0U);
  EXPECT_EQ(raw.at(3U).first, 1U);
  EXPECT_NE(raw.at(3U).second & 0x40U, 0U);

  auto read_or = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();
  const auto& rows = read_or.value().workbook.sheet(0).layout().row_overrides;
  ASSERT_EQ(rows.size(), 2U);
  EXPECT_TRUE(rows[0].has_style);
  EXPECT_TRUE(rows[1].has_style);
  const auto find_row = [&rows](std::uint32_t row) -> const RowLayout* {
    for (const RowLayout& candidate : rows) {
      if (candidate.row == row) {
        return &candidate;
      }
    }
    return nullptr;
  };
  const RowLayout* loaded_zero = find_row(2U);
  const RowLayout* loaded_one = find_row(3U);
  ASSERT_NE(loaded_zero, nullptr);
  ASSERT_NE(loaded_one, nullptr);
  EXPECT_TRUE(loaded_zero->has_style);
  EXPECT_EQ(loaded_zero->style_xf, 0U);
  EXPECT_TRUE(loaded_one->has_style);
  EXPECT_EQ(loaded_one->style_xf, 1U);
}

TEST(XlsbWriter, MergedRangesSurviveRoundTrip) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Merged"));
  sheet.set_cell_value(0U, 0U, Value::text("title"));
  sheet.mutable_merges().push_back(MergeRange{0U, 0U, 1U, 2U});
  sheet.mutable_merges().push_back(MergeRange{4U, 3U, 4U, 5U});

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();
  auto read_or = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();
  const std::vector<MergeRange>& merges = read_or.value().workbook.sheet(0).merges();
  ASSERT_EQ(merges.size(), 2U);
  EXPECT_EQ(merges[0].first_row, 0U);
  EXPECT_EQ(merges[0].first_col, 0U);
  EXPECT_EQ(merges[0].last_row, 1U);
  EXPECT_EQ(merges[0].last_col, 2U);
  EXPECT_EQ(merges[1].first_row, 4U);
  EXPECT_EQ(merges[1].first_col, 3U);
  EXPECT_EQ(merges[1].last_row, 4U);
  EXPECT_EQ(merges[1].last_col, 5U);
}

TEST(XlsbWriter, SheetViewAndFrozenPanesSurviveRoundTrip) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("View"));
  sheet.set_cell_value(0U, 0U, Value::number(1.0));
  SheetView& view = sheet.mutable_view();
  view.zoom_scale = 135U;
  view.freeze_rows = 3U;
  view.freeze_cols = 2U;
  view.show_grid_lines = false;
  view.show_row_col_headers = false;
  view.show_zeros = false;
  view.right_to_left = true;
  view.tab_selected = true;

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();

  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(bytes_or.value()))));
  auto sheet_or = zip.read_entry("xl/worksheets/sheet1.bin");
  ASSERT_TRUE(static_cast<bool>(sheet_or));
  ByteSpan records = SpanOf(sheet_or.value());
  bool saw_pane = false;
  while (records.size != 0U) {
    auto rec_or = read_record(records);
    ASSERT_TRUE(static_cast<bool>(rec_or));
    if (rec_or.value().type != static_cast<std::uint16_t>(XlsbRecordType::BrtPane)) {
      continue;
    }
    saw_pane = true;
    ByteSpan pane = rec_or.value().payload;
    ASSERT_EQ(pane.size, 29U);
    double cols = 0.0;
    double rows = 0.0;
    std::memcpy(&cols, pane.data, sizeof(cols));
    std::memcpy(&rows, pane.data + sizeof(cols), sizeof(rows));
    EXPECT_EQ(cols, 2.0);
    EXPECT_EQ(rows, 3.0);
    pane.data += 16U;  // Xnum column split, then row split
    pane.size -= 16U;
    auto top_row_or = read_u32(pane);
    auto left_col_or = read_u32(pane);
    auto active_pane_or = read_u32(pane);
    auto flags_or = read_u8(pane);
    ASSERT_TRUE(top_row_or && left_col_or && active_pane_or && flags_or);
    EXPECT_EQ(top_row_or.value(), 3U);
    EXPECT_EQ(left_col_or.value(), 2U);
    EXPECT_EQ(active_pane_or.value(), 0U);
    EXPECT_EQ(flags_or.value(), 0x03U);  // fFrozen | fFrozenNoSplit, as Excel writes a freeze
  }
  EXPECT_TRUE(saw_pane);

  auto read_or = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();
  const SheetView& rt = read_or.value().workbook.sheet(0).view();
  EXPECT_EQ(rt.zoom_scale, 135U);
  EXPECT_EQ(rt.freeze_rows, 3U);
  EXPECT_EQ(rt.freeze_cols, 2U);
  EXPECT_FALSE(rt.show_grid_lines);
  EXPECT_FALSE(rt.show_row_col_headers);
  EXPECT_FALSE(rt.show_zeros);
  EXPECT_TRUE(rt.right_to_left);
  EXPECT_TRUE(rt.tab_selected);
}

// A frozen count at or past the grid edge, which an .xlsx pane can state, is written and read back as it is.
TEST(XlsbWriter, FrozenCountsAtTheGridEdgeSurviveRoundTrip) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Edge"));
  sheet.mutable_view().freeze_rows = 1048576U;
  sheet.mutable_view().freeze_cols = 16384U;
  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message();
  auto read_or = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();
  const SheetView& rt = read_or.value().workbook.sheet(0).view();
  EXPECT_EQ(rt.freeze_rows, 1048576U);
  EXPECT_EQ(rt.freeze_cols, 16384U);
}

TEST(XlsbWriter, ReportsDeferredSheetFeatures) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Deferred"));
  Hyperlink hyperlink;
  hyperlink.target = "https://example.com";
  sheet.mutable_hyperlinks().push_back(std::move(hyperlink));
  sheet.mutable_validations().push_back(DataValidation{});
  sheet.set_auto_filter(io::auto_filter_from_xml(
      "<autoFilter ref=\"A1:B2\"><filterColumn colId=\"0\"><top10 val=\"5\"/></filterColumn></autoFilter>"));
  sheet.mutable_view().freeze_rows = 1U;

  auto write_or = write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(write_or)) << write_or.error().message() << " | " << write_or.error().context();
  // A top-ten criterion without its computed threshold stays unwritten;
  // hyperlinks and validations are written from the model.
  EXPECT_EQ(write_or.value().diagnostics.deferred_feature_count, 1U);
}

TEST(XlsbWriter, RejectsInvalidHyperlinkRectangle) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("InvalidHyperlink"));
  Hyperlink inverted;
  inverted.row = 4U;
  inverted.col = 5U;
  inverted.last_row = 3U;
  inverted.last_col = 6U;
  inverted.target = "https://invalid.example";
  sheet.mutable_hyperlinks().push_back(inverted);

  auto inverted_write = write_xlsb(wb);
  ASSERT_FALSE(static_cast<bool>(inverted_write));
  EXPECT_EQ(inverted_write.error().code, FormulonErrorCode::kInvalidArgument);

  sheet.mutable_hyperlinks().clear();
  Hyperlink out_of_grid;
  out_of_grid.row = 0U;
  out_of_grid.col = 0U;
  out_of_grid.last_row = Sheet::kMaxRows;
  out_of_grid.last_col = 0U;
  out_of_grid.target = "https://invalid.example";
  sheet.mutable_hyperlinks().push_back(out_of_grid);
  auto out_of_grid_write = write_xlsb(wb);
  ASSERT_FALSE(static_cast<bool>(out_of_grid_write));
  EXPECT_EQ(out_of_grid_write.error().code, FormulonErrorCode::kInvalidArgument);
}

TEST(XlsbWriter, RoundTripsExternalAndInternalHyperlinkRectangles) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Hyperlinks"));
  Hyperlink external;
  external.row = 1U;
  external.col = 2U;
  external.last_row = 3U;
  external.last_col = 4U;
  external.target = "https://external.example/book.xlsx";
  external.location = "#Sheet2!A1";
  external.tooltip = "external";
  external.display = "Open";
  sheet.mutable_hyperlinks().push_back(external);
  Hyperlink internal;
  internal.row = 6U;
  internal.col = 7U;
  internal.last_row = 8U;
  internal.last_col = 9U;
  internal.location = "Sheet1!A1";
  internal.tooltip = "internal";
  internal.display = "Jump";
  sheet.mutable_hyperlinks().push_back(internal);

  auto first_write = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(first_write))
      << first_write.error().message() << " | " << first_write.error().context();
  auto first_read = read_xlsb(SpanOf(first_write.value()));
  ASSERT_TRUE(static_cast<bool>(first_read)) << first_read.error().message() << " | " << first_read.error().context();
  Workbook edited = std::move(first_read.value().workbook);
  ASSERT_EQ(edited.sheet(0).hyperlinks().size(), 2U);
  edited.sheet(0).mutable_hyperlinks()[0].row = 2U;
  edited.sheet(0).mutable_hyperlinks()[0].last_row = 4U;

  auto second_write = write_xlsb(edited);
  ASSERT_TRUE(static_cast<bool>(second_write))
      << second_write.error().message() << " | " << second_write.error().context();
  auto second_read = read_xlsb(SpanOf(second_write.value()));
  ASSERT_TRUE(static_cast<bool>(second_read))
      << second_read.error().message() << " | " << second_read.error().context();
  const auto& hyperlinks = second_read.value().workbook.sheet(0).hyperlinks();
  ASSERT_EQ(hyperlinks.size(), 2U);
  EXPECT_EQ(hyperlinks[0].row, 2U);
  EXPECT_EQ(hyperlinks[0].col, 2U);
  EXPECT_EQ(hyperlinks[0].last_row, 4U);
  EXPECT_EQ(hyperlinks[0].last_col, 4U);
  EXPECT_EQ(hyperlinks[0].target, "https://external.example/book.xlsx");
  EXPECT_FALSE(hyperlinks[0].rid.empty());
  EXPECT_EQ(hyperlinks[1].row, 6U);
  EXPECT_EQ(hyperlinks[1].col, 7U);
  EXPECT_EQ(hyperlinks[1].last_row, 8U);
  EXPECT_EQ(hyperlinks[1].last_col, 9U);
  EXPECT_TRUE(hyperlinks[1].rid.empty());
  EXPECT_EQ(hyperlinks[1].location, "Sheet1!A1");
}

TEST(XlsbWriter, ReusesSharedSourceRelationshipIdForMatchingTargets) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("SharedRids"));
  Hyperlink first;
  first.row = 1U;
  first.col = 1U;
  first.last_row = 1U;
  first.last_col = 2U;
  first.target = "https://shared.example/target";
  first.rid = "rIdShared";
  sheet.mutable_hyperlinks().push_back(first);
  Hyperlink second;
  second.row = 3U;
  second.col = 1U;
  second.last_row = 3U;
  second.last_col = 2U;
  second.target = "https://shared.example/target";
  second.rid = "rIdShared";
  sheet.mutable_hyperlinks().push_back(second);

  auto write_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(write_or)) << write_or.error().message() << " | " << write_or.error().context();
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(write_or.value()))));
  auto rels_or = zip.read_entry("xl/worksheets/_rels/sheet1.bin.rels");
  ASSERT_TRUE(static_cast<bool>(rels_or));
  const std::string rels(rels_or.value().begin(), rels_or.value().end());
  const std::string id_token = "Id=\"rIdShared\"";
  const std::size_t first_id = rels.find(id_token);
  ASSERT_NE(first_id, std::string::npos) << rels;
  EXPECT_EQ(rels.find(id_token, first_id + id_token.size()), std::string::npos) << rels;

  auto read_or = read_xlsb(SpanOf(write_or.value()));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();
  const auto& hyperlinks = read_or.value().workbook.sheet(0).hyperlinks();
  ASSERT_EQ(hyperlinks.size(), 2U);
  EXPECT_EQ(hyperlinks[0].rid, "rIdShared");
  EXPECT_EQ(hyperlinks[1].rid, "rIdShared");
  EXPECT_EQ(hyperlinks[0].target, hyperlinks[1].target);
}

TEST(XlsbWriter, GeneratesStylesPartForModelledStyles) {
  // XLSX/native workbooks do not have a raw styles.bin passthrough part.  The
  // XLSB writer must therefore materialise the modelled table and expose it
  // through both the content-type override and workbook relationship.
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Styled"));
  sheet.set_cell_value(0U, 0U, Value::number(12.5));

  StylesTable styles;
  FontRecord font;
  font.name = "Aptos";
  font.size = 12.0;
  font.bold = true;
  font.color_argb = 0xFF112233U;
  styles.fonts.push_back(font);
  FillRecord fill;
  fill.pattern = 1U;
  fill.fg_argb = 0xFFFFFF00U;
  styles.fills.push_back(fill);
  styles.borders.push_back(BorderRecord{});
  styles.num_fmt_strings.push_back("0.000");
  styles.num_fmts.push_back(NumFmtRecord{164U, 0U});
  CellXf named;
  named.vertical_align = 2U;
  styles.cell_style_xfs.push_back(named);
  CellXf xf;
  xf.font_index = 0U;
  xf.fill_index = 0U;
  xf.border_index = 0U;
  xf.num_fmt_id = 164U;
  xf.xf_id = 0U;
  xf.apply_number_format = true;
  xf.apply_font = true;
  xf.apply_fill = true;
  styles.cell_xfs.push_back(xf);
  wb.set_styles(std::move(styles));
  sheet.set_cell_xf_index(0U, 0U, 0U);

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();

  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(bytes_or.value()))));
  ASSERT_TRUE(zip.has_entry("xl/styles.bin"));
  auto rels_or = zip.read_entry("xl/_rels/workbook.bin.rels");
  ASSERT_TRUE(static_cast<bool>(rels_or));
  const std::string rels(rels_or.value().begin(), rels_or.value().end());
  EXPECT_NE(rels.find("relationships/styles"), std::string::npos);
  EXPECT_NE(rels.find("Target=\"styles.bin\""), std::string::npos);
  auto types_or = zip.read_entry("[Content_Types].xml");
  ASSERT_TRUE(static_cast<bool>(types_or));
  const std::string types(types_or.value().begin(), types_or.value().end());
  EXPECT_NE(types.find("/xl/styles.bin"), std::string::npos);
  EXPECT_NE(types.find("application/vnd.ms-excel.styles"), std::string::npos);

  auto read_or = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();
  const StylesTable& rt = read_or.value().workbook.styles();
  ASSERT_EQ(rt.num_fmts.size(), 1U);
  EXPECT_EQ(rt.num_fmts[0].id, 164U);
  ASSERT_EQ(rt.num_fmt_strings.size(), 1U);
  EXPECT_EQ(rt.num_fmt_strings[0], "0.000");
  ASSERT_EQ(rt.cell_xfs.size(), 1U);
  EXPECT_EQ(rt.cell_xfs[0].num_fmt_id, 164U);
  EXPECT_EQ(rt.cell_xfs[0].font_index, 0U);
  EXPECT_EQ(rt.cell_xfs[0].fill_index, 0U);
}

TEST(XlsbWriter, StylesColorsUseTheBrtColorLowValidityBit) {
  StylesTable styles;
  FontRecord font;
  font.name = "Aptos";
  font.color_argb = 0xFF112233U;
  styles.fonts.push_back(font);
  const std::vector<std::uint8_t> bytes = write_styles_bin(styles).value();

  ByteSpan cursor = SpanOf(bytes);
  while (cursor.size > 0U) {
    auto record_or = read_record(cursor);
    ASSERT_TRUE(static_cast<bool>(record_or));
    if (record_or.value().type != static_cast<std::uint16_t>(XlsbRecordType::BrtFont)) {
      continue;
    }
    const ByteSpan payload = record_or.value().payload;
    ASSERT_GE(payload.size, 20U);
    // u16 height/flags/weight/vertAlign + underline/family/charset/reserved
    // precede BrtColor. RGB is XColorType 2 with fValidRGB in bit 0.
    EXPECT_EQ(payload.data[12], 0x05U);
    EXPECT_EQ(payload.data[16], 0x11U);
    EXPECT_EQ(payload.data[17], 0x22U);
    EXPECT_EQ(payload.data[18], 0x33U);
    EXPECT_EQ(payload.data[19], 0xFFU);
    return;
  }
  FAIL() << "missing BrtFont";
}

TEST(XlsbWriter, PreservesRawStylesPartFromExistingXlsb) {
  // Generated styles are for XLSX/native input only.  When an XLSB reader has
  // retained an opaque style part, that byte stream remains authoritative so
  // unmodelled binary formatting extensions cannot be erased on save.
  Workbook wb = Workbook::create_empty();
  wb.sheet(wb.add_sheet("S")).set_cell_value(0U, 0U, Value::number(1.0));
  StylesTable raw_table;
  raw_table.num_fmt_strings.push_back("0.0000");
  raw_table.num_fmts.push_back(NumFmtRecord{164U, 0U});
  const std::vector<std::uint8_t> raw_bytes = write_styles_bin(raw_table).value();
  PassthroughPart raw_part;
  raw_part.path = "xl/styles.bin";
  raw_part.content_type = "application/vnd.ms-excel.styles";
  raw_part.bytes = raw_bytes;
  wb.set_passthrough_parts({raw_part});

  // Deliberately make the in-memory table differ from the opaque source.  If
  // the writer regenerated it, the byte comparison below would fail.
  StylesTable changed;
  changed.num_fmt_strings.push_back("0.0%");
  changed.num_fmts.push_back(NumFmtRecord{165U, 0U});
  wb.set_styles(std::move(changed));

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or));
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(bytes_or.value()))));
  auto styles_or = zip.read_entry("xl/styles.bin");
  ASSERT_TRUE(static_cast<bool>(styles_or));
  EXPECT_EQ(styles_or.value(), raw_bytes);
}

/// The deferred count of an .xlsb save of `wb`.
std::uint32_t DeferredCount(const Workbook& wb) {
  auto written = write_xlsb_with_result(wb);
  EXPECT_TRUE(static_cast<bool>(written)) << (written ? "" : written.error().message());
  return written ? written.value().diagnostics.deferred_feature_count : 0U;
}

// A value the records hold only clamped is counted as deferred; the clamped value is still written.
TEST(XlsbWriter, ClampedLayoutViewAndFontValuesAreCountedAsDeferred) {
  ASSERT_EQ(DeferredCount(Workbook::create()), 0U);
  {
    Workbook wb = Workbook::create();
    RowLayout row;
    row.row = 3;
    row.outline_level = 8;
    wb.sheet(0).mutable_layout().row_overrides.push_back(row);
    ColumnLayout col;
    col.first = 1;
    col.last = 1;
    col.width = 300.0;
    col.has_width = true;
    col.custom_width = true;
    wb.sheet(0).mutable_layout().columns.push_back(col);
    EXPECT_EQ(DeferredCount(wb), 2U);
  }
  {
    Workbook wb = Workbook::create();
    // A sheet outline summary past 7 is written as 7 by the .xlsx save too, so it is not counted.
    wb.sheet(0).mutable_format_defaults().outline_level_col = 9;
    EXPECT_EQ(DeferredCount(wb), 0U);
  }
  {
    Workbook wb = Workbook::create();
    wb.sheet(0).mutable_view().color_id = 300;
    EXPECT_EQ(DeferredCount(wb), 1U);
  }
  {
    Workbook wb = Workbook::create();
    wb.mutable_styles().fonts.front().size = 500.0;
    EXPECT_EQ(DeferredCount(wb), 1U);
  }
}

// A zero default height hides rows only as a custom height, the rule the xlsx reader applies.
TEST(XlsbWriter, AZeroDefaultHeightHidesRowsOnlyAsACustomHeight) {
  for (const bool custom : {false, true}) {
    SCOPED_TRACE(custom);
    Workbook wb = Workbook::create();
    SheetFormatDefaults& src = wb.sheet(0).mutable_format_defaults();
    src.has_default_row_height = true;
    src.default_row_height = 0.0;
    src.custom_height = custom;
    src.zero_height = false;
    auto bytes_or = write_xlsb(wb);
    ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message();
    auto read_or = read_xlsb(SpanOf(bytes_or.value()));
    ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message();
    EXPECT_EQ(read_or.value().workbook.sheet(0).format_defaults().zero_height, custom);
  }
}

TEST(XlsbWriter, SheetFormatPrFlagsSurviveRoundTrip) {
  Workbook wb = Workbook::create();
  SheetFormatDefaults& src = wb.sheet(0).mutable_format_defaults();
  src.has_default_row_height = true;
  src.default_row_height = 15.75;
  src.custom_height = true;
  src.zero_height = true;
  src.thick_top = true;
  src.thick_bottom = true;
  // The gutter depth is derived from the levels the rows and columns carry.
  RowLayout row;
  row.row = 4;
  row.outline_level = 2;
  wb.sheet(0).mutable_layout().row_overrides.push_back(row);
  ColumnLayout col;
  col.first = 1;
  col.last = 1;
  col.outline_level = 3;
  wb.sheet(0).mutable_layout().columns.push_back(col);

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message();
  auto read_or = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message();
  const SheetFormatDefaults& out = read_or.value().workbook.sheet(0).format_defaults();
  EXPECT_TRUE(out.has_default_row_height);
  EXPECT_EQ(out.default_row_height, 15.75);
  EXPECT_TRUE(out.custom_height);
  EXPECT_TRUE(out.zero_height);
  EXPECT_TRUE(out.thick_top);
  EXPECT_TRUE(out.thick_bottom);
  EXPECT_EQ(out.outline_level_row, 2U);
  EXPECT_EQ(out.outline_level_col, 3U);
}

TEST(XlsbWriter, CollapsedAndViewFlagsSurviveRoundTrip) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Outline"));
  RowLayout row;
  row.row = 4;
  row.outline_level = 1;
  row.collapsed = true;
  sheet.mutable_layout().row_overrides.push_back(row);
  ColumnLayout col;
  col.first = 2;
  col.last = 2;
  col.width = 9.0;
  col.has_width = true;
  col.collapsed = true;
  sheet.mutable_layout().columns.push_back(col);
  SheetView& view = sheet.mutable_view();
  view.show_formulas = true;
  view.show_ruler = false;
  view.show_outline_symbols = false;
  view.show_white_space = false;
  view.default_grid_color = false;
  view.window_protection = true;
  view.color_id = 23U;
  view.zoom_scale_normal = 110U;
  view.zoom_scale_sheet_layout_view = 90U;
  view.zoom_scale_page_layout_view = 70U;

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message();
  auto read_or = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message();
  const Sheet& back = read_or.value().workbook.sheet(0);
  ASSERT_EQ(back.layout().row_overrides.size(), 1U);
  EXPECT_TRUE(back.layout().row_overrides[0].collapsed);
  ASSERT_EQ(back.layout().columns.size(), 1U);
  EXPECT_TRUE(back.layout().columns[0].collapsed);
  EXPECT_EQ(back.format_defaults().outline_level_row, 1U);
  const SheetView& v = back.view();
  EXPECT_TRUE(v.show_formulas);
  EXPECT_FALSE(v.show_ruler);
  EXPECT_FALSE(v.show_outline_symbols);
  EXPECT_FALSE(v.show_white_space);
  EXPECT_FALSE(v.default_grid_color);
  EXPECT_TRUE(v.window_protection);
  EXPECT_EQ(v.color_id, 23U);
  EXPECT_EQ(v.zoom_scale_normal, 110U);
  EXPECT_EQ(v.zoom_scale_sheet_layout_view, 90U);
  EXPECT_EQ(v.zoom_scale_page_layout_view, 70U);
}

// A row showing its phonetic guide (`<row ph="1">`) keeps it through BrtRowHdr fPhShow, as a column does through
// BrtColInfo fPhonetic.
TEST(XlsbWriter, RowPhoneticShowSurvivesRoundTrip) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Sheet1"));
  RowLayout row;
  row.row = 2;
  row.height = 30.0;
  row.has_height = true;
  row.custom_height = true;
  row.show_phonetic = true;
  sheet.mutable_layout().row_overrides.push_back(row);
  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message();
  auto read_or = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message();
  const std::vector<RowLayout>& back = read_or.value().workbook.sheet(0).layout().row_overrides;
  ASSERT_EQ(back.size(), 1U);
  EXPECT_EQ(back[0].row, 2U);
  EXPECT_TRUE(back[0].show_phonetic);
}

// A row whose only layout attribute is the phonetic flag is written for its cell and keeps the flag.
TEST(XlsbWriter, RowWithOnlyThePhoneticFlagKeepsItForItsCell) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Sheet1"));
  sheet.set_cell_value(2, 0, Value::number(1.0));
  RowLayout row;
  row.row = 2;
  row.show_phonetic = true;
  sheet.mutable_layout().row_overrides.push_back(row);
  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message();
  auto read_or = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message();
  const std::vector<RowLayout>& back = read_or.value().workbook.sheet(0).layout().row_overrides;
  ASSERT_EQ(back.size(), 1U);
  EXPECT_EQ(back[0].row, 2U);
  EXPECT_TRUE(back[0].show_phonetic);
  EXPECT_FALSE(back[0].has_height);
}

// Rows beside a heavy border state it next to their automatic height: `thickTop`, `thickBot` or both.
TEST(XlsbWriter, RowThickBorderFlagsSurviveBothFormats) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Sheet1"));
  const std::array<std::pair<bool, bool>, 3> flags = {{{false, true}, {true, false}, {true, true}}};
  for (std::uint32_t i = 0; i < flags.size(); ++i) {
    RowLayout row;
    row.row = 1U + i;
    row.height = 21.0;
    row.has_height = true;
    row.thick_top = flags[i].first;
    row.thick_bottom = flags[i].second;
    sheet.mutable_layout().row_overrides.push_back(row);
  }
  const auto check = [&](const Workbook& read, const char* what) {
    const std::vector<RowLayout>& back = read.sheet(0).layout().row_overrides;
    ASSERT_EQ(back.size(), flags.size()) << what;
    for (std::size_t i = 0; i < flags.size(); ++i) {
      EXPECT_EQ(back[i].thick_top, flags[i].first) << what << " row " << i;
      EXPECT_EQ(back[i].thick_bottom, flags[i].second) << what << " row " << i;
      EXPECT_EQ(back[i].height, 21.0) << what << " row " << i;
      EXPECT_FALSE(back[i].custom_height) << what << " row " << i;
    }
  };
  auto xlsb = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message();
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(xlsb.value()))));
  auto part = zip.read_entry("xl/worksheets/sheet1.bin");
  ASSERT_TRUE(static_cast<bool>(part));
  std::vector<std::uint8_t> stated;
  for (ByteSpan cursor = SpanOf(part.value()); cursor.size > 0U;) {
    auto rec = read_record(cursor);
    ASSERT_TRUE(static_cast<bool>(rec));
    if (rec.value().type == static_cast<std::uint16_t>(XlsbRecordType::BrtRowHdr)) {
      // The byte after the row, the style and the height.
      ASSERT_GT(rec.value().payload.size, 10U);
      stated.push_back(rec.value().payload.data[10]);
    }
  }
  EXPECT_EQ(stated, (std::vector<std::uint8_t>{0x02U, 0x01U, 0x03U}));
  auto from_xlsb = read_xlsb(SpanOf(xlsb.value()));
  ASSERT_TRUE(static_cast<bool>(from_xlsb)) << from_xlsb.error().message();
  check(from_xlsb.value().workbook, "xlsb");
  auto xlsx = write_ooxml(from_xlsb.value().workbook);
  ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();
  auto from_xlsx = read_ooxml(SpanOf(xlsx.value()));
  ASSERT_TRUE(static_cast<bool>(from_xlsx)) << from_xlsx.error().message();
  check(from_xlsx.value().workbook, "xlsx");
}

TEST(XlsbWriter, FileSharingSurvivesRoundTrip) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  auto plain = write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(plain)) << plain.error().message();
  const std::string xml = "<fileSharing readOnlyRecommended=\"1\" userName=\"user\" reservationPassword=\"C99D\"/>";
  wb.set_file_sharing_xml(xml);
  auto shared = write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(shared)) << shared.error().message();
  EXPECT_EQ(shared.value().diagnostics.deferred_feature_count, plain.value().diagnostics.deferred_feature_count);
  auto read_or = read_xlsb(SpanOf(shared.value().bytes));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message();
  EXPECT_EQ(read_or.value().workbook.file_sharing_xml(), xml);
}

// Excel saves a read-only recommendation alone as fReadOnlyRec 1, no verifier and a null user name.
TEST(XlsbWriter, FileSharingReadOnlyRecommendationIsWrittenAsExcelSavesIt) {
  const std::vector<std::uint8_t> payload = {0x01, 0x00, 0x00, 0x00, 0xFF, 0xFF, 0xFF, 0xFF};
  std::vector<std::uint8_t> expected;
  emit_record(expected, kBrtFileSharing, payload);
  std::vector<std::uint8_t> written;
  auto carried = emit_file_sharing(written, "<fileSharing readOnlyRecommended=\"1\"/>");
  ASSERT_TRUE(static_cast<bool>(carried)) << carried.error().message();
  EXPECT_TRUE(carried.value());
  EXPECT_EQ(written, expected);
  std::string xml;
  ASSERT_TRUE(decode_file_sharing(SpanOf(payload), ByteSpan{}, xml));
  EXPECT_EQ(xml, "<fileSharing readOnlyRecommended=\"1\"/>");
}

// A reservation with a modern hash is BrtFileSharingIso, then BrtFileSharing with a zero verifier and the same user.
TEST(XlsbWriter, FileSharingReservationHashPrecedesTheLegacyRecord) {
  const std::string xml =
      "<fileSharing userName=\"user\" algorithmName=\"SHA-512\" hashValue=\"AAEC\" saltValue=\"AwQF\" "
      "spinCount=\"100000\"/>";
  const std::vector<std::uint8_t> user = {0x04, 0x00, 0x00, 0x00, 'u', 0x00, 's', 0x00, 'e', 0x00, 'r', 0x00};
  std::vector<std::uint8_t> iso = {0xA0, 0x86, 0x01, 0x00, 0x00, 0x00};
  iso.insert(iso.end(), user.begin(), user.end());
  const std::vector<std::uint8_t> blobs = {0x03, 0x00, 0x00, 0x00, 0x00, 0x01, 0x02, 0x03, 0x00, 0x00, 0x00,
                                           0x03, 0x04, 0x05, 0x07, 0x00, 0x00, 0x00, 'S',  0x00, 'H',  0x00,
                                           'A',  0x00, '-',  0x00, '5',  0x00, '1',  0x00, '2',  0x00};
  iso.insert(iso.end(), blobs.begin(), blobs.end());
  std::vector<std::uint8_t> legacy = {0x00, 0x00, 0x00, 0x00};
  legacy.insert(legacy.end(), user.begin(), user.end());
  std::vector<std::uint8_t> expected;
  emit_record(expected, kBrtFileSharingIso, iso);
  emit_record(expected, kBrtFileSharing, legacy);
  std::vector<std::uint8_t> written;
  auto carried = emit_file_sharing(written, xml);
  ASSERT_TRUE(static_cast<bool>(carried)) << carried.error().message();
  EXPECT_TRUE(carried.value());
  EXPECT_EQ(written, expected);
  std::string decoded;
  ASSERT_TRUE(decode_file_sharing(SpanOf(legacy), SpanOf(iso), decoded));
  EXPECT_EQ(decoded, xml);
  const std::vector<std::uint8_t> other_user = {0x00, 0x00, 0x00, 0x00, 0xFF, 0xFF, 0xFF, 0xFF};
  EXPECT_FALSE(decode_file_sharing(SpanOf(other_user), SpanOf(iso), decoded));
}

// A legacy verifier beside a modern hash, or an attribute without a field, is reported as not carried.
TEST(XlsbWriter, FileSharingWithoutARecordFieldIsNotCarried) {
  std::vector<std::uint8_t> written;
  auto both = emit_file_sharing(written,
                                "<fileSharing reservationPassword=\"C99D\" algorithmName=\"SHA-512\" "
                                "hashValue=\"AAEC\" saltValue=\"AwQF\" spinCount=\"1\"/>");
  ASSERT_TRUE(static_cast<bool>(both)) << both.error().message();
  EXPECT_FALSE(both.value());
  auto unknown = emit_file_sharing(written, "<fileSharing readOnlyRecommended=\"1\" extra=\"1\"/>");
  ASSERT_TRUE(static_cast<bool>(unknown)) << unknown.error().message();
  EXPECT_FALSE(unknown.value());
}

// [MS-XLSB] BrtBeginDVals carries the container's disablePrompts (fWnClosed), xWindow and yWindow.
TEST(XlsbWriter, ValidationContainerAttributesSurviveRoundTrip) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Sheet1"));
  DataValidation validation;
  validation.ranges.push_back(MergeRange{0U, 4U, 4U, 4U});
  validation.type = 7;  // custom
  validation.formula1 = "TRUE";
  sheet.mutable_validations().push_back(std::move(validation));
  sheet.set_validations_extra_attrs(" disablePrompts=\"1\" xWindow=\"100\" yWindow=\"50\"");
  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message();
  auto loaded = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  const Sheet& back = loaded.value().workbook.sheet(0);
  EXPECT_EQ(back.validations().size(), 1U);
  EXPECT_EQ(back.validations_extra_attrs(), " disablePrompts=\"1\" xWindow=\"100\" yWindow=\"50\"");
}

// A BrtBeginDVals header with an undefined flag bit or a set unused field keeps the block as raw records, saved again
// unchanged, instead of reading it as validations.
TEST(XlsbWriter, ValidationContainerWithUnknownHeaderFieldsStaysRaw) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Sheet1"));
  DataValidation validation;
  validation.ranges.push_back(MergeRange{0U, 4U, 4U, 4U});
  validation.type = 7;  // custom
  validation.formula1 = "TRUE";
  sheet.mutable_validations().push_back(std::move(validation));
  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message();
  // The BrtBeginDVals payload of sheet 1 in `pkg`, and its offset in the part.
  const auto header = [](const std::vector<std::uint8_t>& pkg, std::string* bin,
                         std::size_t* at = nullptr) -> std::string {
    if (!test::extract_part(test::span_of(pkg), "xl/worksheets/sheet1.bin", bin)) {
      return {};
    }
    ByteSpan cursor{reinterpret_cast<const std::uint8_t*>(bin->data()), bin->size()};
    while (cursor.size > 0U) {
      auto rec = read_record(cursor);
      if (!rec) {
        break;
      }
      if (rec.value().type == 573U) {
        if (at != nullptr) {
          *at = static_cast<std::size_t>(rec.value().payload.data - reinterpret_cast<const std::uint8_t*>(bin->data()));
        }
        return std::string(reinterpret_cast<const char*>(rec.value().payload.data), rec.value().payload.size);
      }
    }
    return {};
  };
  std::string bin;
  std::size_t at = 0U;
  const std::string written = header(bytes_or.value(), &bin, &at);
  ASSERT_GE(written.size(), 18U);
  // fWnClosed bit 1 (undefined), then the unused u32 after xLeft and yTop.
  for (const std::size_t offset : {std::size_t{0}, std::size_t{10}}) {
    SCOPED_TRACE(offset);
    std::string patched_header = written;
    patched_header[offset] = static_cast<char>(patched_header[offset] | 0x02);
    std::string patched_bin = bin;
    patched_bin.replace(at, written.size(), patched_header);
    const std::vector<std::uint8_t> patched =
        test::replace_part(test::span_of(bytes_or.value()), "xl/worksheets/sheet1.bin", patched_bin);
    ASSERT_FALSE(patched.empty());
    auto loaded = read_xlsb(SpanOf(patched));
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
    const Workbook& back = loaded.value().workbook;
    EXPECT_TRUE(back.sheet(0).validations().empty());
    EXPECT_TRUE(back.sheet(0).validations_extra_attrs().empty());
    auto again = write_xlsb(back);
    ASSERT_TRUE(static_cast<bool>(again)) << again.error().message();
    std::string resaved_bin;
    EXPECT_EQ(header(again.value(), &resaved_bin), patched_header);
  }
}

// With every validation in BrtDVal14 records, the attributes ride on the BrtBeginDVals14 header instead.
TEST(XlsbWriter, ValidationContainerAttributesMoveToTheX14Container) {
  Workbook wb = Workbook::create_empty();
  const std::size_t first = wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet2");
  Sheet& sheet = wb.sheet(first);
  DataValidation validation;
  validation.ranges.push_back(MergeRange{0U, 0U, 0U, 0U});
  validation.type = 3;  // list
  validation.formula1 = "Sheet2!$A$1:$A$3";
  sheet.mutable_validations().push_back(std::move(validation));
  sheet.set_validations_extra_attrs(" disablePrompts=\"1\" yWindow=\"7\"");
  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message();
  auto loaded = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  const Sheet& back = loaded.value().workbook.sheet(0);
  EXPECT_EQ(back.validations().size(), 1U);
  EXPECT_EQ(back.validations_extra_attrs(), " disablePrompts=\"1\" yWindow=\"7\"");
}

// Excel 16.115 saves column D, collapsed at width 10.85546875, as BrtColInfo with fCollapsed at bit 12.
TEST(XlsbWriter, CollapsedColumnWritesExcelsBrtColInfo) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Sheet1"));
  ColumnLayout col;
  col.first = 3;
  col.last = 3;
  col.width = 10.85546875;
  col.has_width = true;
  col.collapsed = true;
  sheet.mutable_layout().columns.push_back(col);
  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message();
  ZipReader zip;
  ASSERT_TRUE(zip.open(SpanOf(bytes_or.value())));
  auto part = zip.read_entry("xl/worksheets/sheet1.bin");
  ASSERT_TRUE(static_cast<bool>(part));
  std::vector<std::uint8_t> col_info;
  ByteSpan cursor = SpanOf(part.value());
  while (cursor.size > 0U) {
    auto rec = read_record(cursor);
    ASSERT_TRUE(static_cast<bool>(rec));
    if (rec.value().type == static_cast<std::uint16_t>(XlsbRecordType::BrtColInfo)) {
      col_info.assign(rec.value().payload.data, rec.value().payload.data + rec.value().payload.size);
    }
  }
  const std::vector<std::uint8_t> excel = {0x03, 0x00, 0x00, 0x00, 0x03, 0x00, 0x00, 0x00, 0xDB,
                                           0x0A, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x10};
  EXPECT_EQ(col_info, excel);
}

TEST(XlsbWriter, DefaultViewKeepsExcelsFlagWord) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Plain");
  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message();
  auto read_or = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message();
  const SheetView& v = read_or.value().workbook.sheet(0).view();
  EXPECT_TRUE(v.show_ruler);
  EXPECT_TRUE(v.show_outline_symbols);
  EXPECT_TRUE(v.show_white_space);
  EXPECT_TRUE(v.default_grid_color);
  EXPECT_FALSE(v.show_formulas);
  EXPECT_EQ(v.color_id, SheetView::kDefaultColorId);
}

TEST(XlsbWriter, FontTogglesSurviveRoundTrip) {
  Workbook wb = Workbook::create();
  FontRecord font;
  font.name = "Arial";
  font.has_outline = font.outline = true;
  font.has_shadow = font.shadow = true;
  font.has_condense = font.condense = true;
  font.has_extend = font.extend = true;
  wb.mutable_styles().fonts.push_back(font);
  const std::size_t index = wb.styles().fonts.size() - 1U;

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message();
  auto read_or = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message();
  const FontRecord& back = read_or.value().workbook.styles().fonts.at(index);
  EXPECT_TRUE(back.outline && back.has_outline);
  EXPECT_TRUE(back.shadow && back.has_shadow);
  EXPECT_TRUE(back.condense && back.has_condense);
  EXPECT_TRUE(back.extend && back.has_extend);
  EXPECT_FALSE(read_or.value().workbook.styles().fonts.at(0).has_outline);
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
