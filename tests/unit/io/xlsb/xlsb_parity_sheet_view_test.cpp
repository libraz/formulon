// The worksheet view records (BrtBeginWsView, BrtPane, BrtSel inside BrtBeginWsViews) held against Excel 16.115's
// own xlsb and xlsx saves of the same sources (tests/fixtures/excel/xlsb_parity/views), and the normalisation both
// readers apply to what Excel normalises on open: an unknown view mode, a repeated window and a pivotSelection.

#include <cstddef>
#include <cstdint>
#include <cstring>
#include <limits>
#include <optional>
#include <set>
#include <string>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/writer.h"
#include "reader_test_helpers.h"
#include "sheet.h"
#include "support/roundtrip_symmetry.h"
#include "workbook.h"
#include "xlsb_twin_compare.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace io {
namespace xlsb {
namespace {

using test::Bytes;

constexpr std::uint16_t kBrtBeginWsView = 137;
constexpr std::uint16_t kBrtEndWsView = 138;
constexpr std::uint16_t kBrtSel = 152;
const std::set<std::uint16_t> kViewRecords = {133, 134, kBrtBeginWsView, kBrtEndWsView, 151, kBrtSel};

// Sources Excel opened and saved in both formats, its xlsb re-saved as well.
const char* const kOpened[] = {"view_extlst", "unknown_view", "window_id_control", "window_id_repeat"};
// Pivot books Excel opened, read but not converted here.
const char* const kOpenedPivots[] = {"pivot_selection_min_rid", "pivot_selection_native"};

std::string Fixture(const std::string& name) {
  return std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsb_parity/views/" + name;
}

Workbook ReadXlsx(const std::string& name) {
  auto read = read_ooxml(reader_test_support::SpanOf(test::ReadBytes(Fixture(name))));
  EXPECT_TRUE(static_cast<bool>(read)) << name << ": " << (read ? "" : read.error().message());
  return std::move(read.value().workbook);
}

XlsbReadResult ReadXlsb(const Bytes& bytes) {
  auto read = read_xlsb(reader_test_support::SpanOf(bytes));
  EXPECT_TRUE(static_cast<bool>(read)) << (read ? "" : read.error().message());
  return std::move(read.value());
}

Bytes WriteXlsb(const Workbook& workbook) {
  auto written = write_xlsb_with_result(workbook);
  EXPECT_TRUE(static_cast<bool>(written)) << (written ? "" : written.error().message());
  return written ? written.value().bytes : Bytes{};
}

/// Each worksheet part's view records as (type, payload), in stream order.
std::vector<std::pair<std::string, std::vector<std::pair<std::uint16_t, Bytes>>>> ViewRecords(const Bytes& package) {
  std::vector<std::pair<std::string, std::vector<std::pair<std::uint16_t, Bytes>>>> out;
  for (const auto& [part, records] : test::ExtractRecords(package, kViewRecords)) {
    // The sheet parts only: binary index parts carry no view records.
    if (part.rfind("xl/worksheets/sheet", 0) != 0) {
      continue;
    }
    std::vector<std::pair<std::uint16_t, Bytes>> list;
    for (const test::IndexedRecord& record : records) {
      list.emplace_back(record.type, record.payload);
    }
    out.emplace_back(part, std::move(list));
  }
  return out;
}

void ExpectSameView(const SheetView& got, const SheetView& want) {
  EXPECT_EQ(got.zoom_scale, want.zoom_scale);
  EXPECT_EQ(got.freeze_rows, want.freeze_rows);
  EXPECT_EQ(got.freeze_cols, want.freeze_cols);
  EXPECT_EQ(got.split_x, want.split_x);
  EXPECT_EQ(got.split_y, want.split_y);
  EXPECT_EQ(got.tab_selected, want.tab_selected);
  EXPECT_EQ(got.show_grid_lines, want.show_grid_lines);
  EXPECT_EQ(got.view_mode, want.view_mode);
  EXPECT_EQ(got.top_left_cell, want.top_left_cell);
  EXPECT_EQ(got.extra_views_xml, want.extra_views_xml);
  ASSERT_EQ(got.selections.size(), want.selections.size());
  for (std::size_t i = 0; i < want.selections.size(); ++i) {
    EXPECT_EQ(SheetView::pane_key(got.selections[i].pane), SheetView::pane_key(want.selections[i].pane));
    EXPECT_EQ(got.selections[i].active_cell, want.selections[i].active_cell);
    EXPECT_EQ(got.selections[i].sqref, want.selections[i].sqref);
  }
}

TEST(XlsbParitySheetViewTwins, ConvertedMatchesExcel) {
  for (const char* name : kOpened) {
    SCOPED_TRACE(name);
    EXPECT_EQ(ViewRecords(WriteXlsb(ReadXlsx(std::string(name) + ".xlsx"))),
              ViewRecords(test::ReadBytes(Fixture(std::string(name) + ".xlsb"))));
  }
}

TEST(XlsbParitySheetViewTwins, ReadMatchesXlsxTwin) {
  std::vector<std::string> names(std::begin(kOpened), std::end(kOpened));
  names.insert(names.end(), std::begin(kOpenedPivots), std::end(kOpenedPivots));
  for (const std::string& name : names) {
    SCOPED_TRACE(name);
    const XlsbReadResult xlsb = ReadXlsb(test::ReadBytes(Fixture(name + ".xlsb")));
    EXPECT_EQ(xlsb.skipped_feature_count, 0U);
    const Workbook xlsx = ReadXlsx(name + ".xlsx");
    ASSERT_EQ(xlsb.workbook.sheet_count(), xlsx.sheet_count());
    for (std::size_t i = 0; i < xlsx.sheet_count(); ++i) {
      SCOPED_TRACE(i);
      ExpectSameView(xlsb.workbook.sheet(i).view(), xlsx.sheet(i).view());
      // Excel keeps the view extLst in xlsx and writes no record for it.
      EXPECT_TRUE(xlsb.workbook.sheet(i).view().tail_xml.empty());
      EXPECT_EQ(xlsx.sheet(i).view().tail_xml.empty(), name != "view_extlst");
    }
  }
}

TEST(XlsbParitySheetViewTwins, ResaveMatchesExcel) {
  for (const char* name : kOpened) {
    SCOPED_TRACE(name);
    const XlsbReadResult xlsb = ReadXlsb(test::ReadBytes(Fixture(std::string(name) + ".xlsb")));
    EXPECT_EQ(ViewRecords(WriteXlsb(xlsb.workbook)),
              ViewRecords(test::ReadBytes(Fixture(std::string(name) + ".2.xlsb"))));
  }
}

TEST(XlsbParitySheetView, NormaliseUnknownViewMode) {
  const Workbook src = ReadXlsx("unknown_view_src.xlsx");
  const Workbook twin = ReadXlsx("unknown_view.xlsx");
  ASSERT_EQ(src.sheet_count(), 3U);
  for (std::size_t i = 0; i < src.sheet_count(); ++i) {
    SCOPED_TRACE(i);
    EXPECT_EQ(src.sheet(i).view().view_mode, "");
    EXPECT_EQ(src.sheet(i).view().view_mode, twin.sheet(i).view().view_mode);
  }
}

TEST(XlsbParitySheetView, NormaliseRepeatedWindowKeepsTheLaterView) {
  const Workbook src = ReadXlsx("window_id_repeat_src.xlsx");
  const Workbook twin = ReadXlsx("window_id_repeat.xlsx");
  ASSERT_EQ(src.sheet_count(), 2U);
  const SheetView& view = src.sheet(1).view();
  ASSERT_EQ(view.selections.size(), 1U);
  EXPECT_EQ(view.selections[0].active_cell, "B2");
  EXPECT_TRUE(view.extra_views_xml.empty()) << view.extra_views_xml;
  const SheetView& want = twin.sheet(1).view();
  ASSERT_EQ(want.selections.size(), 1U);
  EXPECT_EQ(view.selections[0].active_cell, want.selections[0].active_cell);
  EXPECT_EQ(view.selections[0].sqref, want.selections[0].sqref);
}

TEST(XlsbParitySheetView, NormalisePivotSelectionIsNotRead) {
  for (const char* name : {"pivot_selection_src.xlsx", "pivot_selection_min_rid_src.xlsx",
                           "pivot_selection_min_src.xlsx", "pivot_selection_multi_src.xlsx"}) {
    SCOPED_TRACE(name);
    const Workbook book = ReadXlsx(name);
    for (std::size_t i = 0; i < book.sheet_count(); ++i) {
      EXPECT_TRUE(book.sheet(i).view().tail_xml.empty()) << book.sheet(i).view().tail_xml;
    }
  }
  const Workbook src = ReadXlsx("pivot_selection_min_rid_src.xlsx");
  ExpectSameView(src.sheet(0).view(), ReadXlsx("pivot_selection_min_rid.xlsx").sheet(0).view());
}

// A second window's view loses its pivotSelection as the first's does, and keeps the rest: Excel refuses an .xlsx
// whose extra view still carries one.
TEST(XlsbParitySheetView, NormaliseExtraViewPivotSelectionIsNotRead) {
  const char kSecondView[] =
      "<sheetView tabSelected=\"1\" workbookViewId=\"1\" zoomScale=\"80\" zoomScaleNormal=\"80\"><pane ySplit=\"1\" "
      "topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/><selection pane=\"bottomLeft\" "
      "activeCell=\"B4\" sqref=\"B4\"/></sheetView>";
  const Workbook book = ReadXlsx("extra_view_children_src.xlsx");
  auto saved = write_ooxml(book);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  std::string views;
  for (std::size_t i = 1;; ++i) {
    const std::optional<Bytes> part = test::ReadPart(saved.value(), "xl/worksheets/sheet" + std::to_string(i) + ".xml");
    if (!part.has_value()) {
      break;
    }
    const std::string xml(part->begin(), part->end());
    const std::size_t begin = xml.find("<sheetViews>");
    const std::size_t end = xml.find("</sheetViews>");
    ASSERT_NE(begin, std::string::npos);
    ASSERT_NE(end, std::string::npos);
    views.append(xml, begin, end - begin);
  }
  EXPECT_EQ(views.find("pivotSelection"), std::string::npos) << views;
  EXPECT_NE(views.find(kSecondView), std::string::npos) << views;
  // The .xlsb save writes the same second view.
  const XlsbReadResult back = ReadXlsb(WriteXlsb(book));
  ASSERT_EQ(back.workbook.sheet_count(), book.sheet_count());
  for (std::size_t i = 0; i < book.sheet_count(); ++i) {
    EXPECT_EQ(back.workbook.sheet(i).view().extra_views_xml, book.sheet(i).view().extra_views_xml);
  }
}

TEST(XlsbParitySheetView, NormaliseViewExtensionIsLeftOutOfXlsb) {
  const Workbook src = ReadXlsx("view_extlst_src.xlsx");
  EXPECT_NE(src.sheet(0).view().tail_xml.find("fm:marker"), std::string::npos);
  std::vector<std::uint16_t> types;
  for (const auto& [part, records] : ViewRecords(WriteXlsb(src))) {
    for (const auto& record : records) {
      types.push_back(record.first);
    }
  }
  EXPECT_EQ(types, (std::vector<std::uint16_t>{133, kBrtBeginWsView, kBrtSel, kBrtEndWsView, 134}));
}

// A save writes the main view as window 0, so window 0's view is the main one wherever it stands, and a view of
// another window ahead of it stays an extra view through either save.
TEST(XlsbParitySheetView, WindowZeroViewIsTheMainViewWhereverItStands) {
  auto created = Workbook::create().save();
  ASSERT_TRUE(static_cast<bool>(created));
  const std::string sheet =
      "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetViews>"
      "<sheetView zoomScale=\"150\" workbookViewId=\"1\"><selection activeCell=\"B2\" sqref=\"B2\"/></sheetView>"
      "<sheetView zoomScale=\"120\" workbookViewId=\"0\"><selection activeCell=\"C3\" sqref=\"C3\"/></sheetView>"
      "</sheetViews><sheetData/></worksheet>";
  const auto expect_main = [](const Workbook& book, const char* route) {
    const SheetView& view = book.sheet(0).view();
    EXPECT_EQ(view.zoom_scale, 120U) << route;
    ASSERT_EQ(view.selections.size(), 1U) << route;
    EXPECT_EQ(view.selections[0].active_cell, "C3") << route;
    EXPECT_NE(view.extra_views_xml.find("workbookViewId=\"1\" zoomScale=\"150\""), std::string::npos)
        << route << ": " << view.extra_views_xml;
    EXPECT_EQ(view.extra_views_xml.find("workbookViewId=\"0\""), std::string::npos) << route;
  };
  auto loaded = read_ooxml(formulon::test::span_of(
      formulon::test::replace_part(formulon::test::span_of(created.value()), "xl/worksheets/sheet1.xml", sheet)));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  const Workbook& book = loaded.value().workbook;
  expect_main(book, "xlsx");
  auto saved = write_ooxml(book);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  auto reloaded = read_ooxml(formulon::test::span_of(saved.value()));
  ASSERT_TRUE(static_cast<bool>(reloaded)) << reloaded.error().message();
  expect_main(reloaded.value().workbook, "xlsx save");
  expect_main(ReadXlsb(WriteXlsb(book)).workbook, "xlsb save");
}

TEST(XlsbParitySheetView, NormaliseWindowPastTheBookViewsIsWrittenToXlsbAndReadBack) {
  for (const char* name : {"window_id_past_src.xlsx", "bad_window_id_src.xlsx"}) {
    SCOPED_TRACE(name);
    const Workbook book = ReadXlsx(name);
    EXPECT_NE(book.sheet(0).view().extra_views_xml.find("workbookViewId=\"5\""), std::string::npos);
    std::vector<std::uint16_t> types;
    for (const auto& [part, records] : ViewRecords(WriteXlsb(book))) {
      if (part == "xl/worksheets/sheet1.bin") {
        for (const auto& record : records) {
          types.push_back(record.first);
        }
      }
    }
    // The main view and the view of window 5, each with its one selection.
    EXPECT_EQ(types, (std::vector<std::uint16_t>{133, kBrtBeginWsView, kBrtSel, kBrtEndWsView, kBrtBeginWsView, kBrtSel,
                                                 kBrtEndWsView, 134}));
    EXPECT_NE(ReadXlsb(WriteXlsb(book)).workbook.sheet(0).view().extra_views_xml.find("workbookViewId=\"5\""),
              std::string::npos);
  }
  // The repeated window on bad_window_id's second sheet folds as in window_id_repeat.
  const Workbook bad = ReadXlsx("bad_window_id_src.xlsx");
  const SheetView& repeated = bad.sheet(1).view();
  EXPECT_TRUE(repeated.extra_views_xml.empty());
  ASSERT_EQ(repeated.selections.size(), 1U);
  EXPECT_EQ(repeated.selections[0].active_cell, "B2");
}

/// `package` with its first sheet's record stream rebuilt by `edit`.
template <typename Edit>
Bytes WithFirstSheet(const Bytes& package, Edit edit) {
  std::vector<reader_test_support::PartFile> parts;
  for (const std::string& name : test::ListParts(package)) {
    const std::optional<Bytes> body = test::ReadPart(package, name);
    EXPECT_TRUE(body.has_value()) << name;
    if (name != "xl/worksheets/sheet1.bin") {
      parts.push_back({name, body.value_or(Bytes{})});
      continue;
    }
    Bytes rebuilt;
    for (const test::IndexedRecord& record : test::SplitPart(body.value_or(Bytes{}))) {
      edit(record, rebuilt);
    }
    parts.push_back({name, std::move(rebuilt)});
  }
  return reader_test_support::BuildZip(parts);
}

/// A BrtBeginWsView payload with its iWbkView replaced.
Bytes WithWindow(Bytes payload, std::uint32_t window) {
  for (std::size_t i = 0; i < 4U; ++i) {
    payload[payload.size() - 4U + i] = static_cast<std::uint8_t>((window >> (8U * i)) & 0xFFU);
  }
  return payload;
}

/// A BrtSel of the top-left pane selecting C3 alone.
Bytes SelectC3() {
  Bytes p;
  for (const std::uint32_t v : {3U, 2U, 2U, 0U, 1U, 2U, 2U, 2U, 2U}) {
    reader_test_support::AppendU32(p, v);
  }
  return p;
}

/// A BrtPane payload of a frozen pane with these split counts.
Bytes FrozenPane(double cols, double rows) {
  Bytes p;
  for (const double v : {cols, rows}) {
    std::uint64_t bits = 0U;
    std::memcpy(&bits, &v, sizeof(v));
    reader_test_support::AppendU32(p, static_cast<std::uint32_t>(bits & 0xFFFFFFFFU));
    reader_test_support::AppendU32(p, static_cast<std::uint32_t>(bits >> 32U));
  }
  for (const std::uint32_t v : {4U, 4U, 0U}) {
    reader_test_support::AppendU32(p, v);
  }
  p.push_back(0x03U);
  return p;
}

TEST(XlsbParitySheetView, ABadFrozenCountIsIgnoredAlone) {
  const Bytes control = test::ReadBytes(Fixture("window_id_control.xlsb"));
  for (const double bad :
       {-1.0, 1.5, 4294967296.0, std::numeric_limits<double>::quiet_NaN(), std::numeric_limits<double>::infinity()}) {
    SCOPED_TRACE(bad);
    const XlsbReadResult read = ReadXlsb(WithFirstSheet(control, [&](const test::IndexedRecord& r, Bytes& out) {
      if (r.type == static_cast<std::uint16_t>(XlsbRecordType::BrtPane)) {
        return;
      }
      reader_test_support::AppendRecord(out, r.type, r.payload);
      if (r.type == kBrtBeginWsView) {
        reader_test_support::AppendRecord(out, static_cast<std::uint16_t>(XlsbRecordType::BrtPane),
                                          FrozenPane(bad, 2.0));
      }
    }));
    const SheetView& view = read.workbook.sheet(0).view();
    EXPECT_EQ(view.freeze_cols, 0U);
    EXPECT_EQ(view.freeze_rows, 2U);
  }
}

TEST(XlsbParitySheetView, NormaliseXlsbReaderAligned) {
  const Bytes control = test::ReadBytes(Fixture("window_id_control.xlsb"));
  const auto append = [](const test::IndexedRecord& record, Bytes& out) {
    reader_test_support::AppendRecord(out, record.type, record.payload);
  };

  // An xlView past the three Excel writes reads as normal and is counted.
  const XlsbReadResult unknown_mode = ReadXlsb(WithFirstSheet(control, [&](const test::IndexedRecord& r, Bytes& out) {
    if (r.type != kBrtBeginWsView) {
      append(r, out);
      return;
    }
    Bytes payload = r.payload;
    payload[2] = 3U;  // xlView, after the u16 flags
    reader_test_support::AppendRecord(out, r.type, payload);
  }));
  EXPECT_EQ(unknown_mode.skipped_feature_count, 1U);
  EXPECT_EQ(unknown_mode.workbook.sheet(0).view().view_mode, "");

  // A second view: window 5 of a one-window book is kept as an extra view; window 0 replaces the first view.
  const auto with_second_view = [&](std::uint32_t window) {
    Bytes begin;
    return WithFirstSheet(control, [&, window](const test::IndexedRecord& r, Bytes& out) {
      append(r, out);
      if (r.type == kBrtBeginWsView) {
        begin = r.payload;
      } else if (r.type == kBrtEndWsView) {
        reader_test_support::AppendRecord(out, kBrtBeginWsView, WithWindow(begin, window));
        reader_test_support::AppendRecord(out, kBrtSel, SelectC3());
        reader_test_support::AppendRecord(out, kBrtEndWsView, {});
      }
    });
  };
  const XlsbReadResult past = ReadXlsb(with_second_view(5U));
  EXPECT_EQ(past.skipped_feature_count, 0U);
  EXPECT_NE(past.workbook.sheet(0).view().extra_views_xml.find("workbookViewId=\"5\""), std::string::npos);
  ASSERT_EQ(past.workbook.sheet(0).view().selections.size(), 1U);
  EXPECT_EQ(past.workbook.sheet(0).view().selections[0].active_cell, "B2");

  const XlsbReadResult repeated = ReadXlsb(with_second_view(0U));
  EXPECT_EQ(repeated.skipped_feature_count, 0U);
  EXPECT_TRUE(repeated.workbook.sheet(0).view().extra_views_xml.empty());
  ASSERT_EQ(repeated.workbook.sheet(0).view().selections.size(), 1U);
  EXPECT_EQ(repeated.workbook.sheet(0).view().selections[0].active_cell, "C3");
  EXPECT_TRUE(repeated.workbook.sheet(0).view().tab_selected);
}

/// Whether each worksheet part's BrtBeginWsView carries fSelected (0x40), in part order.
std::vector<bool> SelectedFlags(const Bytes& package) {
  std::vector<bool> out;
  for (const auto& [part, records] : ViewRecords(package)) {
    for (const auto& [type, payload] : records) {
      if (type == kBrtBeginWsView && payload.size() >= 2U) {
        out.push_back((payload[0] & 0x40U) != 0U);
        break;
      }
    }
  }
  return out;
}

Workbook TwoSheetBook() {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet2");
  return wb;
}

// A book with no selected tab saves its active tab selected, as Excel's open rule selects it, so the first save
// and the save after a reload agree.
TEST(XlsbParitySheetView, FirstSaveSelectsTheActiveTabAsAReloadDoes) {
  const Workbook wb = TwoSheetBook();
  ASSERT_FALSE(wb.sheet(0).view().tab_selected);
  ASSERT_FALSE(wb.sheet(1).view().tab_selected);
  const Bytes first = WriteXlsb(wb);
  EXPECT_EQ(SelectedFlags(first), (std::vector<bool>{true, false}));
  EXPECT_EQ(SelectedFlags(WriteXlsb(ReadXlsb(first).workbook)), SelectedFlags(first));

  auto xlsx = write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();
  const std::optional<Bytes> sheet1 = test::ReadPart(xlsx.value(), "xl/worksheets/sheet1.xml");
  const std::optional<Bytes> sheet2 = test::ReadPart(xlsx.value(), "xl/worksheets/sheet2.xml");
  ASSERT_TRUE(sheet1.has_value());
  ASSERT_TRUE(sheet2.has_value());
  EXPECT_NE(std::string(sheet1->begin(), sheet1->end()).find("tabSelected=\"1\""), std::string::npos);
  EXPECT_EQ(std::string(sheet2->begin(), sheet2->end()).find("tabSelected"), std::string::npos);
}

// A book that selects any tab saves its selection as it stands, even when the active tab is not among it.
TEST(XlsbParitySheetView, ASelectedTabIsKeptWhenTheActiveTabIsNotSelected) {
  Workbook wb = TwoSheetBook();
  wb.sheet(1).mutable_view().tab_selected = true;
  ASSERT_EQ(wb.active_sheet(), 0U);
  EXPECT_EQ(SelectedFlags(WriteXlsb(wb)), (std::vector<bool>{false, true}));
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
