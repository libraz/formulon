//
// A cell format edit over a text formatted in parts, against the books Mac Excel 365 saved before and after each edit.

#include "cell_run_fonts.h"

#include <cstddef>
#include <cstdint>
#include <optional>
#include <ostream>
#include <string>
#include <utility>
#include <vector>

#include "cell.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "row_cells.h"
#include "sheet.h"
#include "style_capture_bytes.h"
#include "style_region.h"
#include "styles.h"
#include "support/roundtrip_symmetry.h"
#include "text_run.h"
#include "workbook.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace {

using Bytes = std::vector<std::uint8_t>;

constexpr StyleRect kA1{0U, 0U, 0U, 0U};

Workbook Load(const std::string& name) {
  const Bytes source = test::read_file_bytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/cell_text_runs/" + name);
  io::ReadOptions options;
  options.profile = mac_365_ja_jp_profile();
  auto read = io::read_ooxml(io::ByteSpan{source.data(), source.size()}, options);
  EXPECT_TRUE(static_cast<bool>(read)) << (read ? "" : read.error().message());
  return read ? std::move(read.value().workbook) : Workbook::create();
}

/// The string items with runs that a save of `wb` writes.
std::string Items(const Workbook& wb) {
  auto written = io::write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(written)) << (written ? "" : written.error().message());
  if (!written) {
    return {};
  }
  io::ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(io::ByteSpan{written.value().data(), written.value().size()})));
  auto part = zip.read_entry("xl/sharedStrings.xml");
  if (!part) {
    return {};
  }
  const std::string xml(part.value().begin(), part.value().end());
  std::string out;
  for (std::size_t at = xml.find("<si><r>"); at != std::string::npos; at = xml.find("<si><r>", at + 1U)) {
    out += xml.substr(at, xml.find("</si>", at) + 5U - at);
  }
  return out;
}

std::uint32_t XfOfA1(const Workbook& wb) {
  const Cell* cell = wb.sheet(0).cell_at(0U, 0U);
  EXPECT_NE(cell, nullptr);
  return cell == nullptr ? 0U : cell->xf_index;
}

struct EditCase {
  const char* name;
  const char* before;
  const char* after;
};

void PrintTo(const EditCase& edit, std::ostream* out) {
  *out << edit.name;
}

class CellRunFonts : public ::testing::TestWithParam<EditCase> {
 protected:
  void SetUp() override {
    before_.emplace(Load(GetParam().before));
    after_.emplace(Load(GetParam().after));
    // The formats of the saved book, so an edit gives A1 the very format Excel gave it.
    before_->mutable_styles() = after_->styles();
    saved_ = Items(*after_);
    ASSERT_FALSE(saved_.empty());
    ASSERT_NE(Items(*before_), saved_);
  }

  std::optional<Workbook> before_;
  std::optional<Workbook> after_;
  std::string saved_;
};

TEST_P(CellRunFonts, TheRunsAreTheOnesExcelSaved) {
  ASSERT_TRUE(static_cast<bool>(before_->set_cell_xf_index(0U, 0U, 0U, XfOfA1(*after_))));
  EXPECT_EQ(Items(*before_), saved_);
}

TEST_P(CellRunFonts, ARangeOrColumnEditDoesTheSame) {
  for (const StyleRect& rect : {StyleRect{0U, 0U, 3U, 3U}, StyleRect{0U, 0U, Sheet::kMaxRows - 1U, 0U}}) {
    Workbook wb = Load(GetParam().before);
    wb.mutable_styles() = after_->styles();
    ASSERT_TRUE(static_cast<bool>(wb.remap_range_style(0U, rect, {XfRemap{0U, XfOfA1(*after_)}})));
    EXPECT_EQ(Items(wb), saved_);
  }
}

TEST_P(CellRunFonts, ACaptureBringsTheRunsBack) {
  const std::string original = Items(*before_);
  auto capture = before_->snapshot_range_style(0U, kA1);
  ASSERT_TRUE(static_cast<bool>(capture));
  ASSERT_TRUE(static_cast<bool>(before_->set_range_xf_index(0U, kA1, XfOfA1(*after_))));
  ASSERT_TRUE(static_cast<bool>(before_->restore_range_style(0U, capture.value().data(), capture.value().size())));
  EXPECT_EQ(Items(*before_), original);
  EXPECT_EQ(XfOfA1(*before_), 0U);
}

INSTANTIATE_TEST_SUITE_P(
    Edits, CellRunFonts,
    ::testing::Values(
        EditCase{"bold", "runs.xlsx", "runs_bold.xlsx"}, EditCase{"color", "runs.xlsx", "runs_color.xlsx"},
        EditCase{"font_name", "runs.xlsx", "runs_font_name.xlsx"}, EditCase{"style", "runs.xlsx", "runs_style.xlsx"},
        EditCase{"style_over_names", "run_names.xlsx", "run_names_style.xlsx"},
        EditCase{"style_over_sizes", "run_sizes.xlsx", "run_sizes_style.xlsx"},
        EditCase{"bold_joins_equal_runs", "middle_without_font_saved.xlsx", "middle_without_font_bold.xlsx"},
        EditCase{"style_joins_every_run", "middle_without_font_saved.xlsx", "middle_without_font_style.xlsx"}),
    [](const ::testing::TestParamInfo<EditCase>& param_info) { return std::string(param_info.param.name); });

TEST(CellRunFontEdits, AnEditThatKeepsTheFontKeepsTheRuns) {
  Workbook wb = Load("middle_without_font_saved.xlsx");
  const std::string original = Items(wb);
  CellXf wrapped = wb.styles().cell_xfs.front();
  wrapped.wrap_text = true;
  wrapped.has_alignment = true;
  const std::uint32_t xf = intern_cell_xf(wb.mutable_styles(), wrapped);
  ASSERT_NE(xf, 0U);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_xf_index(0U, 0U, 0U, xf)));
  // Its last two runs have equal fonts and stay two.
  EXPECT_EQ(Items(wb), original);
}

TEST(CellRunFontEdits, AStyleWithoutAFontKeepsTheRuns) {
  Workbook wb = Load("runs.xlsx");
  const std::string original = Items(wb);
  StylesTable& styles = wb.mutable_styles();
  CellXf style = styles.cell_style_xfs.front();
  style.apply_font = false;
  styles.cell_style_xfs.push_back(style);
  CellXf cell = styles.cell_xfs.front();
  cell.xf_id = static_cast<std::uint32_t>(styles.cell_style_xfs.size() - 1U);
  const std::uint32_t xf = intern_cell_xf(styles, cell);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_xf_index(0U, 0U, 0U, xf)));
  EXPECT_EQ(Items(wb), original);
}

TEST(CellRunFontEdits, ACaptureLeavesAnotherTextAlone) {
  Workbook wb = Load("runs.xlsx");
  auto capture = wb.snapshot_range_style(0U, kA1);
  ASSERT_TRUE(static_cast<bool>(capture));
  const std::vector<std::uint8_t> bytes = std::move(capture.value());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, 0U, "alpha beta gamma")));
  ASSERT_TRUE(static_cast<bool>(wb.restore_range_style(0U, bytes.data(), bytes.size())));
  EXPECT_TRUE(wb.sheet(0).cell_at(0U, 0U)->format_runs().empty());

  TextRun bold;
  bold.text = "other";
  bold.font = wb.styles().fonts.front();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, 0U, bold.text)));
  wb.sheet(0).set_cell_format_runs(0U, 0U, {bold});
  ASSERT_TRUE(static_cast<bool>(wb.restore_range_style(0U, bytes.data(), bytes.size())));
  ASSERT_EQ(wb.sheet(0).cell_at(0U, 0U)->format_runs().size(), 1U);
  EXPECT_EQ(wb.sheet(0).cell_at(0U, 0U)->format_runs().front().text, "other");
}

TEST(CellRunFontEdits, ACutShortCaptureIsRefused) {
  Workbook wb = Load("runs.xlsx");
  const std::string original = Items(wb);
  auto capture = wb.snapshot_range_style(0U, kA1);
  ASSERT_TRUE(static_cast<bool>(capture));
  const std::vector<std::uint8_t>& bytes = capture.value();
  for (std::size_t size = 0; size < bytes.size(); ++size) {
    EXPECT_FALSE(static_cast<bool>(wb.restore_range_style(0U, bytes.data(), size))) << size;
  }
  EXPECT_EQ(Items(wb), original);
  EXPECT_TRUE(static_cast<bool>(wb.restore_range_style(0U, bytes.data(), bytes.size())));
}

TEST(CellRunFontEdits, ARunListNoCellHoldsIsRefused) {
  const auto accepted = [](std::vector<TextRun> runs, std::uint32_t row = 0U) {
    std::vector<std::uint8_t> bytes;
    append_cell_runs(bytes, {CellRuns{row, 0U, std::move(runs)}});
    ByteReader in(bytes.data(), bytes.size());
    std::vector<CellRuns> out;
    return read_cell_runs(in, kA1, out) && in.at_end();
  };
  FontRecord font;
  font.name = "Arial";
  font.scheme = 2U;
  const TextRun plain{"a", std::nullopt};
  EXPECT_TRUE(accepted({plain, TextRun{"b", font}}));
  EXPECT_FALSE(accepted({plain, TextRun{"b", font}}, 1U));
  EXPECT_FALSE(accepted({}));
  EXPECT_FALSE(accepted({plain}));
  EXPECT_FALSE(accepted({TextRun{"b", font}, plain}));
  EXPECT_FALSE(accepted({TextRun{"", font}}));
  EXPECT_FALSE(accepted({TextRun{"\x81", font}}));
  font.scheme = 3U;
  EXPECT_FALSE(accepted({TextRun{"b", font}}));
}

TEST(CellRunFontEdits, LoadingAFormattedCellIsNotAnEdit) {
  const Workbook wb = Load("runs_bold.xlsx");
  auto saved = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(saved));
  io::ReadOptions options;
  options.profile = mac_365_ja_jp_profile();
  auto read = io::xlsb::read_xlsb(io::ByteSpan{saved.value().data(), saved.value().size()}, options);
  ASSERT_TRUE(static_cast<bool>(read));
  EXPECT_EQ(Items(read.value().workbook), Items(wb));
}

}  // namespace
}  // namespace formulon
