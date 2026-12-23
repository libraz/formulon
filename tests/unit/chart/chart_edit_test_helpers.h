#pragma once

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

#include <algorithm>
#include <cmath>
#include <cstdint>
#include <cstdio>
#include <regex>
#include <string>
#include <tuple>
#include <utility>
#include <vector>

#include "chart/chart_cache.h"
#include "chart/chart_edit.h"
#include "chart/chart_model.h"
#include "chart/chart_ns.h"
#include "chart/chart_template.h"
#include "drawing/drawing_edit.h"
#include "drawing/drawing_xml.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/ooxml/part_dom.h"
#include "io/ooxml_defs.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "io/xml_utils.h"
#include "passthrough_part.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "styles.h"
#include "unknown_relationship.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace chart_edit_test {

using Code = FormulonErrorCode;
using D = ChartSeriesDirection;
using H = ChartHeaderMode;
using K = ChartInsertKind;

inline ColorSpec RgbColor(std::uint32_t argb) {
  ColorSpec spec;
  spec.kind = ColorSpec::Kind::kRgb;
  spec.rgb = argb;
  return spec;
}

inline DrawingColor Dc(const ColorSpec& base) {
  DrawingColor color;
  color.base = base;
  return color;
}

/// The Rgb value of a colour; unset for no colour or a Theme colour.
inline std::optional<std::uint32_t> Argb(const std::optional<DrawingColor>& color) {
  if (!color || color->base.kind != ColorSpec::Kind::kRgb) {
    return std::nullopt;
  }
  return color->base.rgb;
}

inline std::optional<std::uint32_t> Argb(const std::optional<ColorSpec>& color) {
  if (!color || color->kind != ColorSpec::Kind::kRgb) {
    return std::nullopt;
  }
  return color->rgb;
}

inline std::vector<std::uint8_t> ReadFileBytes(const std::string& path) {
  std::vector<std::uint8_t> out;
  FILE* file = std::fopen(path.c_str(), "rb");
  if (file == nullptr) {
    ADD_FAILURE() << "could not open fixture: " << path;
    return out;
  }
  std::fseek(file, 0, SEEK_END);
  const long size = std::ftell(file);
  std::fseek(file, 0, SEEK_SET);
  if (size > 0) {
    out.resize(static_cast<std::size_t>(size));
    if (std::fread(out.data(), 1, out.size(), file) != out.size()) {
      out.clear();
    }
  }
  std::fclose(file);
  return out;
}

inline Workbook LoadFixture(const std::string& name) {
  const std::vector<std::uint8_t> bytes = ReadFileBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/" + name);
  Workbook wb = Workbook::create_empty();
  const io::ByteSpan span{bytes.data(), bytes.size()};
  if (name.substr(name.size() - 5) == ".xlsb") {
    auto read = io::xlsb::read_xlsb(span);
    EXPECT_TRUE(static_cast<bool>(read));
    if (read) {
      wb = std::move(read.value().workbook);
    }
  } else {
    auto read = io::read_ooxml(span);
    EXPECT_TRUE(static_cast<bool>(read));
    if (read) {
      wb = std::move(read.value().workbook);
    }
  }
  wb.set_excel_profile(mac_365_ja_jp_profile());
  return wb;
}

inline Workbook OoxmlRoundTrip(const Workbook& wb) {
  auto saved = io::write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message);
  if (!saved) {
    return Workbook::create_empty();
  }
  const io::ByteSpan span{saved.value().data(), saved.value().size()};
  auto read = io::read_ooxml(span);
  EXPECT_TRUE(static_cast<bool>(read)) << (read ? "" : read.error().message);
  return read ? std::move(read.value().workbook) : Workbook::create_empty();
}

struct Located {
  std::size_t sheet = 0;
  std::uint32_t id = 0;
  std::string path;
};

/// The chart whose part is `part` (`xl/charts/chartN.xml`), or the first chart when empty.
inline Located Find(const Workbook& wb, const std::string& part = {}) {
  auto all = all_chart_parts(wb);
  EXPECT_TRUE(static_cast<bool>(all));
  if (all) {
    for (const SheetChartPartRef& e : all.value()) {
      if (part.empty() || e.ref.part_path == part) {
        return Located{e.sheet, e.ref.object_id, e.ref.part_path};
      }
    }
  }
  ADD_FAILURE() << "no chart " << part;
  return {};
}

inline std::string PartText(const Workbook& wb, const std::string& path) {
  const PassthroughPart* part = io::ooxml::find_passthrough_part(wb, path);
  EXPECT_NE(part, nullptr) << path;
  return part == nullptr ? std::string() : std::string(part->bytes.begin(), part->bytes.end());
}

/// A display patch that sets `blanks` and `vis`; an absent value clears its element.
inline ChartDisplayPatch DisplayOf(ChartBlanksAs blanks, Tri vis) {
  ChartDisplayPatch p;
  p.blanks_as = blanks == ChartBlanksAs::kAbsent ? ChartPatchField<ChartBlanksAs>::Clear()
                                                 : ChartPatchField<ChartBlanksAs>::Set(blanks);
  p.plot_vis_only =
      vis == Tri::kAbsent ? ChartPatchField<bool>::Clear() : ChartPatchField<bool>::Set(vis == Tri::kTrue);
  return p;
}

inline std::vector<std::pair<std::string, std::vector<std::uint8_t>>> Parts(const Workbook& wb) {
  std::vector<std::pair<std::string, std::vector<std::uint8_t>>> out;
  for (const PassthroughPart& p : wb.passthrough_parts()) {
    out.emplace_back(p.path, p.bytes);
  }
  return out;
}

/// The `n`th substring from `open` through `close` (inclusive).
inline std::string Between(const std::string& text, const std::string& open, const std::string& close, int n = 0) {
  std::size_t at = 0;
  for (int i = 0; i <= n; ++i) {
    at = text.find(open, i == 0 ? 0 : at + 1);
    if (at == std::string::npos) {
      return {};
    }
  }
  const std::size_t end = text.find(close, at);
  return end == std::string::npos ? std::string() : text.substr(at, end + close.size() - at);
}

inline std::size_t CountOf(const std::string& text, const std::string& needle) {
  std::size_t n = 0;
  for (std::size_t at = text.find(needle); at != std::string::npos; at = text.find(needle, at + 1)) {
    ++n;
  }
  return n;
}

inline std::string NoUid(const std::string& text) {
  return std::regex_replace(text, std::regex("<c16:uniqueId val=\"[^\"]*\"/>"), "<c16:uniqueId/>");
}

/// Equal and non-empty, so a missing element cannot pass vacuously.
inline void ExpectSameForm(const std::string& got, const std::string& want) {
  EXPECT_FALSE(want.empty());
  EXPECT_EQ(got, want);
}

inline bool NoRefresh(const Workbook& wb) {
  auto got = refreshed_chart_parts(wb);
  return got && got.value().empty();
}

template <typename T>
T Must(Expected<T, Error> got) {
  EXPECT_TRUE(static_cast<bool>(got)) << (got ? "" : got.error().message);
  return got ? std::move(got.value()) : T{};
}

inline void MustOk(const Expected<void, Error>& got) {
  EXPECT_TRUE(static_cast<bool>(got)) << (got ? "" : got.error().message);
}

template <typename E>
void ExpectCode(const E& got, Code code) {
  ASSERT_FALSE(static_cast<bool>(got));
  EXPECT_EQ(got.error().code, code) << got.error().message;
}

/// Sheet1: A1 blank, B1:D1 names, A2:A5 text categories, B2:D5 numbers, F1:G5 scatter pairs.
inline Workbook GridBook() {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  Sheet& s = wb.sheet(0);
  const char* names[] = {"S1", "S2", "S3"};
  const char* cats[] = {"a", "b", "c", "d"};
  for (std::uint32_t c = 0; c < 3; ++c) {
    s.set_cell_text(0, c + 1, names[c]);
  }
  for (std::uint32_t r = 0; r < 4; ++r) {
    s.set_cell_text(r + 1, 0, cats[r]);
    for (std::uint32_t c = 0; c < 3; ++c) {
      s.set_cell_value(r + 1, c + 1, Value::number(static_cast<double>((r + 1) * (c + 2))));
    }
    s.set_cell_value(r + 1, 5, Value::number(static_cast<double>(r * 3)));
    s.set_cell_value(r + 1, 6, Value::number(static_cast<double>(r * r)));
  }
  s.set_cell_text(0, 5, "X");
  s.set_cell_text(0, 6, "Y");
  return wb;
}

inline std::uint32_t Insert(Workbook& wb, K kind, ChartGrouping grouping = ChartGrouping::kClustered,
                            const std::string& source = "Sheet1!$A$1:$D$5") {
  ChartInsertOptions o;
  o.kind = kind;
  o.grouping = grouping;
  o.source = kind == K::kScatter && source == "Sheet1!$A$1:$D$5" ? "Sheet1!$F$1:$G$5" : source;
  return Must(insert_chart(wb, 0, o));
}

}  // namespace chart_edit_test
}  // namespace formulon
