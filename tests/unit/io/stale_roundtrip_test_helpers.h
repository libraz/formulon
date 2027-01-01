#pragma once

#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <map>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_set>
#include <utility>
#include <vector>

#include "cell.h"
#include "eval/dep_graph.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "eval/scheduler.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/ooxml/zip_part_writer.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/sheet_record_flags.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "style_region.h"
#include "style_resolve.h"
#include "styles.h"
#include "support/ooxml_package_fixture.h"
#include "utils/a1_ref.h"
#include "value.h"
#include "workbook.h"
#include "xlsb/ptg_codec_udf_call_test_helpers.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace stale_roundtrip_test {

using CellSet = std::unordered_set<eval::CellNodeId, eval::CellNodeIdHash>;

inline std::vector<std::uint8_t> ReadFixture(const std::string& name, const std::string& category = "stale") {
  const std::string path = std::string(FORMULON_FIXTURES_DIR) + "/excel/" + category + "/" + name;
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

inline Workbook Load(const std::vector<std::uint8_t>& bytes, bool sax = false,
                     std::optional<ExcelProfile> profile = std::nullopt) {
  const io::ByteSpan span{bytes.data(), bytes.size()};
  io::ReadOptions options;
  options.profile = profile;
  auto result = sax ? io::internal::ReadOoxmlWithSaxThresholdForTesting(span, 0U) : io::read_ooxml(span, options);
  EXPECT_TRUE(static_cast<bool>(result)) << (result ? "" : result.error().message());
  return result ? std::move(result.value().workbook) : Workbook::create_empty();
}

inline std::vector<std::uint8_t> Save(const Workbook& wb) {
  auto saved = io::write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message());
  return saved ? std::move(saved.value()) : std::vector<std::uint8_t>{};
}

inline Workbook LoadXlsb(const std::vector<std::uint8_t>& bytes, std::optional<ExcelProfile> profile = std::nullopt) {
  io::ReadOptions options;
  options.profile = profile;
  auto result = io::xlsb::read_xlsb(io::ByteSpan{bytes.data(), bytes.size()}, options);
  EXPECT_TRUE(static_cast<bool>(result)) << (result ? "" : result.error().message());
  return result ? std::move(result.value().workbook) : Workbook::create_empty();
}

inline std::vector<std::uint8_t> SaveXlsb(const Workbook& wb) {
  auto saved = io::xlsb::write_xlsb(wb);
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message());
  return saved ? std::move(saved.value()) : std::vector<std::uint8_t>{};
}

inline std::string Part(const std::vector<std::uint8_t>& bytes, const char* path) {
  io::ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(io::ByteSpan{bytes.data(), bytes.size()})));
  auto part = zip.read_entry(path);
  EXPECT_TRUE(static_cast<bool>(part)) << path;
  return part ? std::string(part.value().begin(), part.value().end()) : std::string();
}

// The opening `<f ...>` tag of the cell `ref` in `sheet_xml`, or empty.
inline std::string FormulaTag(const std::string& sheet_xml, const std::string& ref) {
  const std::size_t cell = sheet_xml.find("<c r=\"" + ref + "\"");
  if (cell == std::string::npos) {
    return {};
  }
  const std::size_t close = sheet_xml.find("</c>", cell);
  const std::size_t f = sheet_xml.find("<f", cell);
  if (f == std::string::npos || f > close) {
    return {};
  }
  return sheet_xml.substr(f, sheet_xml.find('>', f) - f + 1U);
}

inline bool MarkedCa(const std::string& sheet_xml, const std::string& ref) {
  return FormulaTag(sheet_xml, ref).find("ca=\"1\"") != std::string::npos;
}

inline eval::CellNodeId Node(std::uint16_t sheet, std::uint32_t row, std::uint32_t col) {
  return eval::CellNodeId{sheet, row, col};
}

inline double Number(const Workbook& wb, std::size_t sheet, std::uint32_t row, std::uint32_t col) {
  const Value v = wb.sheet(sheet).resolve_cell_value(row, col);
  EXPECT_TRUE(v.is_number()) << "sheet " << sheet << " row " << row << " col " << col;
  return v.is_number() ? v.as_number() : -1.0;
}

// A one-sheet package with `<calcPr calc_pr/>` (none when empty) and `sheet_data` as its cells. An Excel-saved one
// also carries the `<fileVersion>` and calc features an Excel save writes.
inline std::vector<std::uint8_t> BuildPackage(bool excel_saved, std::string_view calc_pr, std::string_view sheet_data,
                                              std::string_view sheet_name, std::string_view metadata_xml) {
  const std::string decl = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";
  const std::string rels_ns = "http://schemas.openxmlformats.org/package/2006/relationships";
  const std::string doc_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  io::ZipWriterGuard writer;
  EXPECT_TRUE(writer.init());
  const auto add = [&writer](const char* path, const std::string& body) {
    EXPECT_TRUE(static_cast<bool>(io::AddPart(writer.get(), path, body)));
  };
  add("[Content_Types].xml",
      decl +
          "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
          "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
          "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
          "<Override PartName=\"/xl/workbook.xml\" "
          "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"
          "<Override PartName=\"/xl/worksheets/sheet1.xml\" "
          "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/></Types>");
  add("_rels/.rels", decl + "<Relationships xmlns=\"" + rels_ns + "\"><Relationship Id=\"rId1\" Type=\"" + doc_rel +
                         "/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
  add("xl/workbook.xml",
      decl +
          "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
          "xmlns:r=\"" +
          doc_rel + "\">" + (excel_saved ? std::string(test::kExcelSavedFileVersionXml) : std::string()) +
          "<sheets><sheet name=\"" + std::string(sheet_name) + "\" sheetId=\"1\" r:id=\"rId1\"/></sheets>" +
          (calc_pr.empty() ? std::string() : "<calcPr " + std::string(calc_pr) + "/>") +
          (excel_saved ? std::string(test::kExcelSavedCalcFeaturesXml) : std::string()) + "</workbook>");
  add("xl/_rels/workbook.xml.rels", decl + "<Relationships xmlns=\"" + rels_ns +
                                        "\"><Relationship Id=\"rId1\" Type=\"" + doc_rel +
                                        "/worksheet\" Target=\"worksheets/sheet1.xml\"/></Relationships>");
  add("xl/worksheets/sheet1.xml", decl +
                                      "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
                                      "<sheetData>" +
                                      std::string(sheet_data) + "</sheetData></worksheet>");
  if (!metadata_xml.empty()) {
    add("xl/metadata.xml", decl + std::string(metadata_xml));
  }
  auto out = io::FinalizeArchive(writer, "stale_roundtrip_test");
  EXPECT_TRUE(static_cast<bool>(out));
  return out ? std::move(out.value()) : std::vector<std::uint8_t>{};
}

// The package as an Excel save writes it.
inline std::vector<std::uint8_t> Package(std::string_view calc_pr, std::string_view sheet_data,
                                         std::string_view sheet_name = "Sheet1", std::string_view metadata_xml = {}) {
  return BuildPackage(true, calc_pr, sheet_data, sheet_name, metadata_xml);
}

namespace udf_wire = io::xlsb::ptg_codec_udf_call_test_support;

enum class SaveFormat { kXlsx, kXlsb };

inline void Enter(Workbook& wb, std::uint32_t row, std::uint32_t col, const char* formula) {
  const auto entered = wb.set_cell_formula(0U, row, col, formula);
  EXPECT_TRUE(static_cast<bool>(entered)) << formula << ": " << (entered ? "" : entered.error().message());
}

inline void Recalc(Workbook& wb) {
  const auto result = wb.recalc(eval::default_registry());
  EXPECT_TRUE(static_cast<bool>(result)) << (result ? "" : result.error().message());
}

// The recalculate-on-open marks one save of `wb` writes on its first sheet: `ca="1"` and `aca="1"` in `.xlsx`,
// fAlwaysCalc on the cell record and on the BrtArrFmla in `.xlsb`.
class SavedMarks {
 public:
  SavedMarks(const Workbook& wb, SaveFormat format) : format_(format) {
    if (format_ == SaveFormat::kXlsx) {
      sheet_xml_ = Part(Save(wb), "xl/worksheets/sheet1.xml");
    } else {
      sheet_bin_ = udf_wire::ReadPart(SaveXlsb(wb), "xl/worksheets/sheet1.bin");
      cells_ = udf_wire::FormulaCells(sheet_bin_, __LINE__);
    }
  }

  // The formula record of the cell at (`row`, `col`) is marked recalculated on open.
  bool ca(std::uint32_t row, std::uint32_t col) const {
    if (format_ == SaveFormat::kXlsx) {
      const std::string tag = Tag(row, col);
      return tag.find(" ca=\"1\"") != std::string::npos;
    }
    const auto it = cells_.find(udf_wire::CellKey{row, col});
    if (it == cells_.end()) {
      ADD_FAILURE() << "no formula record at " << a1::encode_a1(row, col);
      return false;
    }
    return (it->second.flags & io::xlsb::kFmlaAlwaysCalc) != 0U;
  }

  // The array formula anchored at (`row`, `col`) is marked always calculated.
  bool aca(std::uint32_t row, std::uint32_t col) const {
    if (format_ == SaveFormat::kXlsx) {
      return Tag(row, col).find(" aca=\"1\"") != std::string::npos;
    }
    const std::optional<udf_wire::FormulaWire> wire =
        udf_wire::ArrayFormulaWire(sheet_bin_, udf_wire::CellKey{row, col});
    return wire.has_value() && (wire->flags & io::xlsb::kArrFmlaAlwaysCalc) != 0U;
  }

  // The `.xlsx` opening `<f ...>` tag of the cell at (`row`, `col`).
  std::string Tag(std::uint32_t row, std::uint32_t col) const {
    const std::string tag = FormulaTag(sheet_xml_, a1::encode_a1(row, col));
    EXPECT_FALSE(tag.empty()) << "no formula at " << a1::encode_a1(row, col);
    return tag;
  }

 private:
  SaveFormat format_;
  std::string sheet_xml_;
  std::vector<std::uint8_t> sheet_bin_;
  std::map<udf_wire::CellKey, udf_wire::FormulaWire> cells_;
};

inline Workbook StaleArrayAnchors() {
  Workbook wb = Workbook::create();
  wb.set_calc_mode(CalcMode::kManual);
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 25U, Value::number(3.0))));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 25U, Value::number(2.0))));
  Enter(wb, 0U, 5U, "=SEQUENCE(Z1)");
  EXPECT_TRUE(static_cast<bool>(wb.set_array_formula(0U, 4U, 5U, 1U, 1U, "=SUM(Z1*{1,1})")));
  Enter(wb, 6U, 5U, "=SEQUENCE(Z1-2)");
  Enter(wb, 8U, 5U, "=Z1+1");
  Enter(wb, 10U, 5U, "=SEQUENCE(Z2)");
  EXPECT_TRUE(static_cast<bool>(wb.set_array_formula(0U, 13U, 5U, 1U, 1U, "=SUM(Z2*{1,1})")));
  Enter(wb, 15U, 5U, "=SEQUENCE(Z2-1)");
  Enter(wb, 17U, 5U, "=Z2+1");
  Recalc(wb);
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 25U, Value::number(4.0))));
  return wb;
}

}  // namespace stale_roundtrip_test
}  // namespace formulon
