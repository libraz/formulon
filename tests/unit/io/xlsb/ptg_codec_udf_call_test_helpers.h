#pragma once

#include <cstddef>
#include <cstdint>
#include <map>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "eval/host_call.h"
#include "eval/host_functions.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "pugixml.hpp"
#include "support/roundtrip_symmetry.h"
#include "utils/structured_log.h"
#include "value.h"
#include "workbook.h"
#include "writer_test_helpers.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon::io::xlsb::ptg_codec_udf_call_test_support {

using CellKey = std::pair<std::uint32_t, std::uint32_t>;

constexpr std::uint16_t kFormulaAlwaysCalc = 0x0002U;

struct FormulaWire {
  std::uint16_t flags = 0;
  std::vector<std::uint8_t> rgce;
  std::vector<std::uint8_t> rgcb;
};

inline std::string FixturePath(std::string_view extension) {
  return std::string(FORMULON_FIXTURES_DIR) + "/excel/host_functions/excel_saved/udf_calls" + std::string(extension);
}

inline Workbook LoadFixture(std::string_view extension) {
  const std::string path = FixturePath(extension);
  const std::vector<std::uint8_t> bytes = test::read_file_bytes(path);
  if (bytes.empty()) {
    return Workbook::create_empty();
  }
  if (extension == ".xlsb") {
    auto loaded = read_xlsb(ByteSpan{bytes.data(), bytes.size()});
    EXPECT_TRUE(static_cast<bool>(loaded)) << path << ": " << (loaded ? "" : loaded.error().message());
    if (!loaded) {
      return Workbook::create_empty();
    }
    return std::move(loaded.value().workbook);
  }
  auto loaded = io::read_ooxml(ByteSpan{bytes.data(), bytes.size()});
  EXPECT_TRUE(static_cast<bool>(loaded)) << path << ": " << (loaded ? "" : loaded.error().message());
  if (!loaded) {
    return Workbook::create_empty();
  }
  return std::move(loaded.value().workbook);
}

inline std::vector<std::uint8_t> ReadPart(const std::vector<std::uint8_t>& package, std::string_view name) {
  ZipReader zip;
  auto opened = zip.open(SpanOf(package));
  EXPECT_TRUE(static_cast<bool>(opened)) << name << ": " << (opened ? "" : opened.error().message());
  if (!opened) {
    return {};
  }
  auto part = zip.read_entry(name);
  EXPECT_TRUE(static_cast<bool>(part)) << name << ": " << (part ? "" : part.error().message());
  return part ? std::move(part.value()) : std::vector<std::uint8_t>{};
}

inline std::size_t CountEvent(std::string_view records, std::string_view event) {
  std::size_t count = 0U;
  std::size_t offset = 0U;
  while ((offset = records.find(event, offset)) != std::string_view::npos) {
    ++count;
    offset += event.size();
  }
  return count;
}

class StructuredLogCapture {
 public:
  StructuredLogCapture() {
    set_structured_log_sink(&Append, &records_);
    set_structured_log_min_level(StructuredLogLevel::kDebug);
  }
  ~StructuredLogCapture() {
    set_structured_log_sink(nullptr);
    set_structured_log_min_level(StructuredLogLevel::kOff);
  }

  StructuredLogCapture(const StructuredLogCapture&) = delete;
  StructuredLogCapture& operator=(const StructuredLogCapture&) = delete;

  const std::string& records() const { return records_; }

 private:
  static void Append(std::string_view record, void* user_data) { static_cast<std::string*>(user_data)->append(record); }

  std::string records_;
};

inline Expected<XlsbWriteResult, Error> WriteWithoutFormulaDowngradeLog(const Workbook& wb) {
  StructuredLogCapture capture;
  auto saved = write_xlsb_with_result(wb);
  EXPECT_EQ(CountEvent(capture.records(), "\"event\":\"xlsb.writer.formula_downgraded\""), 0U) << capture.records();
  EXPECT_EQ(CountEvent(capture.records(), "\"event\":\"xlsb.writer.array_formula_downgraded\""), 0U)
      << capture.records();
  return saved;
}

inline testing::AssertionResult CheckNoFormulaDowngrades(const Expected<XlsbWriteResult, Error>& saved, int line,
                                                         const char* file = __builtin_FILE()) {
  if (!saved) {
    return testing::AssertionFailure() << saved.error().message();
  }
  const testing::ScopedTrace trace(file, line, "XLSB write diagnostics");
  EXPECT_EQ(saved.value().diagnostics.downgraded_formula_count, 0U);
  return testing::AssertionSuccess();
}

struct FormulaHeader {
  std::uint32_t col;
  std::uint16_t flags;
  std::uint32_t cce;
};

inline std::optional<FormulaHeader> ReadFormulaHeader(ByteSpan& payload, std::uint16_t type) {
  auto col = read_u32(payload);
  if (!col || payload.size < 4U) {
    ADD_FAILURE() << "truncated formula cell header";
    return std::nullopt;
  }
  payload.data += 4U;  // iStyleRef / fPhShow
  payload.size -= 4U;
  if (type == static_cast<std::uint16_t>(XlsbRecordType::BrtFmlaNum)) {
    if (payload.size < 8U) {
      ADD_FAILURE() << "truncated numeric formula result";
      return std::nullopt;
    }
    payload.data += 8U;
    payload.size -= 8U;
  } else if (type == static_cast<std::uint16_t>(XlsbRecordType::BrtFmlaString)) {
    const auto value = read_xlwidestring(payload);
    if (!value) {
      ADD_FAILURE() << value.error().message();
      return std::nullopt;
    }
  } else {
    if (payload.size < 1U) {
      ADD_FAILURE() << "truncated boolean/error formula result";
      return std::nullopt;
    }
    payload.data += 1U;
    payload.size -= 1U;
  }

  const auto flags = read_u16(payload);
  const auto cce = read_u32(payload);
  if (!flags || !cce || cce.value() > payload.size) {
    ADD_FAILURE() << "truncated formula token stream";
    return std::nullopt;
  }
  return FormulaHeader{col.value(), flags.value(), cce.value()};
}

inline std::map<CellKey, FormulaWire> FormulaCells(const std::vector<std::uint8_t>& sheet_bin, int line,
                                                   const char* file = __builtin_FILE()) {
  const testing::ScopedTrace trace(file, line, "formula cells");
  std::map<CellKey, FormulaWire> out;
  std::uint32_t row = 0U;
  ByteSpan cursor{sheet_bin.data(), sheet_bin.size()};
  while (cursor.size != 0U) {
    const auto record = read_record(cursor);
    if (!record) {
      ADD_FAILURE() << record.error().message();
      return {};
    }
    if (record.value().type == static_cast<std::uint16_t>(XlsbRecordType::BrtRowHdr)) {
      ByteSpan payload = record.value().payload;
      const auto parsed_row = read_u32(payload);
      if (!parsed_row) {
        ADD_FAILURE() << parsed_row.error().message();
        return {};
      }
      row = parsed_row.value();
      continue;
    }
    const std::uint16_t type = record.value().type;
    if (type < static_cast<std::uint16_t>(XlsbRecordType::BrtFmlaString) ||
        type > static_cast<std::uint16_t>(XlsbRecordType::BrtFmlaError)) {
      continue;
    }

    ByteSpan payload = record.value().payload;
    const auto header = ReadFormulaHeader(payload, type);
    if (!header) {
      return {};
    }
    FormulaWire wire;
    wire.flags = header->flags;
    wire.rgce.assign(payload.data, payload.data + header->cce);
    payload.data += header->cce;
    payload.size -= header->cce;
    const auto cb = read_u32(payload);
    if (!cb || cb.value() > payload.size) {
      ADD_FAILURE() << "truncated formula extra data";
      return {};
    }
    wire.rgcb.assign(payload.data, payload.data + cb.value());
    out.emplace(CellKey{row, header->col}, std::move(wire));
  }
  return out;
}

inline std::optional<bool> XlsxFormulaHasFlag(const std::vector<std::uint8_t>& package, std::string_view cell_ref,
                                              const char* flag, int line, const char* file = __builtin_FILE()) {
  const testing::ScopedTrace trace(file, line, cell_ref);
  const std::vector<std::uint8_t> part = ReadPart(package, "xl/worksheets/sheet1.xml");
  if (part.empty()) {
    return std::nullopt;
  }
  pugi::xml_document doc;
  const pugi::xml_parse_result parsed = doc.load_buffer(part.data(), part.size());
  EXPECT_TRUE(parsed) << parsed.description();
  if (!parsed) {
    return std::nullopt;
  }
  for (pugi::xml_node row : doc.document_element().child("sheetData").children("row")) {
    for (pugi::xml_node cell : row.children("c")) {
      if (std::string_view(cell.attribute("r").as_string()) == cell_ref) {
        const pugi::xml_node formula = cell.child("f");
        EXPECT_TRUE(formula) << cell_ref;
        if (!formula) {
          return std::nullopt;
        }
        return std::string_view(formula.attribute(flag).as_string()) == "1";
      }
    }
  }
  ADD_FAILURE() << "no formula cell " << cell_ref;
  return std::nullopt;
}

inline std::optional<bool> XlsxFormulaHasCa(const std::vector<std::uint8_t>& package, std::string_view cell_ref,
                                            int line, const char* file = __builtin_FILE()) {
  return XlsxFormulaHasFlag(package, cell_ref, "ca", line, file);
}

// The tokens of the BrtArrFmla anchored at `anchor`; a dynamic-array cell's own record holds only PtgExp.
inline std::optional<FormulaWire> ArrayFormulaWire(const std::vector<std::uint8_t>& sheet_bin, CellKey anchor) {
  for (const FramedRecord& record : split_records(sheet_bin)) {
    if (record.type != static_cast<std::uint16_t>(XlsbRecordType::BrtArrFmla)) {
      continue;
    }
    ByteSpan payload = record.payload;
    auto row_first = read_u32(payload);
    auto row_last = read_u32(payload);
    auto col_first = read_u32(payload);
    auto col_last = read_u32(payload);
    auto flags = read_u8(payload);
    if (!row_first || !row_last || !col_first || !col_last || !flags) {
      ADD_FAILURE() << "truncated BrtArrFmla header";
      return std::nullopt;
    }
    if (CellKey{row_first.value(), col_first.value()} != anchor) {
      continue;
    }
    const auto cce = read_u32(payload);
    if (!cce || cce.value() > payload.size) {
      ADD_FAILURE() << "truncated BrtArrFmla token stream";
      return std::nullopt;
    }
    FormulaWire wire;
    wire.flags = flags.value();
    wire.rgce.assign(payload.data, payload.data + cce.value());
    payload.data += cce.value();
    payload.size -= cce.value();
    const auto cb = read_u32(payload);
    if (!cb || cb.value() > payload.size) {
      ADD_FAILURE() << "truncated BrtArrFmla extra data";
      return std::nullopt;
    }
    wire.rgcb.assign(payload.data, payload.data + cb.value());
    return wire;
  }
  ADD_FAILURE() << "no BrtArrFmla at row " << anchor.first << ", col " << anchor.second;
  return std::nullopt;
}

inline eval::HostCallOutcome ReturnOne(eval::HostCall& call, void*) {
  const auto result = call.set_result_value(Value::number(1.0));
  return result ? eval::HostCallOutcome::kOk : eval::HostCallOutcome::kFailed;
}

inline eval::HostFunctionSpec HostSpec(std::string name, bool recalc_always) {
  eval::HostFunctionSpec spec;
  spec.name = std::move(name);
  spec.recalc_always = recalc_always;
  spec.callback = &ReturnOne;
  spec.params.push_back(eval::HostParamSpec{"value", std::nullopt, eval::HostParamKind::kValue, false});
  return spec;
}

}  // namespace formulon::io::xlsb::ptg_codec_udf_call_test_support
