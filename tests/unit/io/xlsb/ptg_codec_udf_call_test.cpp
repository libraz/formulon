// Host-function calls stored as Excel's name-token + function-token forms.

#include <algorithm>
#include <array>
#include <cstddef>
#include <cstdint>
#include <map>
#include <memory>
#include <optional>
#include <set>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "cell.h"
#include "eval/function_registry.h"
#include "eval/host_call.h"
#include "eval/host_functions.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/frt_records.h"
#include "io/xlsb/ptg_reader.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "parser/ast_format.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "support/roundtrip_symmetry.h"
#include "utils/arena.h"
#include "utils/structured_log.h"
#include "value.h"
#include "workbook.h"
#include "writer_test_helpers.h"
#include "zip_repack_helpers.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace io {
namespace xlsb {
namespace {

using CellKey = std::pair<std::uint32_t, std::uint32_t>;

constexpr std::uint16_t kBrtBeginExternals = 353U;
constexpr std::uint16_t kBrtEndExternals = 354U;
constexpr std::uint16_t kBrtSupSelf = 357U;
constexpr std::uint16_t kBrtSupBookSrc = 355U;
constexpr std::uint16_t kBrtSupAddin = 667U;
constexpr std::uint16_t kBrtAddinName = static_cast<std::uint16_t>(XlsbRecordType::BrtSupAddinName);
constexpr std::uint16_t kBrtExternSheet = 362U;

struct FormulaWire {
  std::uint16_t flags = 0;
  std::vector<std::uint8_t> rgce;
  std::vector<std::uint8_t> rgcb;
};

struct Xti {
  std::uint32_t book = 0;
  std::int32_t first = 0;
  std::int32_t last = 0;
};

std::string FixturePath(std::string_view extension) {
  return std::string(FORMULON_FIXTURES_DIR) + "/excel/host_functions/excel_saved/udf_calls" + std::string(extension);
}

Workbook LoadFixture(std::string_view extension) {
  const std::string path = FixturePath(extension);
  const std::vector<std::uint8_t> bytes = test::read_file_bytes(path);
  if (bytes.empty()) {
    return Workbook::create_empty();
  }
  if (extension == ".xlsb") {
    auto loaded = read_xlsb(ByteSpan{bytes.data(), bytes.size()});
    EXPECT_TRUE(static_cast<bool>(loaded)) << path << ": " << (loaded ? "" : loaded.error().message);
    if (!loaded) {
      return Workbook::create_empty();
    }
    return std::move(loaded.value().workbook);
  }
  auto loaded = io::read_ooxml(ByteSpan{bytes.data(), bytes.size()});
  EXPECT_TRUE(static_cast<bool>(loaded)) << path << ": " << (loaded ? "" : loaded.error().message);
  if (!loaded) {
    return Workbook::create_empty();
  }
  return std::move(loaded.value().workbook);
}

std::vector<std::uint8_t> ReadPart(const std::vector<std::uint8_t>& package, std::string_view name) {
  ZipReader zip;
  auto opened = zip.open(SpanOf(package));
  EXPECT_TRUE(static_cast<bool>(opened)) << name << ": " << (opened ? "" : opened.error().message);
  if (!opened) {
    return {};
  }
  auto part = zip.read_entry(name);
  EXPECT_TRUE(static_cast<bool>(part)) << name << ": " << (part ? "" : part.error().message);
  return part ? std::move(part.value()) : std::vector<std::uint8_t>{};
}

std::vector<std::uint8_t> FrameBytes(const std::vector<std::uint8_t>& stream, const FramedRecord& record) {
  return std::vector<std::uint8_t>(stream.begin() + static_cast<std::ptrdiff_t>(record.begin),
                                   stream.begin() + static_cast<std::ptrdiff_t>(record.end));
}

std::size_t CountEvent(std::string_view records, std::string_view event) {
  std::size_t count = 0U;
  std::size_t offset = 0U;
  while ((offset = records.find(event, offset)) != std::string_view::npos) {
    ++count;
    offset += event.size();
  }
  return count;
}

std::vector<std::string> NameTexts(const std::vector<std::uint8_t>& workbook_bin) {
  std::vector<std::string> out;
  for (const FramedRecord& record : split_records(workbook_bin)) {
    if (record.type != static_cast<std::uint16_t>(XlsbRecordType::BrtName)) {
      continue;
    }
    ByteSpan payload = record.payload;
    const auto flags = read_u32(payload);
    const auto key = read_u8(payload);
    const auto sheet = read_u32(payload);
    const auto name = read_xlwidestring(payload);
    EXPECT_TRUE(flags.has_value());
    EXPECT_TRUE(key.has_value());
    EXPECT_TRUE(sheet.has_value());
    EXPECT_TRUE(name.has_value());
    if (name) {
      out.push_back(name.value());
    }
  }
  return out;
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

Expected<XlsbWriteResult, Error> WriteWithoutFormulaDowngradeLog(const Workbook& wb) {
  StructuredLogCapture capture;
  auto saved = write_xlsb_with_result(wb);
  EXPECT_EQ(CountEvent(capture.records(), "\"event\":\"xlsb.writer.formula_downgraded\""), 0U);
  EXPECT_EQ(CountEvent(capture.records(), "\"event\":\"xlsb.writer.array_formula_downgraded\""), 0U);
  return saved;
}

std::map<std::string, std::vector<std::uint8_t>> NamedRecordFrames(const std::vector<std::uint8_t>& workbook_bin,
                                                                   const std::set<std::string>& names) {
  std::map<std::string, std::vector<std::uint8_t>> out;
  const std::vector<FramedRecord> records = split_records(workbook_bin);
  for (const FramedRecord& record : records) {
    if (record.type != static_cast<std::uint16_t>(XlsbRecordType::BrtName)) {
      continue;
    }
    ByteSpan payload = record.payload;
    auto flags = read_u32(payload);
    auto key = read_u8(payload);
    auto sheet = read_u32(payload);
    auto name = read_xlwidestring(payload);
    EXPECT_TRUE(flags.has_value());
    EXPECT_TRUE(key.has_value());
    EXPECT_TRUE(sheet.has_value());
    EXPECT_TRUE(name.has_value());
    if (!name || names.count(name.value()) == 0U) {
      continue;
    }
    EXPECT_EQ(out.count(name.value()), 0U) << name.value();
    out.emplace(name.value(), FrameBytes(workbook_bin, record));
  }
  return out;
}

std::vector<std::vector<std::uint8_t>> ExternalRecordFrames(const std::vector<std::uint8_t>& workbook_bin) {
  std::vector<std::vector<std::uint8_t>> out;
  bool in_externals = false;
  for (const FramedRecord& record : split_records(workbook_bin)) {
    if (record.type == kBrtBeginExternals) {
      in_externals = true;
    }
    if (in_externals) {
      out.push_back(FrameBytes(workbook_bin, record));
    }
    if (in_externals && record.type == kBrtEndExternals) {
      break;
    }
  }
  return out;
}

std::vector<std::uint16_t> ExternalRecordTypes(const std::vector<std::uint8_t>& workbook_bin) {
  std::vector<std::uint16_t> out;
  bool in_externals = false;
  for (const FramedRecord& record : split_records(workbook_bin)) {
    if (record.type == kBrtBeginExternals) {
      in_externals = true;
    }
    if (in_externals) {
      out.push_back(record.type);
    }
    if (in_externals && record.type == kBrtEndExternals) {
      break;
    }
  }
  return out;
}

std::vector<std::string> AddinNameTexts(const std::vector<std::uint8_t>& workbook_bin) {
  std::vector<std::string> out;
  for (const FramedRecord& record : split_records(workbook_bin)) {
    if (record.type != static_cast<std::uint16_t>(XlsbRecordType::BrtSupAddinName)) {
      continue;
    }
    ByteSpan payload = record.payload;
    auto name = read_xlwidestring(payload);
    EXPECT_TRUE(name.has_value());
    EXPECT_EQ(payload.size, 0U);
    if (name) {
      out.push_back(std::move(name.value()));
    }
  }
  return out;
}

std::optional<std::vector<Xti>> ExternSheetEntries(const std::vector<std::uint8_t>& workbook_bin) {
  for (const FramedRecord& record : split_records(workbook_bin)) {
    if (record.type != kBrtExternSheet) {
      continue;
    }
    ByteSpan payload = record.payload;
    auto count = read_u32(payload);
    if (!count || count.value() > payload.size / 12U || payload.size != count.value() * 12U) {
      return std::nullopt;
    }
    std::vector<Xti> out;
    out.reserve(count.value());
    for (std::uint32_t i = 0; i < count.value(); ++i) {
      auto book = read_u32(payload);
      auto first = read_u32(payload);
      auto last = read_u32(payload);
      if (!book || !first || !last) {
        return std::nullopt;
      }
      out.push_back(
          Xti{book.value(), static_cast<std::int32_t>(first.value()), static_cast<std::int32_t>(last.value())});
    }
    return out;
  }
  return std::nullopt;
}

std::map<CellKey, FormulaWire> FormulaCells(const std::vector<std::uint8_t>& sheet_bin) {
  std::map<CellKey, FormulaWire> out;
  std::uint32_t row = 0U;
  ByteSpan cursor{sheet_bin.data(), sheet_bin.size()};
  while (cursor.size != 0U) {
    const auto record = read_record(cursor);
    if (!record) {
      ADD_FAILURE() << record.error().message;
      return {};
    }
    if (record.value().type == static_cast<std::uint16_t>(XlsbRecordType::BrtRowHdr)) {
      ByteSpan payload = record.value().payload;
      const auto parsed_row = read_u32(payload);
      if (!parsed_row) {
        ADD_FAILURE() << parsed_row.error().message;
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
    auto col = read_u32(payload);
    if (!col || payload.size < 4U) {
      ADD_FAILURE() << "truncated formula cell header";
      return {};
    }
    payload.data += 4U;  // iStyleRef / fPhShow
    payload.size -= 4U;
    if (type == static_cast<std::uint16_t>(XlsbRecordType::BrtFmlaNum)) {
      if (payload.size < 8U) {
        ADD_FAILURE() << "truncated numeric formula result";
        return {};
      }
      payload.data += 8U;
      payload.size -= 8U;
    } else if (type == static_cast<std::uint16_t>(XlsbRecordType::BrtFmlaString)) {
      const auto value = read_xlwidestring(payload);
      if (!value) {
        ADD_FAILURE() << value.error().message;
        return {};
      }
    } else {
      if (payload.size < 1U) {
        ADD_FAILURE() << "truncated boolean/error formula result";
        return {};
      }
      payload.data += 1U;
      payload.size -= 1U;
    }

    const auto flags = read_u16(payload);
    const auto cce = read_u32(payload);
    if (!flags || !cce || cce.value() > payload.size) {
      ADD_FAILURE() << "truncated formula token stream";
      return {};
    }
    FormulaWire wire;
    wire.flags = flags.value();
    wire.rgce.assign(payload.data, payload.data + cce.value());
    payload.data += cce.value();
    payload.size -= cce.value();
    const auto cb = read_u32(payload);
    if (!cb || cb.value() > payload.size) {
      ADD_FAILURE() << "truncated formula extra data";
      return {};
    }
    wire.rgcb.assign(payload.data, payload.data + cb.value());
    out.emplace(CellKey{row, col.value()}, std::move(wire));
  }
  return out;
}

void AppendLittleU32(std::vector<std::uint8_t>& out, std::uint32_t value) {
  emit_u32(out, value);
}

std::vector<std::uint8_t> ReplaceFormulaTokens(const std::vector<std::uint8_t>& sheet_bin, CellKey target,
                                               const std::vector<std::uint8_t>& replacement) {
  std::vector<std::uint8_t> out;
  std::uint32_t row = 0U;
  bool replaced = false;
  for (const FramedRecord& record : split_records(sheet_bin)) {
    if (record.type == static_cast<std::uint16_t>(XlsbRecordType::BrtRowHdr)) {
      ByteSpan payload = record.payload;
      auto row_or = read_u32(payload);
      EXPECT_TRUE(row_or.has_value());
      if (!row_or) {
        return {};
      }
      row = row_or.value();
    }
    if (record.type < static_cast<std::uint16_t>(XlsbRecordType::BrtFmlaString) ||
        record.type > static_cast<std::uint16_t>(XlsbRecordType::BrtFmlaError)) {
      append_record(out, sheet_bin, record);
      continue;
    }

    ByteSpan payload = record.payload;
    auto col = read_u32(payload);
    if (!col || payload.size < 4U) {
      ADD_FAILURE() << "truncated formula cell header";
      return {};
    }
    payload.data += 4U;  // iStyleRef / fPhShow
    payload.size -= 4U;
    if (record.type == static_cast<std::uint16_t>(XlsbRecordType::BrtFmlaNum)) {
      if (payload.size < 8U) {
        ADD_FAILURE() << "truncated numeric formula result";
        return {};
      }
      payload.data += 8U;
      payload.size -= 8U;
    } else if (record.type == static_cast<std::uint16_t>(XlsbRecordType::BrtFmlaString)) {
      auto value = read_xlwidestring(payload);
      if (!value) {
        ADD_FAILURE() << value.error().message;
        return {};
      }
    } else {
      if (payload.size < 1U) {
        ADD_FAILURE() << "truncated boolean/error formula result";
        return {};
      }
      ++payload.data;
      --payload.size;
    }
    auto flags = read_u16(payload);
    auto cce = read_u32(payload);
    if (!flags || !cce || cce.value() > payload.size) {
      ADD_FAILURE() << "truncated formula token stream";
      return {};
    }
    if (CellKey{row, col.value()} != target) {
      append_record(out, sheet_bin, record);
      continue;
    }

    const std::size_t token_offset = static_cast<std::size_t>(payload.data - record.payload.data);
    const std::size_t cce_offset = token_offset - 4U;
    const std::size_t suffix_offset = token_offset + cce.value();
    std::vector<std::uint8_t> replacement_payload(record.payload.data,
                                                  record.payload.data + static_cast<std::ptrdiff_t>(cce_offset));
    AppendLittleU32(replacement_payload, static_cast<std::uint32_t>(replacement.size()));
    replacement_payload.insert(replacement_payload.end(), replacement.begin(), replacement.end());
    replacement_payload.insert(replacement_payload.end(),
                               record.payload.data + static_cast<std::ptrdiff_t>(suffix_offset),
                               record.payload.data + record.payload.size);
    emit_record(out, record.type, replacement_payload);
    replaced = true;
  }
  EXPECT_TRUE(replaced) << "no formula at row " << target.first << ", col " << target.second;
  return out;
}

std::vector<std::uint8_t> ReplaceFirstExternSheetScope(const std::vector<std::uint8_t>& workbook_bin) {
  std::vector<std::uint8_t> out;
  bool replaced = false;
  for (const FramedRecord& record : split_records(workbook_bin)) {
    if (record.type != static_cast<std::uint16_t>(XlsbRecordType::BrtExternSheet) || replaced) {
      append_record(out, workbook_bin, record);
      continue;
    }
    std::vector<std::uint8_t> payload(record.payload.data,
                                      record.payload.data + static_cast<std::ptrdiff_t>(record.payload.size));
    EXPECT_GE(payload.size(), 16U);
    if (payload.size() < 16U) {
      return {};
    }
    EXPECT_EQ(load_u32(payload.data()), 1U);
    if (load_u32(payload.data()) != 1U) {
      return {};
    }
    store_u32(payload.data() + 8U, 0U);   // itabFirst
    store_u32(payload.data() + 12U, 0U);  // itabLast
    emit_record(out, record.type, payload);
    replaced = true;
  }
  EXPECT_TRUE(replaced);
  return out;
}

std::vector<std::uint8_t> NewAddinCallPackage() {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  // A legacy cell keeps its tokens in the cell record, where the refusal cases rewrite them.
  wb.sheet(0U).set_cell_formula(0U, 0U, "=_xll.F(1)");
  auto saved = write_xlsb_with_result(wb);
  if (!saved) {
    ADD_FAILURE() << saved.error().message;
    return {};
  }
  return std::move(saved.value().bytes);
}

enum class AddinNameMutation : std::uint8_t { kNone, kMalformed, kEmpty, kMisplaced };

std::vector<std::uint8_t> MutateAddinNameRecord(const std::vector<std::uint8_t>& workbook_bin,
                                                AddinNameMutation mutation) {
  if (mutation == AddinNameMutation::kNone) {
    return workbook_bin;
  }
  std::vector<std::uint8_t> out;
  std::vector<std::uint8_t> misplaced_payload;
  bool emitted = false;
  for (const FramedRecord& record : split_records(workbook_bin)) {
    if (record.type == static_cast<std::uint16_t>(XlsbRecordType::BrtSupAddinName)) {
      if (mutation == AddinNameMutation::kMisplaced) {
        misplaced_payload.assign(record.payload.data,
                                 record.payload.data + static_cast<std::ptrdiff_t>(record.payload.size));
        continue;
      }
      if (mutation == AddinNameMutation::kMalformed) {
        const std::vector<std::uint8_t> malformed = {0x01U};
        emit_record(out, record.type, malformed);
      } else {
        const std::vector<std::uint8_t> empty_name = {0U, 0U, 0U, 0U};
        emit_record(out, record.type, empty_name);
      }
      emitted = true;
      continue;
    }
    append_record(out, workbook_bin, record);
    if (mutation == AddinNameMutation::kMisplaced &&
        record.type == static_cast<std::uint16_t>(XlsbRecordType::BrtEndExternals)) {
      EXPECT_FALSE(misplaced_payload.empty());
      if (misplaced_payload.empty()) {
        return {};
      }
      emit_record(out, static_cast<std::uint16_t>(XlsbRecordType::BrtSupAddinName), misplaced_payload);
      emitted = true;
    }
  }
  EXPECT_TRUE(emitted);
  return emitted ? out : std::vector<std::uint8_t>{};
}

std::vector<std::uint8_t> PackageWithInvalidAddinCall(const std::vector<std::uint8_t>& original,
                                                      const std::vector<std::uint8_t>& tokens, bool non_book_scoped,
                                                      AddinNameMutation name_mutation = AddinNameMutation::kNone) {
  const std::vector<std::uint8_t> workbook_bin = ReadPart(original, "xl/workbook.bin");
  const std::vector<std::uint8_t> sheet_bin = ReadPart(original, "xl/worksheets/sheet1.bin");
  if (workbook_bin.empty() || sheet_bin.empty()) {
    return {};
  }
  std::vector<std::uint8_t> changed_workbook =
      non_book_scoped ? ReplaceFirstExternSheetScope(workbook_bin) : workbook_bin;
  changed_workbook = MutateAddinNameRecord(changed_workbook, name_mutation);
  std::vector<std::uint8_t> changed_sheet = ReplaceFormulaTokens(sheet_bin, CellKey{0U, 0U}, tokens);
  if (changed_workbook.empty() || changed_sheet.empty()) {
    return {};
  }
  return RepackWithEntries(original, {{"xl/workbook.bin", std::move(changed_workbook)},
                                      {"xl/worksheets/sheet1.bin", std::move(changed_sheet)}});
}

std::vector<std::uint8_t> AddinNamesAfterLastRecord(const std::vector<std::uint8_t>& workbook_bin,
                                                    const std::vector<std::string>& names) {
  const std::vector<FramedRecord> records = split_records(workbook_bin);
  std::optional<std::size_t> last_name;
  for (std::size_t i = 0U; i < records.size(); ++i) {
    if (records[i].type == kBrtAddinName) {
      last_name = i;
    }
  }
  if (!last_name.has_value()) {
    ADD_FAILURE() << "source workbook has no BrtSupAddinName";
    return {};
  }

  std::vector<std::uint8_t> out;
  for (std::size_t i = 0U; i < records.size(); ++i) {
    append_record(out, workbook_bin, records[i]);
    if (i != *last_name) {
      continue;
    }
    for (const std::string& name : names) {
      std::vector<std::uint8_t> payload;
      emit_xlwidestring(payload, name);
      emit_record(out, kBrtAddinName, payload);
    }
  }
  return out;
}

std::vector<std::uint8_t> WithAddinNameText(const std::vector<std::uint8_t>& workbook_bin, std::string_view name) {
  std::vector<std::uint8_t> out;
  bool replaced = false;
  for (const FramedRecord& record : split_records(workbook_bin)) {
    if (record.type != kBrtAddinName) {
      append_record(out, workbook_bin, record);
      continue;
    }
    std::vector<std::uint8_t> payload;
    emit_xlwidestring(payload, name);
    emit_record(out, kBrtAddinName, payload);
    replaced = true;
  }
  EXPECT_TRUE(replaced) << "source workbook has no BrtSupAddinName";
  return replaced ? out : std::vector<std::uint8_t>{};
}

// Appends a second add-in book with the same name table after the only one,
// plus a book-scope XTI to it after the only XTI.
std::vector<std::uint8_t> WithSecondAddinBook(const std::vector<std::uint8_t>& workbook_bin) {
  std::vector<std::uint8_t> out;
  bool book_added = false;
  bool xti_added = false;
  for (const FramedRecord& record : split_records(workbook_bin)) {
    if (record.type == kBrtExternSheet) {
      ByteSpan payload = record.payload;
      const auto count = read_u32(payload);
      const auto book = read_u32(payload);
      EXPECT_TRUE(count.has_value() && count.value() == 1U);
      EXPECT_TRUE(book.has_value());
      if (!count || count.value() != 1U || !book) {
        return {};
      }
      std::vector<std::uint8_t> xti(record.payload.data,
                                    record.payload.data + static_cast<std::ptrdiff_t>(record.payload.size));
      store_u32(xti.data(), 2U);
      emit_u32(xti, book.value() + 1U);
      emit_u32(xti, 0xFFFFFFFEU);
      emit_u32(xti, 0xFFFFFFFEU);
      emit_record(out, record.type, xti);
      xti_added = true;
      continue;
    }
    append_record(out, workbook_bin, record);
    if (record.type == kBrtAddinName) {
      EXPECT_FALSE(book_added) << "source workbook has more than one add-in name";
      emit_record(out, kBrtSupAddin, ByteSpan{});
      append_record(out, workbook_bin, record);
      book_added = true;
    }
  }
  EXPECT_TRUE(book_added);
  EXPECT_TRUE(xti_added);
  return book_added && xti_added ? out : std::vector<std::uint8_t>{};
}

std::size_t CountRecordType(const std::vector<std::uint16_t>& types, std::uint16_t type) {
  return static_cast<std::size_t>(std::count(types.begin(), types.end(), type));
}

std::vector<std::uint8_t> OpaqueFutureRecordBlock() {
  std::vector<std::uint8_t> out;
  emit_frt_begin(out, 0x00000E02U);
  emit_record(out, 0x3FFEU, std::vector<std::uint8_t>{0x42U, 0x31U, 0xA5U, 0x5AU});
  emit_record(out, kFrtEnd, ByteSpan{});
  return out;
}

std::vector<std::uint8_t> InsertOpaqueFutureRecordAfterSheetData(const std::vector<std::uint8_t>& sheet_bin,
                                                                 const std::vector<std::uint8_t>& frt) {
  std::vector<std::uint8_t> out;
  bool inserted = false;
  for (const FramedRecord& record : split_records(sheet_bin)) {
    append_record(out, sheet_bin, record);
    if (record.type == static_cast<std::uint16_t>(XlsbRecordType::BrtEndSheetData)) {
      out.insert(out.end(), frt.begin(), frt.end());
      inserted = true;
    }
  }
  EXPECT_TRUE(inserted) << "source sheet has no BrtEndSheetData";
  return inserted ? out : std::vector<std::uint8_t>{};
}

XlsbSheetRange AddinSheetRange(std::int32_t first = -2, std::int32_t last = -2) {
  XlsbSheetRange range;
  range.itab_first = first;
  range.itab_last = last;
  range.addin_names = std::make_shared<std::vector<std::string>>(std::vector<std::string>{"F"});
  return range;
}

XlsbSheetRange UnresolvedExternalRange() {
  XlsbSheetRange range;
  range.external_book = 1U;
  return range;
}

void ExpectUnsupportedAddinDecode(const std::vector<std::uint8_t>& tokens, XlsbSheetRange range) {
  Arena arena;
  const std::vector<std::string> sheet_names = {"Sheet1"};
  const std::vector<XlsbSheetRange> ranges = {std::move(range)};
  const Expected<parser::AstNode*, Error> decoded =
      decode_ptgs(ByteSpan{tokens.data(), tokens.size()}, ByteSpan{}, arena, sheet_names, {}, ranges, {});
  ASSERT_FALSE(static_cast<bool>(decoded));
  EXPECT_EQ(decoded.error().code, FormulonErrorCode::kIoXlsbUnsupportedPtg) << decoded.error().message;
}

void ExpectOneUndecodedFormula(const std::vector<std::uint8_t>& package) {
  const auto loaded = read_xlsb(SpanOf(package));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  EXPECT_EQ(loaded.value().undecoded_formula_count, 1U);
  const Cell* cell = loaded.value().workbook.sheet(0U).cell_at(0U, 0U);
  ASSERT_NE(cell, nullptr);
  EXPECT_TRUE(cell->formula_text.empty());
}

std::optional<bool> XlsxFormulaHasCa(const std::vector<std::uint8_t>& package, std::string_view cell_ref) {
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
        return std::string_view(formula.attribute("ca").as_string()) == "1";
      }
    }
  }
  ADD_FAILURE() << "no formula cell " << cell_ref;
  return std::nullopt;
}

std::optional<bool> XlsxFormulaHasAca(const std::vector<std::uint8_t>& package, std::string_view cell_ref) {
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
        return std::string_view(formula.attribute("aca").as_string()) == "1";
      }
    }
  }
  ADD_FAILURE() << "no formula cell " << cell_ref;
  return std::nullopt;
}

std::optional<bool> XlsbArrayFormulaHasAlwaysCalc(const std::vector<std::uint8_t>& sheet_bin, CellKey anchor) {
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
    EXPECT_TRUE(row_first.has_value());
    EXPECT_TRUE(row_last.has_value());
    EXPECT_TRUE(col_first.has_value());
    EXPECT_TRUE(col_last.has_value());
    EXPECT_TRUE(flags.has_value());
    if (!row_first || !row_last || !col_first || !col_last || !flags) {
      return std::nullopt;
    }
    if (CellKey{row_first.value(), col_first.value()} == anchor) {
      EXPECT_GE(row_last.value(), row_first.value());
      EXPECT_GE(col_last.value(), col_first.value());
      return (flags.value() & 0x01U) != 0U;
    }
  }
  ADD_FAILURE() << "no BrtArrFmla at row " << anchor.first << ", col " << anchor.second;
  return std::nullopt;
}

// The tokens of the BrtArrFmla anchored at `anchor`; a dynamic-array cell's own record holds only PtgExp.
std::optional<FormulaWire> ArrayFormulaWire(const std::vector<std::uint8_t>& sheet_bin, CellKey anchor) {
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

std::vector<std::string> FixtureFormulaTexts(const Workbook& wb) {
  std::vector<std::string> out;
  if (wb.sheet_count() == 0U) {
    ADD_FAILURE() << "fixture has no worksheets";
    return out;
  }
  const Sheet& sheet = wb.sheet(0U);
  for (std::uint32_t row = 0U; row < 8U; ++row) {
    const Cell* cell = sheet.cell_at(row, 5U);  // F1:F8
    EXPECT_NE(cell, nullptr) << "F" << (row + 1U);
    if (cell != nullptr) {
      out.push_back(cell->formula_text);
    }
  }
  return out;
}

eval::HostCallOutcome ReturnOne(eval::HostCall& call, void*) {
  const auto result = call.set_result_value(Value::number(1.0));
  return result ? eval::HostCallOutcome::kOk : eval::HostCallOutcome::kFailed;
}

eval::HostFunctionSpec HostSpec(std::string name, bool recalc_always) {
  eval::HostFunctionSpec spec;
  spec.name = std::move(name);
  spec.recalc_always = recalc_always;
  spec.callback = &ReturnOne;
  spec.params.push_back(eval::HostParamSpec{"value", std::nullopt, eval::HostParamKind::kValue, false});
  return spec;
}

std::vector<std::uint8_t> ExternalBookFunctionCallPackage(bool include_ca) {
  const std::vector<std::uint8_t> fixture =
      test::read_file_bytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/external_link_mixed.xlsx");
  if (fixture.empty()) {
    ADD_FAILURE() << "external-link fixture is empty";
    return {};
  }
  const std::vector<std::uint8_t> source_sheet = ReadPart(fixture, "xl/worksheets/sheet1.xml");
  std::string sheet_xml(source_sheet.begin(), source_sheet.end());
  const std::size_t sheet_data_begin = sheet_xml.find("<sheetData>");
  if (sheet_data_begin == std::string::npos) {
    ADD_FAILURE() << "worksheet has no sheetData";
    return {};
  }
  const std::size_t sheet_data_end = sheet_xml.find("</sheetData>", sheet_data_begin);
  if (sheet_data_end == std::string::npos) {
    ADD_FAILURE() << "worksheet sheetData is not closed";
    return {};
  }
  const std::string formula_open = include_ca ? "<f ca=\"1\">" : "<f>";
  sheet_xml.replace(sheet_data_begin, sheet_data_end + std::string("</sheetData>").size() - sheet_data_begin,
                    "<sheetData><row r=\"4\" spans=\"12:12\"><c r=\"L4\" t=\"e\">" + formula_open +
                        "[1]!SrcTotal(E4,G4/100)</f><v>#NAME?</v></c></row></sheetData>");
  const std::vector<std::uint8_t> replaced_sheet(sheet_xml.begin(), sheet_xml.end());
  return RepackWithEntries(fixture, {{"xl/worksheets/sheet1.xml", replaced_sheet}});
}

void ExpectExternalBookFunctionTokens(const FormulaWire& wire, const std::vector<Xti>& xti) {
  ASSERT_GE(wire.rgce.size(), 7U);
  EXPECT_EQ(wire.rgce[0U], 0x39U);
  const std::uint16_t ixti = static_cast<std::uint16_t>(wire.rgce[1U] | (wire.rgce[2U] << 8U));
  ASSERT_LT(static_cast<std::size_t>(ixti), xti.size());
  EXPECT_EQ(xti[ixti].book, 0U);
  EXPECT_EQ(xti[ixti].first, -2);
  EXPECT_EQ(xti[ixti].last, -2);
  EXPECT_EQ(std::vector<std::uint8_t>(wire.rgce.begin() + 3, wire.rgce.begin() + 7),
            (std::vector<std::uint8_t>{0x01U, 0x00U, 0x00U, 0x00U}));
  EXPECT_EQ(std::vector<std::uint8_t>(wire.rgce.begin() + 7, wire.rgce.end()),
            (std::vector<std::uint8_t>{0x24U, 0x03U, 0x00U, 0x00U, 0x00U, 0x04U, 0xC0U, 0x44U, 0x03U, 0x00U, 0x00U,
                                       0x00U, 0x06U, 0xC0U, 0x1EU, 0x64U, 0x00U, 0x06U, 0x42U, 0x03U, 0xFFU, 0x00U}));
}

bool HasPtgAttrSemi(const std::vector<std::uint8_t>& rgce) {
  constexpr std::array<std::uint8_t, 2> kAttrSemi = {0x19U, 0x01U};
  return std::search(rgce.begin(), rgce.end(), kAttrSemi.begin(), kAttrSemi.end()) != rgce.end();
}

TEST(PtgCodecUdfCall, ExcelFixtureNameAndFormulaBytesRoundTrip) {
  const std::vector<std::uint8_t> source = test::read_file_bytes(FixturePath(".xlsb"));
  ASSERT_FALSE(source.empty());
  const std::vector<std::uint8_t> source_workbook = ReadPart(source, "xl/workbook.bin");
  const std::vector<std::uint8_t> source_sheet = ReadPart(source, "xl/worksheets/sheet1.bin");

  Workbook wb = LoadFixture(".xlsb");
  ASSERT_EQ(wb.sheet_count(), 1U);
  // Recreate the fixture's hidden SINGLE name slot by using a real
  // implicit-intersection operand before the UDF cells. Its own differing
  // BrtName bytes are outside this comparison.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=@Z99")));
  wb.sheet(0U).set_cell_dynamic_array(0U, 1U, true);
  auto saved = WriteWithoutFormulaDowngradeLog(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  EXPECT_EQ(saved.value().diagnostics.downgraded_formula_count, 0U);

  const std::vector<std::uint8_t> output_workbook = ReadPart(saved.value().bytes, "xl/workbook.bin");
  const std::vector<std::uint8_t> output_sheet = ReadPart(saved.value().bytes, "xl/worksheets/sheet1.bin");
  const std::set<std::string> udf_names = {"FETCHDATA", "HOSTNOW", "MYUDF", "MYUDF2"};
  const auto source_names = NamedRecordFrames(source_workbook, udf_names);
  const auto output_names = NamedRecordFrames(output_workbook, udf_names);
  const std::vector<std::string> expected_name_order = {"_xlfn.SINGLE", "FETCHDATA", "HOSTNOW", "MYUDF", "MYUDF2"};
  EXPECT_EQ(NameTexts(source_workbook), expected_name_order);
  EXPECT_EQ(NameTexts(output_workbook), expected_name_order);
  ASSERT_EQ(source_names.size(), udf_names.size());
  EXPECT_EQ(output_names, source_names);
  EXPECT_EQ(ExternalRecordFrames(output_workbook), ExternalRecordFrames(source_workbook));

  const auto source_cells = FormulaCells(source_sheet);
  const auto output_cells = FormulaCells(output_sheet);
  const std::array<std::uint32_t, 8> expected_name_indices = {2U, 4U, 3U, 5U, 1U, 4U, 4U, 2U};
  for (std::uint32_t row = 0U; row < 8U; ++row) {
    const CellKey key{row, 5U};
    ASSERT_NE(source_cells.count(key), 0U) << "F" << (row + 1U);
    ASSERT_NE(output_cells.count(key), 0U) << "F" << (row + 1U);
    EXPECT_EQ(output_cells.at(key).rgce, source_cells.at(key).rgce) << "F" << (row + 1U);
    ASSERT_GE(source_cells.at(key).rgce.size(), 5U) << "F" << (row + 1U);
    if (row == 4U) {
      ASSERT_GE(source_cells.at(key).rgce.size(), 7U) << "F5 PtgNameX";
      EXPECT_EQ(load_u16(source_cells.at(key).rgce.data() + 1U), 0U) << "F5 add-in ixti";
      EXPECT_EQ(load_u32(source_cells.at(key).rgce.data() + 3U), expected_name_indices[row]) << "F5 XLLFN ilbl";
    } else {
      EXPECT_EQ(load_u32(source_cells.at(key).rgce.data() + 1U), expected_name_indices[row]) << "F" << (row + 1U);
    }
    EXPECT_EQ(source_cells.at(key).rgcb.size(), 0U) << "fixture F" << (row + 1U);
    EXPECT_EQ(output_cells.at(key).rgcb.size(), 0U) << "output F" << (row + 1U);
    EXPECT_EQ(source_cells.at(key).flags, 0x0002U) << "fixture F" << (row + 1U);
    EXPECT_EQ(output_cells.at(key).flags, source_cells.at(key).flags) << "output F" << (row + 1U);
  }
  EXPECT_EQ(NamedRecordFrames(output_workbook, {"_xlfn.SINGLE"}).size(), 1U);
  auto round_tripped = read_xlsb(SpanOf(saved.value().bytes));
  ASSERT_TRUE(static_cast<bool>(round_tripped)) << round_tripped.error().message;
  ASSERT_NE(round_tripped.value().workbook.sheet(0U).cell_at(0U, 1U), nullptr);
  EXPECT_EQ(round_tripped.value().workbook.sheet(0U).cell_at(0U, 1U)->formula_text, "=@Z99");
}

TEST(PtgCodecUdfCall, FixtureFormulaTextSurvivesBothContainerRoundTrips) {
  constexpr std::array<std::string_view, 2> kExtensions = {".xlsx", ".xlsb"};
  const std::vector<std::string> expected_fixture = {
      "=@FETCHDATA(A1,B2:D10)", "=@MYUDF(1)",   "=@HOSTNOW()",       "=@MYUDF2(1)",
      "=@_xll.XLLFN(1)",        "=@MYUDF(1)+1", "=SUM(MYUDF(A1),2)", "=@FETCHDATA(A1,B2:D10)"};
  std::optional<std::vector<std::string>> first_fixture_texts;
  for (const std::string_view input_extension : kExtensions) {
    Workbook source = LoadFixture(input_extension);
    const std::vector<std::string> expected = FixtureFormulaTexts(source);
    ASSERT_EQ(expected.size(), 8U) << input_extension;
    EXPECT_EQ(expected, expected_fixture) << input_extension;
    if (!first_fixture_texts.has_value()) {
      first_fixture_texts = expected;
    } else {
      EXPECT_EQ(expected, *first_fixture_texts);
    }
    for (const std::string_view output_extension : kExtensions) {
      SCOPED_TRACE(std::string(input_extension) + " -> " + std::string(output_extension));
      std::vector<std::uint8_t> bytes;
      if (output_extension == ".xlsb") {
        auto written = WriteWithoutFormulaDowngradeLog(source);
        ASSERT_TRUE(static_cast<bool>(written)) << written.error().message;
        EXPECT_EQ(written.value().diagnostics.downgraded_formula_count, 0U);
        bytes = std::move(written.value().bytes);
      } else {
        auto written = io::write_ooxml_with_result(source);
        ASSERT_TRUE(static_cast<bool>(written)) << written.error().message;
        EXPECT_EQ(written.value().diagnostics.downgraded_formula_count, 0U);
        bytes = std::move(written.value().bytes);
      }

      Workbook round_tripped = Workbook::create_empty();
      if (output_extension == ".xlsb") {
        auto loaded = read_xlsb(SpanOf(bytes));
        ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
        round_tripped = std::move(loaded.value().workbook);
      } else {
        auto loaded = io::read_ooxml(SpanOf(bytes));
        ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
        round_tripped = std::move(loaded.value().workbook);
      }
      EXPECT_EQ(FixtureFormulaTexts(round_tripped), expected);
    }
  }
}

TEST(PtgCodecUdfCall, UnicodeNameFoldUsesOneNameRecordAndOneIndex) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Sheet1"));
  // Write directly to the sheet so Workbook's learned formula spelling does
  // not pre-fold this full-width / ASCII pair before the XLSB name table does.
  sheet.set_cell_formula(0U, 0U, "=ＭＹＦＮ(1)");
  sheet.set_cell_formula(1U, 0U, "=MYFN(1)");
  sheet.set_cell_formula(2U, 0U, "=MYFN");

  auto saved = WriteWithoutFormulaDowngradeLog(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  EXPECT_EQ(saved.value().diagnostics.downgraded_formula_count, 0U);
  const std::vector<std::uint8_t> workbook_bin = ReadPart(saved.value().bytes, "xl/workbook.bin");
  const auto names = NamedRecordFrames(workbook_bin, {"ＭＹＦＮ", "MYFN"});
  ASSERT_EQ(names.size(), 1U);
  EXPECT_EQ(names.begin()->first, "ＭＹＦＮ");

  auto loaded = read_xlsb(SpanOf(saved.value().bytes));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  const Sheet& decoded = loaded.value().workbook.sheet(0U);
  ASSERT_NE(decoded.cell_at(0U, 0U), nullptr);
  ASSERT_NE(decoded.cell_at(1U, 0U), nullptr);
  ASSERT_NE(decoded.cell_at(2U, 0U), nullptr);
  EXPECT_EQ(decoded.cell_at(0U, 0U)->formula_text, "=@ＭＹＦＮ(1)");
  EXPECT_EQ(decoded.cell_at(1U, 0U)->formula_text, "=@ＭＹＦＮ(1)");
  EXPECT_EQ(decoded.cell_at(2U, 0U)->formula_text, "=@ＭＹＦＮ");
  const auto cells = FormulaCells(ReadPart(saved.value().bytes, "xl/worksheets/sheet1.bin"));
  ASSERT_NE(cells.count(CellKey{0U, 0U}), 0U);
  ASSERT_NE(cells.count(CellKey{1U, 0U}), 0U);
  ASSERT_GE(cells.at(CellKey{0U, 0U}).rgce.size(), 5U);
  ASSERT_GE(cells.at(CellKey{1U, 0U}).rgce.size(), 5U);
  EXPECT_EQ(cells.at(CellKey{0U, 0U}).rgce, cells.at(CellKey{1U, 0U}).rgce);
}

TEST(PtgCodecUdfCall, DefinedNameSelfXtiAndBothUdfFormsKeepTheirOrder) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Sheet1"));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Ordinary", "1")));
  sheet.set_cell_formula(0U, 0U, "=[0]!Ordinary");
  sheet.set_cell_formula(1U, 0U, "=MYUDF(1)");
  sheet.set_cell_formula(2U, 0U, "=_xludf.MYUDF(1)");
  sheet.set_cell_formula(3U, 0U, "=_xll.XLLFN(1)");

  auto saved = WriteWithoutFormulaDowngradeLog(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  EXPECT_EQ(saved.value().diagnostics.downgraded_formula_count, 0U);
  const std::vector<std::uint8_t> workbook_bin = ReadPart(saved.value().bytes, "xl/workbook.bin");

  EXPECT_EQ(ExternalRecordTypes(workbook_bin),
            (std::vector<std::uint16_t>{kBrtBeginExternals, kBrtSupSelf, kBrtSupAddin, kBrtAddinName, kBrtExternSheet,
                                        kBrtEndExternals}));
  const auto xti = ExternSheetEntries(workbook_bin);
  ASSERT_TRUE(xti.has_value());
  ASSERT_EQ(xti->size(), 2U);
  EXPECT_EQ((*xti)[0].book, 0U);
  EXPECT_EQ((*xti)[0].first, -2);
  EXPECT_EQ((*xti)[0].last, -2);
  EXPECT_EQ((*xti)[1].book, 1U);
  EXPECT_EQ((*xti)[1].first, -2);
  EXPECT_EQ((*xti)[1].last, -2);

  const auto names = NamedRecordFrames(workbook_bin, {"Ordinary", "MYUDF", "XLLFN", "_xludf.MYUDF"});
  ASSERT_EQ(names.size(), 2U);
  EXPECT_NE(names.count("Ordinary"), 0U);
  EXPECT_NE(names.count("MYUDF"), 0U);
  EXPECT_EQ(names.count("_xludf.MYUDF"), 0U);

  const auto cells = FormulaCells(ReadPart(saved.value().bytes, "xl/worksheets/sheet1.bin"));
  ASSERT_NE(cells.count(CellKey{0U, 0U}), 0U);
  ASSERT_NE(cells.count(CellKey{1U, 0U}), 0U);
  ASSERT_NE(cells.count(CellKey{2U, 0U}), 0U);
  ASSERT_NE(cells.count(CellKey{3U, 0U}), 0U);
  const auto& self_ref = cells.at(CellKey{0U, 0U}).rgce;
  const auto& addin_call = cells.at(CellKey{3U, 0U}).rgce;
  ASSERT_GE(self_ref.size(), 7U);
  ASSERT_GE(addin_call.size(), 7U);
  EXPECT_EQ(self_ref[0] & 0x1FU, 0x19U);  // PtgNameX, root-class bits removed.
  EXPECT_EQ(load_u16(self_ref.data() + 1U), 0U);
  EXPECT_EQ(load_u32(self_ref.data() + 3U), 1U);  // first BrtName is Ordinary
  const auto& bare_call = cells.at(CellKey{1U, 0U}).rgce;
  ASSERT_GE(bare_call.size(), 5U);
  EXPECT_EQ(bare_call[0] & 0x1FU, 0x03U);                // PtgName, root-class bits removed.
  EXPECT_EQ(load_u32(bare_call.data() + 1U), 2U);        // MYUDF follows Ordinary.
  EXPECT_EQ(cells.at(CellKey{2U, 0U}).rgce, bare_call);  // `_xludf.` writes as the same bare UDF.
  EXPECT_EQ(addin_call[0] & 0x1FU, 0x19U);
  EXPECT_EQ(load_u16(addin_call.data() + 1U), 1U);  // add-in XTI follows the self XTI

  auto loaded = read_xlsb(SpanOf(saved.value().bytes));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  const Sheet& loaded_sheet = loaded.value().workbook.sheet(0U);
  ASSERT_NE(loaded_sheet.cell_at(0U, 0U), nullptr);
  ASSERT_NE(loaded_sheet.cell_at(1U, 0U), nullptr);
  ASSERT_NE(loaded_sheet.cell_at(2U, 0U), nullptr);
  ASSERT_NE(loaded_sheet.cell_at(3U, 0U), nullptr);
  EXPECT_EQ(loaded_sheet.cell_at(0U, 0U)->formula_text, "=[0]!Ordinary");
  EXPECT_EQ(loaded_sheet.cell_at(1U, 0U)->formula_text, "=@MYUDF(1)");
  EXPECT_EQ(loaded_sheet.cell_at(2U, 0U)->formula_text, "=@MYUDF(1)");
  EXPECT_EQ(loaded_sheet.cell_at(3U, 0U)->formula_text, "=@_xll.XLLFN(1)");
}

TEST(PtgCodecUdfCall, DefinedNameAndLetBindingDoNotCapturePrefixedUdfCalls) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Ordinary", "1")));
  wb.sheet(0U).set_cell_formula(0U, 0U, "=_xludf.Ordinary(1)");
  wb.sheet(0U).set_cell_formula(1U, 0U, "=LET(BoundName,LAMBDA(v,v),_xludf.BoundName(1))");

  auto saved = WriteWithoutFormulaDowngradeLog(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  EXPECT_EQ(saved.value().diagnostics.downgraded_formula_count, 0U);
  auto loaded = read_xlsb(SpanOf(saved.value().bytes));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  const Cell* decoded = loaded.value().workbook.sheet(0U).cell_at(0U, 0U);
  ASSERT_NE(decoded, nullptr);
  EXPECT_EQ(decoded->formula_text, "=@_xludf.Ordinary(1)");
  const Cell* let = loaded.value().workbook.sheet(0U).cell_at(1U, 0U);
  ASSERT_NE(let, nullptr);
  EXPECT_EQ(let->formula_text, "=@LET(BoundName,LAMBDA(v,v),_xludf.BoundName(1))");
}

TEST(PtgCodecUdfCall, PackageExternalLinkAndAddinKeepTheirOwnBookAndXtiOrder) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=[Book.xlsx]Sheet1!A1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=_xll.F(1)")));
  const Cell* source_external = wb.sheet(0U).cell_at(0U, 0U);
  ASSERT_NE(source_external, nullptr);
  const std::string source_external_formula = source_external->formula_text;

  auto saved = WriteWithoutFormulaDowngradeLog(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  EXPECT_EQ(saved.value().diagnostics.downgraded_formula_count, 0U);
  const std::vector<std::uint8_t> workbook_bin = ReadPart(saved.value().bytes, "xl/workbook.bin");
  EXPECT_EQ(ExternalRecordTypes(workbook_bin),
            (std::vector<std::uint16_t>{kBrtBeginExternals, kBrtSupBookSrc, kBrtSupAddin, kBrtAddinName,
                                        kBrtExternSheet, kBrtEndExternals}));
  const auto xti = ExternSheetEntries(workbook_bin);
  ASSERT_TRUE(xti.has_value());
  ASSERT_EQ(xti->size(), 2U);
  EXPECT_EQ((*xti)[0].book, 0U);
  EXPECT_EQ((*xti)[0].first, 0);
  EXPECT_EQ((*xti)[0].last, 0);
  EXPECT_EQ((*xti)[1].book, 1U);
  EXPECT_EQ((*xti)[1].first, -2);
  EXPECT_EQ((*xti)[1].last, -2);
  EXPECT_EQ(AddinNameTexts(workbook_bin), (std::vector<std::string>{"F"}));

  const auto formulas = FormulaCells(ReadPart(saved.value().bytes, "xl/worksheets/sheet1.bin"));
  const auto wire = formulas.find(CellKey{0U, 0U});
  ASSERT_NE(wire, formulas.end());
  XlsbSheetRange external_range;
  external_range.itab_first = 0;
  external_range.itab_last = 0;
  external_range.external_book = 1U;
  const std::vector<XlsbSheetRange> ranges = {external_range};
  XlsbExternalBooks external_books(1U);
  external_books[0].sheet_names = {"Sheet1"};
  const std::vector<std::string> sheet_names = {"Sheet1"};
  Arena arena;
  const auto decoded = decode_ptgs(ByteSpan{wire->second.rgce.data(), wire->second.rgce.size()},
                                   ByteSpan{wire->second.rgcb.data(), wire->second.rgcb.size()}, arena, sheet_names, {},
                                   ranges, external_books, 0, PtgBaseCell{0U, 0U});
  ASSERT_TRUE(static_cast<bool>(decoded)) << decoded.error().message;
  EXPECT_EQ(parser::format_formula(*decoded.value()), "[1]Sheet1!A1");

  auto loaded = read_xlsb(SpanOf(saved.value().bytes));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  ASSERT_EQ(loaded.value().workbook.external_links().size(), 1U);
  const Sheet& sheet = loaded.value().workbook.sheet(0U);
  ASSERT_NE(sheet.cell_at(0U, 0U), nullptr);
  ASSERT_NE(sheet.cell_at(1U, 0U), nullptr);
  EXPECT_EQ(sheet.cell_at(0U, 0U)->formula_text, source_external_formula);
  EXPECT_EQ(sheet.cell_at(1U, 0U)->formula_text, "=_xll.F(1)");
}

TEST(PtgCodecUdfCall, ExternalBookFunctionCallEncodesAsExcelDoes) {
  const std::vector<std::uint8_t> package = ExternalBookFunctionCallPackage(false);
  ASSERT_FALSE(package.empty());
  auto loaded = io::read_ooxml(ByteSpan{package.data(), package.size()});
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  Workbook wb = std::move(loaded.value().workbook);
  ASSERT_EQ(wb.external_links().size(), 2U);
  const Cell* source = wb.sheet(0U).cell_at(3U, 11U);
  ASSERT_NE(source, nullptr);
  const std::string formula = source->formula_text;

  auto saved = WriteWithoutFormulaDowngradeLog(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  EXPECT_EQ(saved.value().diagnostics.downgraded_formula_count, 0U);
  const std::vector<std::uint8_t> workbook_bin = ReadPart(saved.value().bytes, "xl/workbook.bin");
  const auto xti = ExternSheetEntries(workbook_bin);
  ASSERT_TRUE(xti.has_value());
  const auto formulas = FormulaCells(ReadPart(saved.value().bytes, "xl/worksheets/sheet1.bin"));
  const auto wire_it = formulas.find(CellKey{3U, 11U});
  ASSERT_NE(wire_it, formulas.end());
  const FormulaWire& wire = wire_it->second;
  EXPECT_EQ(wire.flags, 0x0002U);
  ExpectExternalBookFunctionTokens(wire, *xti);

  auto reloaded = read_xlsb(SpanOf(saved.value().bytes));
  ASSERT_TRUE(static_cast<bool>(reloaded)) << reloaded.error().message;
  ASSERT_EQ(reloaded.value().workbook.external_links().size(), 1U);
  const Cell* decoded = reloaded.value().workbook.sheet(0U).cell_at(3U, 11U);
  ASSERT_NE(decoded, nullptr);
  EXPECT_EQ(decoded->formula_text, formula);
}

TEST(PtgCodecUdfCall, ExternalBookHostCallRoundTripsWithItsComputedValue) {
  const auto expect_round_trip = [](bool recalc_always) {
    SCOPED_TRACE(recalc_always ? "recalc-always" : "manual");
    const std::vector<std::uint8_t> package = ExternalBookFunctionCallPackage(true);
    ASSERT_FALSE(package.empty());
    auto loaded = io::read_ooxml(ByteSpan{package.data(), package.size()});
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
    Workbook wb = std::move(loaded.value().workbook);
    ASSERT_EQ(wb.external_links().size(), 2U);
    const Cell* source = wb.sheet(0U).cell_at(3U, 11U);
    ASSERT_NE(source, nullptr);
    const std::string source_formula = source->formula_text;

    eval::HostFunctionSpec spec = HostSpec("SrcTotal", recalc_always);
    spec.params.push_back(eval::HostParamSpec{"divisor", std::nullopt, eval::HostParamKind::kValue, false});
    ASSERT_TRUE(static_cast<bool>(wb.add_host_function(std::move(spec))));
    ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
    const Cell* evaluated = wb.sheet(0U).cell_at(3U, 11U);
    ASSERT_NE(evaluated, nullptr);
    ASSERT_TRUE(evaluated->cached_value.is_number());
    EXPECT_DOUBLE_EQ(evaluated->cached_value.as_number(), 1.0);
    EXPECT_EQ(evaluated->formula_text, source_formula);

    auto xlsx = io::write_ooxml_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message;
    EXPECT_EQ(xlsx.value().diagnostics.downgraded_formula_count, 0U);
    const auto xlsx_ca = XlsxFormulaHasCa(xlsx.value().bytes, "L4");
    ASSERT_TRUE(xlsx_ca.has_value());
    EXPECT_EQ(*xlsx_ca, recalc_always);
    const std::vector<std::uint8_t> xlsx_sheet = ReadPart(xlsx.value().bytes, "xl/worksheets/sheet1.xml");
    const std::string xlsx_sheet_text(xlsx_sheet.begin(), xlsx_sheet.end());
    EXPECT_NE(xlsx_sheet_text.find(">[1]!SrcTotal(E4,G4/100)</f>"), std::string::npos);
    EXPECT_NE(xlsx_sheet_text.find("<v>1</v>"), std::string::npos);
    auto xlsx_reloaded = io::read_ooxml(ByteSpan{xlsx.value().bytes.data(), xlsx.value().bytes.size()});
    ASSERT_TRUE(static_cast<bool>(xlsx_reloaded)) << xlsx_reloaded.error().message;
    const Cell* xlsx_decoded = xlsx_reloaded.value().workbook.sheet(0U).cell_at(3U, 11U);
    ASSERT_NE(xlsx_decoded, nullptr);
    EXPECT_EQ(xlsx_decoded->formula_text, source_formula);
    ASSERT_TRUE(xlsx_decoded->cached_value.is_number());
    EXPECT_DOUBLE_EQ(xlsx_decoded->cached_value.as_number(), 1.0);

    auto xlsb = WriteWithoutFormulaDowngradeLog(wb);
    ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message;
    EXPECT_EQ(xlsb.value().diagnostics.downgraded_formula_count, 0U);
    const std::vector<std::uint8_t> workbook_bin = ReadPart(xlsb.value().bytes, "xl/workbook.bin");
    const auto xti = ExternSheetEntries(workbook_bin);
    ASSERT_TRUE(xti.has_value());
    const auto formulas = FormulaCells(ReadPart(xlsb.value().bytes, "xl/worksheets/sheet1.bin"));
    const auto wire_it = formulas.find(CellKey{3U, 11U});
    ASSERT_NE(wire_it, formulas.end());
    const FormulaWire& wire = wire_it->second;
    EXPECT_EQ(wire.flags & 0x0002U, recalc_always ? 0x0002U : 0U);
    ExpectExternalBookFunctionTokens(wire, *xti);

    auto reloaded = read_xlsb(SpanOf(xlsb.value().bytes));
    ASSERT_TRUE(static_cast<bool>(reloaded)) << reloaded.error().message;
    ASSERT_EQ(reloaded.value().workbook.external_links().size(), 1U);
    const Cell* decoded = reloaded.value().workbook.sheet(0U).cell_at(3U, 11U);
    ASSERT_NE(decoded, nullptr);
    EXPECT_EQ(decoded->formula_text, source_formula);
    ASSERT_TRUE(decoded->cached_value.is_number());
    EXPECT_DOUBLE_EQ(decoded->cached_value.as_number(), 1.0);
  };

  expect_round_trip(false);
  expect_round_trip(true);
}

TEST(PtgCodecUdfCall, ExcelExternalBookFunctionBytesDecodeToTheIndexForm) {
  const std::vector<std::uint8_t> tokens = {0x39U, 0x00U, 0x00U, 0x01U, 0x00U, 0x00U, 0x00U, 0x24U, 0x03U, 0x00U,
                                            0x00U, 0x00U, 0x04U, 0xC0U, 0x44U, 0x03U, 0x00U, 0x00U, 0x00U, 0x06U,
                                            0xC0U, 0x1EU, 0x64U, 0x00U, 0x06U, 0x42U, 0x03U, 0xFFU, 0x00U};
  XlsbSheetRange range;
  range.itab_first = -2;
  range.itab_last = -2;
  range.external_book = 1U;
  const std::vector<XlsbSheetRange> ranges = {range};
  XlsbExternalBooks external_books(1U);
  external_books[0].names = {"vaporpressure"};
  const std::vector<std::string> sheet_names = {"Sheet1"};
  Arena arena;
  const auto decoded = decode_ptgs(ByteSpan{tokens.data(), tokens.size()}, ByteSpan{}, arena, sheet_names, {}, ranges,
                                   external_books, 0, PtgBaseCell{3U, 11U});
  ASSERT_TRUE(static_cast<bool>(decoded)) << decoded.error().message;
  EXPECT_EQ(parser::format_formula(*decoded.value()), "[1]!vaporpressure(E4,G4/100)");
}

TEST(PtgCodecUdfCall, XllFunctionNamesFoldIntoOneAddinNameAndOneIndex) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.sheet(0U).set_cell_formula(0U, 0U, "=_XLL.f(1)+_xll.F(1)");

  auto saved = WriteWithoutFormulaDowngradeLog(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  EXPECT_EQ(saved.value().diagnostics.downgraded_formula_count, 0U);
  const std::vector<std::uint8_t> workbook_bin = ReadPart(saved.value().bytes, "xl/workbook.bin");
  EXPECT_EQ(AddinNameTexts(workbook_bin), (std::vector<std::string>{"f"}));
  const auto cells = FormulaCells(ReadPart(saved.value().bytes, "xl/worksheets/sheet1.bin"));
  const auto found = cells.find(CellKey{0U, 0U});
  ASSERT_NE(found, cells.end());
  ASSERT_EQ(found->second.rgce.size(), 29U);
  EXPECT_EQ(found->second.rgce[0U] & 0x1FU, 0x19U);
  EXPECT_EQ(found->second.rgce[14U] & 0x1FU, 0x19U);
  EXPECT_EQ(load_u32(found->second.rgce.data() + 3U), 1U);
  EXPECT_EQ(load_u32(found->second.rgce.data() + 17U), 1U);

  auto loaded = read_xlsb(SpanOf(saved.value().bytes));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  const Cell* formula = loaded.value().workbook.sheet(0U).cell_at(0U, 0U);
  ASSERT_NE(formula, nullptr);
  EXPECT_EQ(formula->formula_text, "=@_xll.f(1)+@_xll.f(1)");
}

TEST(PtgCodecUdfCall, AddinNameXRefusalsReturnUnsupportedAndCountTheCell) {
  const std::vector<std::uint8_t> original = NewAddinCallPackage();
  ASSERT_FALSE(original.empty());
  const auto base_cells = FormulaCells(ReadPart(original, "xl/worksheets/sheet1.bin"));
  const auto base = base_cells.find(CellKey{0U, 0U});
  ASSERT_NE(base, base_cells.end());
  ASSERT_GE(base->second.rgce.size(), 14U);
  const std::vector<std::uint8_t> valid = base->second.rgce;

  struct InvalidPtg {
    const char* name;
    std::vector<std::uint8_t> tokens;
    XlsbSheetRange range;
    bool non_book_scoped = false;
    AddinNameMutation name_mutation = AddinNameMutation::kNone;
  };
  std::vector<std::uint8_t> ilbl_zero = valid;
  store_u32(ilbl_zero.data() + 3U, 0U);
  std::vector<std::uint8_t> ilbl_too_large = valid;
  store_u32(ilbl_too_large.data() + 3U, 2U);
  std::vector<std::uint8_t> out_of_range_ixti = valid;
  out_of_range_ixti[1U] = 1U;
  out_of_range_ixti[2U] = 0U;
  std::vector<std::uint8_t> bare_name(valid.begin(), valid.begin() + 7);
  std::vector<std::uint8_t> name_as_noncallee_argument = {0x1EU, 0x01U, 0x00U};  // PtgInt(1) as the callee.
  name_as_noncallee_argument.insert(name_as_noncallee_argument.end(), valid.begin(), valid.begin() + 7);
  name_as_noncallee_argument.insert(name_as_noncallee_argument.end(),
                                    {valid[valid.size() - 4U], 0x02U, 0xFFU, 0x00U});  // PtgFuncVar(255, 2).
  std::vector<InvalidPtg> cases;
  cases.push_back({"non-book-scoped XTI", valid, AddinSheetRange(0, 0), true});
  cases.push_back({"ixti outside table", std::move(out_of_range_ixti), AddinSheetRange(), false});
  cases.push_back({"ilbl zero", std::move(ilbl_zero), AddinSheetRange(), false});
  cases.push_back({"ilbl past end", std::move(ilbl_too_large), AddinSheetRange(), false});
  cases.push_back({"bare PtgNameX", std::move(bare_name), AddinSheetRange(), false});
  cases.push_back({"PtgNameX as non-callee PtgFuncVar(255) argument", std::move(name_as_noncallee_argument),
                   AddinSheetRange(), false});
  cases.push_back(
      {"malformed BrtSupAddinName", valid, UnresolvedExternalRange(), false, AddinNameMutation::kMalformed});
  cases.push_back({"empty BrtSupAddinName", valid, UnresolvedExternalRange(), false, AddinNameMutation::kEmpty});
  cases.push_back(
      {"BrtSupAddinName outside add-in block", valid, UnresolvedExternalRange(), false, AddinNameMutation::kMisplaced});

  for (const InvalidPtg& entry : cases) {
    SCOPED_TRACE(entry.name);
    ExpectUnsupportedAddinDecode(entry.tokens, entry.range);
    const std::vector<std::uint8_t> package =
        PackageWithInvalidAddinCall(original, entry.tokens, entry.non_book_scoped, entry.name_mutation);
    ASSERT_FALSE(package.empty());
    ExpectOneUndecodedFormula(package);
  }
}

TEST(PtgCodecUdfCall, AddinNameThatIsNotOneFunctionNameLeavesTheCallUndecoded) {
  const std::vector<std::uint8_t> original = NewAddinCallPackage();
  ASSERT_FALSE(original.empty());
  const std::vector<std::uint8_t> workbook_bin = ReadPart(original, "xl/workbook.bin");
  ASSERT_FALSE(workbook_bin.empty());
  for (const std::string_view name : {std::string_view("F(1)+G"), std::string_view("a b")}) {
    SCOPED_TRACE(name);
    std::vector<std::uint8_t> changed = WithAddinNameText(workbook_bin, name);
    ASSERT_FALSE(changed.empty());
    const std::vector<std::uint8_t> package = RepackWithEntries(original, {{"xl/workbook.bin", std::move(changed)}});
    ExpectOneUndecodedFormula(package);
  }
}

TEST(PtgCodecUdfCall, AddinCallInDefinedNameBodyRoundTrips) {
  Workbook wb = Workbook::create_empty();
  const std::size_t sheet_index = wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("AddinValue", "_xll.F(1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(sheet_index, 0U, 0U, "=AddinValue")));
  ASSERT_EQ(wb.defined_names().size(), 1U);
  const std::string source_body = wb.defined_names()[0].formula;

  auto saved = WriteWithoutFormulaDowngradeLog(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  const std::vector<std::uint8_t> workbook_bin = ReadPart(saved.value().bytes, "xl/workbook.bin");
  EXPECT_EQ(AddinNameTexts(workbook_bin), (std::vector<std::string>{"F"}));
  const auto xti = ExternSheetEntries(workbook_bin);
  ASSERT_TRUE(xti.has_value());
  ASSERT_EQ(xti->size(), 1U);
  EXPECT_EQ((*xti)[0].first, -2);
  EXPECT_EQ((*xti)[0].last, -2);

  auto loaded = read_xlsb(SpanOf(saved.value().bytes));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  EXPECT_EQ(loaded.value().undecoded_defined_name_count, 0U);
  const std::vector<DefinedName>& names = loaded.value().workbook.defined_names();
  ASSERT_EQ(names.size(), 1U);
  EXPECT_EQ(names[0].name, "AddinValue");
  EXPECT_EQ(names[0].formula, source_body);
  const Cell* cell = loaded.value().workbook.sheet(0U).cell_at(0U, 0U);
  ASSERT_NE(cell, nullptr);
  EXPECT_EQ(cell->formula_text, "=AddinValue");
}

TEST(PtgCodecUdfCall, AddinCallArgumentLimitDowngradesPastTheLastSlot) {
  Workbook wb = Workbook::create_empty();
  const std::size_t sheet_index = wb.add_sheet("Sheet1");
  const auto formula_with_arguments = [](std::uint32_t count) {
    std::string formula = "=_xll.F(";
    for (std::uint32_t i = 0U; i < count; ++i) {
      if (i != 0U) {
        formula.push_back(',');
      }
      formula.push_back('1');
    }
    formula.push_back(')');
    return formula;
  };
  const std::string formula254 = formula_with_arguments(254U);
  const std::string formula255 = formula_with_arguments(255U);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(sheet_index, 0U, 0U, formula254)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(sheet_index, 1U, 0U, formula255)));

  StructuredLogCapture log;
  auto xlsb = write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message;
  EXPECT_EQ(xlsb.value().diagnostics.downgraded_formula_count, 1U);
  EXPECT_EQ(CountEvent(log.records(), "\"event\":\"xlsb.writer.array_formula_downgraded\""), 1U);
  const std::vector<std::uint8_t> sheet_bin = ReadPart(xlsb.value().bytes, "xl/worksheets/sheet1.bin");
  const auto formulas = FormulaCells(sheet_bin);
  const std::optional<FormulaWire> encoded254 = ArrayFormulaWire(sheet_bin, CellKey{0U, 0U});
  ASSERT_TRUE(encoded254.has_value());
  ASSERT_GE(encoded254->rgce.size(), 11U);
  EXPECT_EQ(encoded254->rgce[0U] & 0x1FU, 0x19U);  // PtgNameX.
  EXPECT_EQ(encoded254->rgce[encoded254->rgce.size() - 3U], 255U);
  EXPECT_EQ(formulas.count(CellKey{1U, 0U}), 0U);

  auto loaded = read_xlsb(SpanOf(xlsb.value().bytes));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  const Cell* encoded = loaded.value().workbook.sheet(0U).cell_at(0U, 0U);
  ASSERT_NE(encoded, nullptr);
  EXPECT_EQ(encoded->formula_text, formula254);
}

TEST(PtgCodecUdfCall, TwoAddinBooksHoldingOneNameDecodeAlikeAndKeepTheirSlotsOnlyWithATail) {
  Workbook wb = Workbook::create_empty();
  const std::size_t sheet_index = wb.add_sheet("Sheet1");
  // Legacy cells keep their tokens in the cell record, where row 2's ixti is rewritten.
  wb.sheet(sheet_index).set_cell_formula(0U, 0U, "=_xll.F(1)");
  wb.sheet(sheet_index).set_cell_formula(1U, 0U, "=_xll.F(1)");
  auto initial = WriteWithoutFormulaDowngradeLog(wb);
  ASSERT_TRUE(static_cast<bool>(initial)) << initial.error().message;
  const std::vector<std::uint8_t> initial_workbook_bin = ReadPart(initial.value().bytes, "xl/workbook.bin");
  const std::vector<std::uint8_t> initial_sheet_bin = ReadPart(initial.value().bytes, "xl/worksheets/sheet1.bin");
  ASSERT_FALSE(initial_workbook_bin.empty());
  ASSERT_FALSE(initial_sheet_bin.empty());

  const std::vector<std::uint8_t> source_workbook_bin = WithSecondAddinBook(initial_workbook_bin);
  ASSERT_FALSE(source_workbook_bin.empty());
  EXPECT_EQ(AddinNameTexts(source_workbook_bin), (std::vector<std::string>{"F", "F"}));
  const auto source_xti = ExternSheetEntries(source_workbook_bin);
  ASSERT_TRUE(source_xti.has_value());
  ASSERT_EQ(source_xti->size(), 2U);
  EXPECT_NE((*source_xti)[0].book, (*source_xti)[1].book);

  const auto initial_cells = FormulaCells(initial_sheet_bin);
  ASSERT_NE(initial_cells.count(CellKey{1U, 0U}), 0U);
  std::vector<std::uint8_t> second_book_call = initial_cells.at(CellKey{1U, 0U}).rgce;
  ASSERT_GE(second_book_call.size(), 7U);
  ASSERT_EQ(second_book_call[0U] & 0x1FU, 0x19U);  // PtgNameX.
  ASSERT_EQ(load_u16(second_book_call.data() + 1U), 0U);
  store_u16(second_book_call.data() + 1U, 1U);
  const std::vector<std::uint8_t> source_sheet_bin =
      ReplaceFormulaTokens(initial_sheet_bin, CellKey{1U, 0U}, second_book_call);
  ASSERT_FALSE(source_sheet_bin.empty());

  for (const bool with_tail : {false, true}) {
    SCOPED_TRACE(with_tail ? "retained tail" : "no retained tail");
    const std::vector<std::uint8_t> sheet_bin =
        with_tail ? InsertOpaqueFutureRecordAfterSheetData(source_sheet_bin, OpaqueFutureRecordBlock())
                  : source_sheet_bin;
    ASSERT_FALSE(sheet_bin.empty());
    const std::vector<std::uint8_t> package = RepackWithEntries(
        initial.value().bytes, {{"xl/workbook.bin", source_workbook_bin}, {"xl/worksheets/sheet1.bin", sheet_bin}});

    auto source = read_xlsb(SpanOf(package));
    ASSERT_TRUE(static_cast<bool>(source)) << source.error().message;
    EXPECT_EQ(source.value().undecoded_formula_count, 0U);
    for (std::uint32_t row = 0U; row < 2U; ++row) {
      const Cell* cell = source.value().workbook.sheet(0U).cell_at(row, 0U);
      ASSERT_NE(cell, nullptr) << row;
      EXPECT_EQ(cell->formula_text, "=@_xll.F(1)") << row;
    }

    auto saved = WriteWithoutFormulaDowngradeLog(source.value().workbook);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
    const std::vector<std::uint8_t> saved_workbook_bin = ReadPart(saved.value().bytes, "xl/workbook.bin");
    const std::size_t book_count = with_tail ? 2U : 1U;
    EXPECT_EQ(CountRecordType(ExternalRecordTypes(saved_workbook_bin), kBrtSupAddin), book_count);
    EXPECT_EQ(AddinNameTexts(saved_workbook_bin), std::vector<std::string>(book_count, "F"));
    const auto saved_xti = ExternSheetEntries(saved_workbook_bin);
    ASSERT_TRUE(saved_xti.has_value());
    ASSERT_EQ(saved_xti->size(), book_count);
    for (std::size_t i = 0U; i < book_count; ++i) {
      EXPECT_EQ((*saved_xti)[i].book, (*source_xti)[i].book) << i;
      EXPECT_EQ((*saved_xti)[i].first, -2) << i;
      EXPECT_EQ((*saved_xti)[i].last, -2) << i;
    }

    auto reloaded = read_xlsb(SpanOf(saved.value().bytes));
    ASSERT_TRUE(static_cast<bool>(reloaded)) << reloaded.error().message;
    for (std::uint32_t row = 0U; row < 2U; ++row) {
      const Cell* cell = reloaded.value().workbook.sheet(0U).cell_at(row, 0U);
      ASSERT_NE(cell, nullptr) << row;
      EXPECT_EQ(cell->formula_text, "=@_xll.F(1)") << row;
    }
  }
}

TEST(PtgCodecUdfCall, AlwaysCalcCombinesRegisteredAndOtherCauses) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(HostSpec("HOSTALWAYS", true))));
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(HostSpec("HOSTMANUAL", false))));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("VolatileName", "=NOW()")));

  const std::array<std::string_view, 19> formulas = {"=HOSTALWAYS(1)",
                                                     "=HOSTMANUAL(1)",
                                                     "=UNKNOWNUDF(1)",
                                                     "=SUM(1,2)",
                                                     "=HOSTMANUAL(1)+NOW()",
                                                     "=HOSTMANUAL(1)+HOSTALWAYS(1)",
                                                     "=NOW()",
                                                     "=HOSTMANUAL(1)+UNKNOWNUDF(1)",
                                                     "=HOSTMANUAL(1)+VolatileName",
                                                     "=HOSTMANUAL(1)+A1(1)",
                                                     "=HOSTMANUAL(1)+_xludf.HOSTALWAYS(1)",
                                                     "=HOSTMANUAL(1)+_xll.HOSTALWAYS(1)",
                                                     "=_xludf.HOSTMANUAL(1)",
                                                     "=_xll.HOSTMANUAL(1)",
                                                     "=LET(HostManual,LAMBDA(v,v),_xlfn.HostManual(1))",
                                                     "=Src.xlsx!HOSTALWAYS(1)",
                                                     "=Src.xlsx!HOSTMANUAL(1)",
                                                     "=Src.xlsx!UNKNOWNUDF(1)",
                                                     "=Src.xlsx!HOSTMANUAL(1)+NOW()"};
  const std::array<bool, 19> expected = {true, false, true,  false, true, true, true,  true, true, true,
                                         true, true,  false, false, true, true, false, true, true};
  for (std::uint32_t row = 0U; row < formulas.size(); ++row) {
    if (row >= 10U && row < 15U) {
      // Preserve storage prefixes so lexical and host lookup exercise them as written.
      wb.sheet(0U).set_cell_formula(row, 0U, std::string(formulas[row]));
    } else {
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 0U, std::string(formulas[row])))) << formulas[row];
    }
  }

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  auto xlsx = io::write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message;
  EXPECT_EQ(xlsx.value().diagnostics.downgraded_formula_count, 0U);
  for (std::uint32_t row = 0U; row < formulas.size(); ++row) {
    const std::string cell = "A" + std::to_string(row + 1U);
    const auto has_ca = XlsxFormulaHasCa(xlsx.value().bytes, cell);
    ASSERT_TRUE(has_ca.has_value()) << cell;
    EXPECT_EQ(*has_ca, expected[row]) << formulas[row];
  }

  auto xlsb = WriteWithoutFormulaDowngradeLog(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message;
  EXPECT_EQ(xlsb.value().diagnostics.downgraded_formula_count, 0U);
  const std::vector<std::uint8_t> sheet_bin = ReadPart(xlsb.value().bytes, "xl/worksheets/sheet1.bin");
  const auto cells = FormulaCells(sheet_bin);
  for (std::uint32_t row = 0U; row < formulas.size(); ++row) {
    const auto it = cells.find(CellKey{row, 0U});
    ASSERT_NE(it, cells.end()) << formulas[row];
    EXPECT_EQ((it->second.flags & 0x0002U) != 0U, expected[row]) << formulas[row];
  }
  // A1, A2 and A5 are dynamic-array cells, whose tokens sit in BrtArrFmla; A7 is a legacy cell.
  const std::optional<FormulaWire> always = ArrayFormulaWire(sheet_bin, CellKey{0U, 0U});
  const std::optional<FormulaWire> manual = ArrayFormulaWire(sheet_bin, CellKey{1U, 0U});
  const std::optional<FormulaWire> manual_now = ArrayFormulaWire(sheet_bin, CellKey{4U, 0U});
  ASSERT_TRUE(always.has_value());
  ASSERT_TRUE(manual.has_value());
  ASSERT_TRUE(manual_now.has_value());
  EXPECT_TRUE(HasPtgAttrSemi(manual_now->rgce));
  EXPECT_TRUE(HasPtgAttrSemi(cells.at(CellKey{6U, 0U}).rgce));
  EXPECT_FALSE(HasPtgAttrSemi(always->rgce));
  EXPECT_FALSE(HasPtgAttrSemi(manual->rgce));
}

TEST(PtgCodecUdfCall, StaleRegisteredHostCellStaysUnmarkedUnderAutomaticCalculation) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(HostSpec("HOSTMANUAL", false))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=HOSTMANUAL(1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=SUM(1,2)")));

  auto xlsx = io::write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message;
  const auto host_ca = XlsxFormulaHasCa(xlsx.value().bytes, "A1");
  const auto sum_ca = XlsxFormulaHasCa(xlsx.value().bytes, "A2");
  ASSERT_TRUE(host_ca.has_value());
  ASSERT_TRUE(sum_ca.has_value());
  EXPECT_FALSE(*host_ca);
  EXPECT_TRUE(*sum_ca);

  auto xlsb = WriteWithoutFormulaDowngradeLog(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message;
  const auto formulas = FormulaCells(ReadPart(xlsb.value().bytes, "xl/worksheets/sheet1.bin"));
  ASSERT_NE(formulas.count(CellKey{0U, 0U}), 0U);
  ASSERT_NE(formulas.count(CellKey{1U, 0U}), 0U);
  EXPECT_EQ(formulas.at(CellKey{0U, 0U}).flags & 0x0002U, 0U);
  EXPECT_EQ(formulas.at(CellKey{1U, 0U}).flags & 0x0002U, 0x0002U);
}

TEST(PtgCodecUdfCall, BlockedDynamicArrayKeepsAlwaysCalcWithRegisteredManualHost) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(HostSpec("HOSTMANUAL", false))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=HOSTMANUAL(1)")));
  wb.sheet(0U).set_cell_dynamic_array(0U, 0U, true);
  ASSERT_TRUE(static_cast<bool>(wb.restore_blocked_spill(0U, 0U, 0U, 2U, 1U, SpillCause::kOccupied)));
  ASSERT_TRUE(wb.sheet(0U).blocked_spill_footprint_at(0U, 0U).has_value());

  auto xlsx = io::write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message;
  const auto xlsx_ca = XlsxFormulaHasCa(xlsx.value().bytes, "A1");
  ASSERT_TRUE(xlsx_ca.has_value());
  EXPECT_TRUE(*xlsx_ca);
  const auto xlsx_aca = XlsxFormulaHasAca(xlsx.value().bytes, "A1");
  ASSERT_TRUE(xlsx_aca.has_value());
  EXPECT_TRUE(*xlsx_aca);

  auto xlsb = WriteWithoutFormulaDowngradeLog(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message;
  EXPECT_EQ(xlsb.value().diagnostics.downgraded_formula_count, 0U);
  const std::vector<std::uint8_t> sheet_bin = ReadPart(xlsb.value().bytes, "xl/worksheets/sheet1.bin");
  const auto array_flag = XlsbArrayFormulaHasAlwaysCalc(sheet_bin, CellKey{0U, 0U});
  ASSERT_TRUE(array_flag.has_value());
  EXPECT_TRUE(*array_flag);
  const auto cells = FormulaCells(sheet_bin);
  const auto cell = cells.find(CellKey{0U, 0U});
  ASSERT_NE(cell, cells.end());
  EXPECT_EQ(cell->second.flags & 0x0002U, 0x0002U);
}

TEST(PtgCodecUdfCall, DynamicArrayAlwaysCalcMatchesBetweenContainers) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(HostSpec("HOSTALWAYS", true))));
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(HostSpec("HOSTMANUAL", false))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=HOSTALWAYS(1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=HOSTMANUAL(1)")));
  wb.sheet(0U).set_cell_dynamic_array(0U, 0U, true);
  wb.sheet(0U).set_cell_dynamic_array(1U, 0U, true);
  wb.sheet(0U).set_cell_cached_value(0U, 0U, Value::number(1.0));
  wb.sheet(0U).set_cell_cached_value(1U, 0U, Value::number(1.0));

  auto xlsx = io::write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message;
  for (const auto& [cell_ref, expected] : {std::pair{"A1", true}, std::pair{"A2", false}}) {
    const auto has_aca = XlsxFormulaHasAca(xlsx.value().bytes, cell_ref);
    ASSERT_TRUE(has_aca.has_value()) << cell_ref;
    EXPECT_EQ(*has_aca, expected) << cell_ref;
  }

  auto xlsb = WriteWithoutFormulaDowngradeLog(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message;
  EXPECT_EQ(xlsb.value().diagnostics.downgraded_formula_count, 0U);
  const std::vector<std::uint8_t> sheet_bin = ReadPart(xlsb.value().bytes, "xl/worksheets/sheet1.bin");
  const auto cells = FormulaCells(sheet_bin);
  ASSERT_NE(cells.count(CellKey{0U, 0U}), 0U);
  ASSERT_NE(cells.count(CellKey{1U, 0U}), 0U);
  for (const auto& [anchor, expected] : {std::pair{CellKey{0U, 0U}, true}, std::pair{CellKey{1U, 0U}, false}}) {
    const auto has_always = XlsbArrayFormulaHasAlwaysCalc(sheet_bin, anchor);
    ASSERT_TRUE(has_always.has_value()) << anchor.first;
    EXPECT_EQ(*has_always, expected) << anchor.first;
  }
  EXPECT_EQ(cells.at(CellKey{0U, 0U}).flags & 0x0002U, 0x0002U);
  EXPECT_EQ(cells.at(CellKey{1U, 0U}).flags & 0x0002U, 0U);
}

TEST(PtgCodecUdfCall, RegisteredHostInDefinedNameBodySetsAlwaysCalcAndSuppressesManualStaleMark) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(HostSpec("HOSTALWAYS", true))));
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(HostSpec("HOSTMANUAL", false))));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("AlwaysName", "=HOSTALWAYS(1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("ManualName", "=HOSTMANUAL(1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=AlwaysName")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=ManualName")));
  wb.set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(wb.saves_stale_formulas());

  auto xlsx = io::write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message;
  const auto always_ca = XlsxFormulaHasCa(xlsx.value().bytes, "A1");
  const auto manual_ca = XlsxFormulaHasCa(xlsx.value().bytes, "A2");
  ASSERT_TRUE(always_ca.has_value());
  ASSERT_TRUE(manual_ca.has_value());
  EXPECT_TRUE(*always_ca);
  EXPECT_FALSE(*manual_ca);

  auto xlsb = WriteWithoutFormulaDowngradeLog(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message;
  const auto cells = FormulaCells(ReadPart(xlsb.value().bytes, "xl/worksheets/sheet1.bin"));
  ASSERT_NE(cells.count(CellKey{0U, 0U}), 0U);
  ASSERT_NE(cells.count(CellKey{1U, 0U}), 0U);
  EXPECT_EQ(cells.at(CellKey{0U, 0U}).flags & 0x0002U, 0x0002U);
  EXPECT_EQ(cells.at(CellKey{1U, 0U}).flags & 0x0002U, 0U);
}

TEST(PtgCodecUdfCall, RegisteredManualFunctionOverridesLoadedAlwaysCalcMark) {
  for (const std::string_view extension : {std::string_view(".xlsx"), std::string_view(".xlsb")}) {
    SCOPED_TRACE(extension);
    Workbook wb = LoadFixture(extension);
    ASSERT_EQ(wb.sheet_count(), 1U);
    const Cell* original = wb.sheet(0U).cell_at(1U, 5U);  // F2 is saved with ca / fAlwaysCalc.
    ASSERT_NE(original, nullptr);
    ASSERT_EQ(original->formula_text, "=@MYUDF(1)");
    ASSERT_TRUE(static_cast<bool>(wb.add_host_function(HostSpec("MYUDF", false))));

    if (extension == ".xlsx") {
      auto saved = io::write_ooxml_with_result(wb);
      ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
      const auto has_ca = XlsxFormulaHasCa(saved.value().bytes, "F2");
      ASSERT_TRUE(has_ca.has_value());
      EXPECT_FALSE(*has_ca);
    } else {
      auto saved = WriteWithoutFormulaDowngradeLog(wb);
      ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
      const auto cells = FormulaCells(ReadPart(saved.value().bytes, "xl/worksheets/sheet1.bin"));
      ASSERT_NE(cells.count(CellKey{1U, 5U}), 0U);
      EXPECT_EQ(cells.at(CellKey{1U, 5U}).flags & 0x0002U, 0U);
    }
  }
}

TEST(PtgCodecUdfCall, TooManyFunctionArgumentsDowngradeOnlyInXlsb) {
  Workbook wb = Workbook::create_empty();
  const std::size_t sheet_index = wb.add_sheet("Sheet1");
  const auto formula_with_arguments = [](std::uint32_t count) {
    std::string formula = "=TOOMANY(";
    for (std::uint32_t i = 0U; i < count; ++i) {
      if (i != 0U) {
        formula.push_back(',');
      }
      formula.push_back('1');
    }
    formula.push_back(')');
    return formula;
  };
  const std::string formula254 = formula_with_arguments(254U);
  const std::string formula255 = formula_with_arguments(255U);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(sheet_index, 0U, 0U, formula254)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(sheet_index, 1U, 0U, formula255)));
  wb.sheet(sheet_index).set_cell_cached_value(0U, 0U, Value::number(42.0));
  wb.sheet(sheet_index).set_cell_cached_value(1U, 0U, Value::number(43.0));

  StructuredLogCapture log;
  auto xlsb = write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message;
  EXPECT_EQ(xlsb.value().diagnostics.downgraded_formula_count, 1U);
  EXPECT_EQ(CountEvent(log.records(), "\"event\":\"xlsb.writer.array_formula_downgraded\""), 1U);
  const std::vector<std::uint8_t> sheet_bin = ReadPart(xlsb.value().bytes, "xl/worksheets/sheet1.bin");
  const auto formulas = FormulaCells(sheet_bin);
  const std::optional<FormulaWire> encoded254 = ArrayFormulaWire(sheet_bin, CellKey{0U, 0U});
  ASSERT_TRUE(encoded254.has_value());
  ASSERT_GE(encoded254->rgce.size(), 4U);
  EXPECT_EQ(encoded254->rgce[encoded254->rgce.size() - 3U], 255U);
  EXPECT_EQ(formulas.count(CellKey{1U, 0U}), 0U);
  auto xlsb_read = read_xlsb(SpanOf(xlsb.value().bytes));
  ASSERT_TRUE(static_cast<bool>(xlsb_read)) << xlsb_read.error().message;
  const Sheet& xlsb_sheet = xlsb_read.value().workbook.sheet(0U);
  const Cell* encoded = xlsb_sheet.cell_at(0U, 0U);
  ASSERT_NE(encoded, nullptr);
  EXPECT_EQ(encoded->formula_text, formula254);
  EXPECT_EQ(encoded->cached_value, Value::number(42.0));
  const Cell* downgraded = xlsb_sheet.cell_at(1U, 0U);
  ASSERT_NE(downgraded, nullptr);
  EXPECT_TRUE(downgraded->formula_text.empty());
  EXPECT_EQ(downgraded->cached_value, Value::number(43.0));

  auto xlsx = io::write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message;
  EXPECT_EQ(xlsx.value().diagnostics.downgraded_formula_count, 0U);
  auto xlsx_read = io::read_ooxml(SpanOf(xlsx.value().bytes));
  ASSERT_TRUE(static_cast<bool>(xlsx_read)) << xlsx_read.error().message;
  const Sheet& xlsx_sheet = xlsx_read.value().workbook.sheet(0U);
  const Cell* preserved254 = xlsx_sheet.cell_at(0U, 0U);
  const Cell* preserved255 = xlsx_sheet.cell_at(1U, 0U);
  ASSERT_NE(preserved254, nullptr);
  ASSERT_NE(preserved255, nullptr);
  EXPECT_EQ(preserved254->formula_text, formula254);
  EXPECT_EQ(preserved255->formula_text, formula255);
}

TEST(PtgCodecUdfCall, OpaqueTailRetainsAddinBooksXtiAndSourceNameSlots) {
  Workbook wb = Workbook::create_empty();
  const std::size_t sheet_index = wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Ordinary", "1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(sheet_index, 0U, 0U, "=[Book.xlsx]Sheet1!A1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(sheet_index, 1U, 0U, "=_xll.XLLFN(1)")));
  wb.sheet(sheet_index).set_cell_formula(2U, 0U, "=[0]!Ordinary");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(sheet_index, 3U, 0U, "=MYUDF(1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(sheet_index, 4U, 0U, "=_xludf.MYUDF(1)")));

  auto initial = WriteWithoutFormulaDowngradeLog(wb);
  ASSERT_TRUE(static_cast<bool>(initial)) << initial.error().message;
  EXPECT_EQ(initial.value().diagnostics.downgraded_formula_count, 0U);
  const std::vector<std::uint8_t> initial_workbook_bin = ReadPart(initial.value().bytes, "xl/workbook.bin");
  const std::vector<std::uint8_t> initial_sheet_bin = ReadPart(initial.value().bytes, "xl/worksheets/sheet1.bin");
  ASSERT_FALSE(initial_workbook_bin.empty());
  ASSERT_FALSE(initial_sheet_bin.empty());
  EXPECT_EQ(AddinNameTexts(initial_workbook_bin), (std::vector<std::string>{"XLLFN"}));

  const auto initial_xti = ExternSheetEntries(initial_workbook_bin);
  ASSERT_TRUE(initial_xti.has_value());
  ASSERT_EQ(initial_xti->size(), 3U);
  EXPECT_EQ((*initial_xti)[0].book, 0U);  // package link
  EXPECT_EQ((*initial_xti)[0].first, 0);
  EXPECT_EQ((*initial_xti)[0].last, 0);
  EXPECT_EQ((*initial_xti)[1].book, 1U);  // this workbook
  EXPECT_EQ((*initial_xti)[1].first, -2);
  EXPECT_EQ((*initial_xti)[1].last, -2);
  EXPECT_EQ((*initial_xti)[2].book, 2U);  // add-in supporting book
  EXPECT_EQ((*initial_xti)[2].first, -2);
  EXPECT_EQ((*initial_xti)[2].last, -2);

  const auto initial_formulas = FormulaCells(initial_sheet_bin);
  ASSERT_NE(initial_formulas.count(CellKey{0U, 0U}), 0U);
  ASSERT_NE(initial_formulas.count(CellKey{1U, 0U}), 0U);
  ASSERT_NE(initial_formulas.count(CellKey{2U, 0U}), 0U);
  const auto& external_ref = initial_formulas.at(CellKey{0U, 0U}).rgce;
  const std::optional<FormulaWire> addin_wire = ArrayFormulaWire(initial_sheet_bin, CellKey{1U, 0U});
  ASSERT_TRUE(addin_wire.has_value());
  const auto& addin_call = addin_wire->rgce;
  const auto& self_ref = initial_formulas.at(CellKey{2U, 0U}).rgce;
  ASSERT_GE(external_ref.size(), 7U);
  ASSERT_GE(addin_call.size(), 7U);
  ASSERT_GE(self_ref.size(), 7U);
  EXPECT_EQ(external_ref[0] & 0x1FU, 0x1AU);  // PtgRef3d.
  EXPECT_EQ(addin_call[0] & 0x1FU, 0x19U);    // PtgNameX.
  EXPECT_EQ(self_ref[0] & 0x1FU, 0x19U);      // PtgNameX.
  EXPECT_EQ(load_u16(external_ref.data() + 1U), 0U);
  EXPECT_EQ(load_u16(self_ref.data() + 1U), 1U);
  EXPECT_EQ(load_u16(addin_call.data() + 1U), 2U);

  // Add an unused name and a case-folded duplicate after the first name;
  // both are source slots and must survive in exactly this order.
  const std::vector<std::uint8_t> source_workbook_bin =
      AddinNamesAfterLastRecord(initial_workbook_bin, {"unused", "xllfn"});
  ASSERT_FALSE(source_workbook_bin.empty());
  const std::vector<std::string> source_addin_names = {"XLLFN", "unused", "xllfn"};
  EXPECT_EQ(AddinNameTexts(source_workbook_bin), source_addin_names);

  const std::vector<std::uint8_t> opaque_frt = OpaqueFutureRecordBlock();
  const std::vector<std::uint8_t> source_sheet_bin =
      InsertOpaqueFutureRecordAfterSheetData(initial_sheet_bin, opaque_frt);
  ASSERT_FALSE(source_sheet_bin.empty());
  const std::vector<std::uint8_t> source_package =
      RepackWithEntries(initial.value().bytes,
                        {{"xl/workbook.bin", source_workbook_bin}, {"xl/worksheets/sheet1.bin", source_sheet_bin}});

  auto source_read = read_xlsb(SpanOf(source_package));
  ASSERT_TRUE(static_cast<bool>(source_read)) << source_read.error().message;
  const Sheet& source_sheet = source_read.value().workbook.sheet(0U);
  const XlsbSheetTail& source_tail = source_sheet.xlsb_tail();
  ASSERT_EQ(source_tail.extern_sheets.size(), initial_xti->size());
  ASSERT_NE(std::search(source_tail.before_merges.begin(), source_tail.before_merges.end(), opaque_frt.begin(),
                        opaque_frt.end()),
            source_tail.before_merges.end());
  for (std::uint32_t row = 0U; row < 5U; ++row) {
    ASSERT_NE(source_sheet.cell_at(row, 0U), nullptr) << row;
  }
  EXPECT_EQ(source_sheet.cell_at(0U, 0U)->formula_text, "=[Book.xlsx]Sheet1!A1");
  EXPECT_EQ(source_sheet.cell_at(1U, 0U)->formula_text, "=_xll.XLLFN(1)");
  EXPECT_EQ(source_sheet.cell_at(2U, 0U)->formula_text, "=[0]!Ordinary");
  EXPECT_EQ(source_sheet.cell_at(3U, 0U)->formula_text, "=MYUDF(1)");
  EXPECT_EQ(source_sheet.cell_at(4U, 0U)->formula_text, "=MYUDF(1)");

  const std::size_t addin_index = load_u16(addin_call.data() + 1U);
  ASSERT_LT(addin_index, source_tail.extern_sheets.size());

  Workbook& retained = source_read.value().workbook;
  ASSERT_TRUE(static_cast<bool>(retained.set_cell_formula(0U, 5U, 0U, "=_xll.zeta(1)")));
  ASSERT_TRUE(static_cast<bool>(retained.set_cell_formula(0U, 6U, 0U, "=_xll.alpha(1)")));
  auto saved = WriteWithoutFormulaDowngradeLog(retained);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  EXPECT_EQ(saved.value().diagnostics.downgraded_formula_count, 0U);

  ASSERT_NE(source_tail.extern_sheets[addin_index].addin_names, nullptr);
  EXPECT_EQ(*source_tail.extern_sheets[addin_index].addin_names, source_addin_names);

  const std::vector<std::uint8_t> saved_workbook_bin = ReadPart(saved.value().bytes, "xl/workbook.bin");
  EXPECT_EQ(AddinNameTexts(saved_workbook_bin),
            (std::vector<std::string>{"XLLFN", "unused", "xllfn", "alpha", "zeta"}));
  const auto saved_xti = ExternSheetEntries(saved_workbook_bin);
  ASSERT_TRUE(saved_xti.has_value());
  ASSERT_EQ(saved_xti->size(), initial_xti->size());
  for (std::size_t i = 0U; i < initial_xti->size(); ++i) {
    EXPECT_EQ((*saved_xti)[i].book, (*initial_xti)[i].book) << i;
    EXPECT_EQ((*saved_xti)[i].first, (*initial_xti)[i].first) << i;
    EXPECT_EQ((*saved_xti)[i].last, (*initial_xti)[i].last) << i;
  }

  const std::vector<std::uint8_t> saved_sheet_bin = ReadPart(saved.value().bytes, "xl/worksheets/sheet1.bin");
  const auto saved_formulas = FormulaCells(saved_sheet_bin);
  for (std::uint32_t row = 0U; row < 7U; ++row) {
    ASSERT_NE(saved_formulas.count(CellKey{row, 0U}), 0U) << row;
  }
  for (std::uint32_t row = 0U; row < 3U; ++row) {
    EXPECT_EQ(saved_formulas.at(CellKey{row, 0U}).rgce, initial_formulas.at(CellKey{row, 0U}).rgce) << row;
  }
  const std::optional<FormulaWire> zeta_call = ArrayFormulaWire(saved_sheet_bin, CellKey{5U, 0U});
  const std::optional<FormulaWire> alpha_call = ArrayFormulaWire(saved_sheet_bin, CellKey{6U, 0U});
  ASSERT_TRUE(zeta_call.has_value());
  ASSERT_TRUE(alpha_call.has_value());
  ASSERT_GE(zeta_call->rgce.size(), 7U);
  ASSERT_GE(alpha_call->rgce.size(), 7U);
  EXPECT_EQ(load_u32(zeta_call->rgce.data() + 3U), 5U);
  EXPECT_EQ(load_u32(alpha_call->rgce.data() + 3U), 4U);
  const auto saved_tail = read_xlsb(SpanOf(saved.value().bytes));
  ASSERT_TRUE(static_cast<bool>(saved_tail)) << saved_tail.error().message;
  const auto& reloaded_tail = saved_tail.value().workbook.sheet(0U).xlsb_tail();
  ASSERT_NE(std::search(reloaded_tail.before_merges.begin(), reloaded_tail.before_merges.end(), opaque_frt.begin(),
                        opaque_frt.end()),
            reloaded_tail.before_merges.end());
  const Sheet& reloaded_sheet = saved_tail.value().workbook.sheet(0U);
  const std::array<std::string_view, 7> expected_formulas = {
      "=[Book.xlsx]Sheet1!A1", "=_xll.XLLFN(1)", "=[0]!Ordinary", "=MYUDF(1)", "=MYUDF(1)",
      "=_xll.zeta(1)",         "=_xll.alpha(1)"};
  for (std::uint32_t row = 0U; row < expected_formulas.size(); ++row) {
    const Cell* cell = reloaded_sheet.cell_at(row, 0U);
    ASSERT_NE(cell, nullptr) << row;
    EXPECT_EQ(cell->formula_text, expected_formulas[row]) << row;
  }
}

TEST(PtgCodecUdfCall, RetainedTailKeepsDistinctAddinBooksAndRepeatedXtiSlots) {
  Workbook wb = Workbook::create_empty();
  const std::size_t sheet_index = wb.add_sheet("Sheet1");
  ASSERT_TRUE(wb.set_cell_formula(sheet_index, 0U, 0U, "=_xll.Second(1)"));

  XlsbExternSheetEntry first;
  first.unresolved = true;
  first.addin_names = std::make_shared<std::vector<std::string>>(std::vector<std::string>{"First"});
  XlsbExternSheetEntry second = first;
  second.addin_names = std::make_shared<std::vector<std::string>>(std::vector<std::string>{"Second"});
  XlsbSheetTail tail;
  tail.before_merges = OpaqueFutureRecordBlock();
  tail.extern_sheets = {first, second, first};
  wb.sheet(sheet_index).set_xlsb_tail(std::move(tail));

  auto saved = WriteWithoutFormulaDowngradeLog(wb);
  ASSERT_TRUE(saved) << saved.error().message;
  const auto read = read_xlsb(SpanOf(saved.value().bytes));
  ASSERT_TRUE(read) << read.error().message;
  EXPECT_TRUE(read.value().workbook.xti_order().empty());
  const Sheet& sheet = read.value().workbook.sheet(0U);
  const auto& entries = sheet.xlsb_tail().extern_sheets;
  ASSERT_EQ(entries.size(), 3U);
  ASSERT_NE(entries[0].addin_names, nullptr);
  ASSERT_NE(entries[1].addin_names, nullptr);
  EXPECT_EQ(entries[0].addin_names, entries[2].addin_names);
  EXPECT_NE(entries[0].addin_names, entries[1].addin_names);
  EXPECT_EQ(*entries[0].addin_names, (std::vector<std::string>{"First"}));
  EXPECT_EQ(*entries[1].addin_names, (std::vector<std::string>{"Second"}));
  const Cell* cell = sheet.cell_at(0U, 0U);
  ASSERT_NE(cell, nullptr);
  EXPECT_EQ(cell->formula_text, "=_xll.Second(1)");
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
