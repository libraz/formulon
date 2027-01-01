#pragma once

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

#include <algorithm>
#include <cstdint>
#include <cstdio>
#include <cstdlib>
#include <functional>
#include <map>
#include <set>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "cf/cf_types.h"
#include "defined_name.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "external_book.h"
#include "external_link.h"
#include "gtest/gtest-spi.h"
#include "gtest/gtest.h"
#include "io/ooxml/external_link_reader.h"
#include "io/ooxml/workbook_rels_reader.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "miniz.h"
#include "passthrough_part.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "support/roundtrip_symmetry.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace external_link_fixture_test {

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
    const std::size_t read = std::fread(out.data(), 1, out.size(), file);
    if (read != out.size()) {
      ADD_FAILURE() << "short read on fixture: " << path;
      out.clear();
    }
  }
  std::fclose(file);
  return out;
}
/// Loads `<stem>.xlsx` or `<stem>.xlsb`, dispatching on the extension so
/// both readers run against the same expectations below.
inline Workbook LoadFixture(const std::string& stem, const std::string& extension) {
  const std::string path = std::string(FORMULON_FIXTURES_DIR) + "/excel/" + stem + extension;
  const std::vector<std::uint8_t> bytes = ReadFileBytes(path);
  if (bytes.empty()) {
    return Workbook::create_empty();
  }
  const io::ByteSpan span{bytes.data(), bytes.size()};
  if (extension == ".xlsb") {
    auto result_or = io::xlsb::read_xlsb(span);
    EXPECT_TRUE(static_cast<bool>(result_or)) << path << ": " << (result_or ? "" : result_or.error().message());
    if (!result_or) {
      return Workbook::create_empty();
    }
    return std::move(result_or.value().workbook);
  }
  auto result_or = io::read_ooxml(span);
  EXPECT_TRUE(static_cast<bool>(result_or)) << path << ": " << (result_or ? "" : result_or.error().message());
  if (!result_or) {
    return Workbook::create_empty();
  }
  return std::move(result_or.value().workbook);
}
inline std::string FormulaAt(const Workbook& wb, std::uint32_t row) {
  const Cell* cell = wb.sheet(0).cell_at(row - 1U, 0U);
  return cell == nullptr ? std::string() : cell->formula_text;
}
using PartEdit = std::function<std::string(std::string)>;
/// The fixture `<stem>.xlsx` with each named entry rewritten by its edit.
inline std::vector<std::uint8_t> EditedFixture(const std::string& stem, const std::map<std::string, PartEdit>& edits) {
  const std::vector<std::uint8_t> src = ReadFileBytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/" + stem + ".xlsx");
  std::map<std::string, std::string> rewritten;
  for (const auto& [name, edit] : edits) {
    std::string bytes;
    EXPECT_TRUE(test::extract_part(test::span_of(src), name, &bytes));
    std::string edited = edit(bytes);
    EXPECT_NE(edited, bytes) << "edit did not apply to " << name;
    rewritten[name] = std::move(edited);
  }
  return test::replace_parts(test::span_of(src), rewritten);
}
inline PartEdit Replace(std::string from, std::string to) {
  return [from = std::move(from), to = std::move(to)](std::string text) {
    const std::size_t at = text.find(from);
    if (at != std::string::npos) {
      text.replace(at, from.size(), to);
    }
    return text;
  };
}
inline Workbook LoadBytes(const std::vector<std::uint8_t>& bytes) {
  auto result_or = io::read_ooxml(io::ByteSpan{bytes.data(), bytes.size()});
  EXPECT_TRUE(static_cast<bool>(result_or)) << (result_or ? "" : result_or.error().message());
  if (!result_or) {
    return Workbook::create_empty();
  }
  return std::move(result_or.value().workbook);
}
constexpr const char* kSheet1 = "xl/worksheets/sheet1.xml";
constexpr const char* kLink1 = "xl/externalLinks/externalLink1.xml";
constexpr const char* kLink1Rels = "xl/externalLinks/_rels/externalLink1.xml.rels";
/// The named part of a zip package, empty when absent.
inline std::string ZipPart(const std::vector<std::uint8_t>& package, const char* name) {
  mz_zip_archive zip{};
  if (mz_zip_reader_init_mem(&zip, package.data(), package.size(), 0) == MZ_FALSE) {
    ADD_FAILURE() << "not a zip package";
    return {};
  }
  std::size_t size = 0;
  void* data = mz_zip_reader_extract_file_to_heap(&zip, name, &size, 0);
  std::string out = data != nullptr ? std::string(static_cast<const char*>(data), size) : std::string();
  mz_free(data);
  mz_zip_reader_end(&zip);
  return out;
}
/// The payload of every record of type `wanted` in an xlsb part, in order.
inline std::vector<std::string> RecordPayloads(const std::string& part, std::uint32_t wanted) {
  std::vector<std::string> out;
  std::size_t at = 0;
  const auto varint = [&](int max_bytes) {
    std::uint32_t value = 0;
    for (int i = 0; i < max_bytes && at < part.size(); ++i) {
      const auto byte = static_cast<std::uint8_t>(part[at++]);
      value |= static_cast<std::uint32_t>(byte & 0x7FU) << (7 * i);
      if ((byte & 0x80U) == 0U) {
        break;
      }
    }
    return value;
  };
  while (at < part.size()) {
    const std::uint32_t type = varint(2);
    const std::uint32_t size = varint(4);
    if (type == wanted) {
      out.push_back(part.substr(at, size));
    }
    at += size;
  }
  return out;
}
// Names each instantiation after its container extension without the dot,
// so the two cases read as `xlsx` and `xlsb`. It is a free function rather
// than a lambda spelled inside the macro argument because the macro expands
// around a parameter of its own named `info`, which a lambda parameter of
// that name shadows.
inline std::string ContainerSuffixName(const ::testing::TestParamInfo<const char*>& info) {
  return std::string(info.param).substr(1);
}
inline Workbook LoadXlsbBytes(const std::vector<std::uint8_t>& bytes) {
  auto result_or = io::xlsb::read_xlsb(io::ByteSpan{bytes.data(), bytes.size()});
  EXPECT_TRUE(static_cast<bool>(result_or)) << (result_or ? "" : result_or.error().message());
  if (!result_or) {
    return Workbook::create_empty();
  }
  return std::move(result_or.value().workbook);
}
/// The text between each `open` and the next `close` in `part`, in document order.
inline std::vector<std::string> TextsBetween(const std::string& part, std::string_view open, std::string_view close) {
  std::vector<std::string> out;
  for (std::size_t at = part.find(open); at != std::string::npos; at = part.find(open, at)) {
    at += open.size();
    const std::size_t end = part.find(close, at);
    if (end == std::string::npos) {
      break;
    }
    out.push_back(part.substr(at, end - at));
    at = end;
  }
  return out;
}
inline std::string LinkRelsPart(std::size_t number, const char* extension) {
  return "xl/externalLinks/_rels/externalLink" + std::to_string(number) +
         (std::string_view(extension) == ".xlsb" ? ".bin" : ".xml") + ".rels";
}

}  // namespace external_link_fixture_test
}  // namespace formulon
