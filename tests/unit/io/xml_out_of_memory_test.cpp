//
// A load or save during which an XML allocation failed is refused with
// `kOutOfMemory`, whichever allocation it was, and never goes on without the
// content that had no memory.

#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "io/xml_utils.h"
#include "support/refused_xml_allocation.h"
#include "support/roundtrip_symmetry.h"
#include "utils/error.h"
#include "utils/strings.h"
#include "workbook.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace io {
namespace {

// Refuses each XML allocation of `call` in turn; `call` returns the code it ends with.
template <typename Call>
void ExpectEveryRefusalReported(const std::string& what, const Call& call) {
  for (std::int64_t at = 0;; ++at) {
    const test::RefusedXmlAllocation one(at);
    const FormulonErrorCode code = call();
    if (!one.reached()) {
      EXPECT_EQ(code, FormulonErrorCode::kOk) << what;
      EXPECT_GT(at, 0) << what;
      return;
    }
    EXPECT_EQ(code, FormulonErrorCode::kOutOfMemory) << what << " allocation " << at;
  }
}

template <typename Result>
FormulonErrorCode CodeOf(const Result& result) {
  return result ? FormulonErrorCode::kOk : result.error().code;
}

Workbook Loaded(const std::vector<std::uint8_t>& bytes, bool xlsb) {
  if (xlsb) {
    auto read = xlsb::read_xlsb(test::span_of(bytes));
    return std::move(read.value().workbook);
  }
  auto read = read_ooxml(test::span_of(bytes));
  return std::move(read.value().workbook);
}

TEST(XmlOutOfMemory, EveryRefusedAllocationOfALoadOrSaveIsReported) {
  for (const char* file : {"cf_custom_icon_set.xlsx", "cf_custom_icon_set.xlsb", "rich_errors/b3_mixed.xlsx",
                           "cf_dv_external_link/x14_cf_real_path_link_excel_saved.xlsx"}) {
    const std::vector<std::uint8_t> bytes =
        test::read_file_bytes(std::string(FORMULON_FIXTURES_DIR) + "/excel/" + file);
    ASSERT_FALSE(bytes.empty()) << file;
    const bool xlsb = strings::ends_with(file, ".xlsb");
    ExpectEveryRefusalReported(std::string(file) + " load", [&] {
      return xlsb ? CodeOf(xlsb::read_xlsb(test::span_of(bytes))) : CodeOf(read_ooxml(test::span_of(bytes)));
    });
    const Workbook wb = Loaded(bytes, xlsb);
    ExpectEveryRefusalReported(std::string(file) + " xlsx save", [&] { return CodeOf(write_ooxml(wb)); });
    ExpectEveryRefusalReported(std::string(file) + " xlsb save", [&] { return CodeOf(xlsb::write_xlsb(wb)); });
  }
}

// A failure is counted per thread and only for the call it happened in.
TEST(XmlOutOfMemory, AnEarlierFailureIsNotCharged) {
  note_failed_xml_allocation();
  EXPECT_EQ(CodeOf(write_ooxml(Workbook::create())), FormulonErrorCode::kOk);
}

}  // namespace
}  // namespace io
}  // namespace formulon
