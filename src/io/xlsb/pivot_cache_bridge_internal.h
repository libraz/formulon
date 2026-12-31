// Record helpers shared by the translation units of the XLSB pivot cache bridge
// (pivot_cache_bridge.cpp, pivot_cache_field_bridge.cpp, pivot_cache_formula_bridge.cpp,
// pivot_cache_records_bridge.cpp). Internal to them.

#ifndef FORMULON_IO_XLSB_PIVOT_CACHE_BRIDGE_INTERNAL_H_
#define FORMULON_IO_XLSB_PIVOT_CACHE_BRIDGE_INTERNAL_H_

#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "excel_profile.h"
#include "io/pivot_cache_writer.h"
#include "io/xlsb/pivot_cache_definition_records.h"
#include "io/xlsb/pivot_cache_records.h"
#include "io/xlsb/pivot_calc_item_records.h"
#include "io/xlsb/ptg_reader.h"
#include "io/xlsb/ptg_writer.h"
#include "io/xlsb/record_writer.h"
#include "io/zip_reader.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_formula_host.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/strings.h"
#include "value.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace pivot_cache_bridge_detail {

namespace pcd = pivot_cache_definition;

inline constexpr const char* kContext = "context=xlsb_pivot_cache_bridge";
/// The cache is workbook-scoped; refusals name sheet index 0.
inline constexpr const char* kNotWritableKind = "pivot_cache";

inline Error Corrupt(const std::string& message) {
  return make_error(FormulonErrorCode::kIoXlsbRecordCorrupt, "xlsb pivot cache: " + message, kContext);
}

inline Error Unmeasured(const std::string& what) {
  return make_error(FormulonErrorCode::kIoXlsbUnknownRecord, "unmeasured xlsb pivot cache state: " + what, kContext);
}

inline Error NotWritable() {
  return not_writable(kNotWritableKind, 0);
}

inline bool FlagAt(const std::vector<bool>& flags, std::size_t i) {
  return i < flags.size() && flags[i];
}

/// Parses a decimal integer no greater than `max`; nullopt on any other text.
inline std::optional<std::uint32_t> ParseUnsigned(std::string_view text, std::uint32_t max) {
  if (text.empty() || text.size() > 10U) {
    return std::nullopt;
  }
  std::uint64_t value = 0;
  for (const char c : text) {
    if (!strings::is_ascii_digit(c)) {
      return std::nullopt;
    }
    value = value * 10U + static_cast<std::uint64_t>(c - '0');
  }
  if (value > max) {
    return std::nullopt;
  }
  return static_cast<std::uint32_t>(value);
}

inline std::string_view StoreText(pivot::PivotCache& cache, std::string text) {
  cache.mutable_text_storage().push_back(std::move(text));
  return cache.text_storage().back();
}

/// The error a BErr byte names, shared by error items and inline error record cells.
inline Expected<ErrorCode, Error> ErrorOfCode(std::uint8_t code, const char* what) {
  const ErrorCode error = error_from_ooxml_code(code);
  if (ooxml_code(error) != code) {
    return Unmeasured(what);
  }
  return error;
}

/// The BErr byte of `error`; false when its code does not fit one.
inline bool CodeOfError(ErrorCode error, std::uint8_t* out) {
  const std::int32_t code = ooxml_code(error);
  if (code < 0 || code > 0xFF) {
    return false;
  }
  *out = static_cast<std::uint8_t>(code);
  return true;
}

/// The calculated item `in` holds, resolved against `cache`, whose fields are all read.
Expected<pivot::PivotCalculatedItem, Error> ReadCalcItem(const pivot_calc::CalcItem& in, const pivot::PivotCache& cache,
                                                         const std::vector<XlsbName>& book_names);

/// The formula text of the calculated field `in`, resolved against `cache`, whose fields are all read.
Expected<std::string, Error> ReadFieldFormula(const pcd::Field& in, const pivot::PivotCache& cache,
                                              const std::vector<XlsbName>& book_names);

/// Sets `out`'s formula and names table from a calculated field's parsed formula; false when the records cannot hold
/// it.
bool WriteFieldFormula(std::optional<pivot::ParsedFormula>* parsed, const pivot::PivotCache& cache, ExcelHost host,
                       const NameTable& book_names, pcd::Field* out);

/// Encodes a calculated item into `out`; false when the records cannot hold it.
bool WriteCalcItem(const pivot::PivotCalculatedItem& in, std::optional<pivot::ParsedFormula>* parsed,
                   const pivot::PivotCache& cache, ExcelHost host, const NameTable& book_names,
                   pivot_calc::CalcItem* out);

/// The cache field `in` holds, without a calculated field's formula.
Expected<pivot::PivotCacheField, Error> ReadField(const pcd::Field& in, pivot::PivotCache& cache, bool date1904);

/// Encodes a cache field into `out`; an error when the records cannot hold it.
Expected<void, Error> WriteField(const pivot::PivotCacheField& in, const PivotCacheFieldWritePlan* plan,
                                 std::optional<pivot::ParsedFormula>* parsed, const pivot::PivotCache& cache,
                                 bool date1904, ExcelHost host, const NameTable& book_names, pcd::Field* out);

/// Fills `cache`'s records from the decoded stream; its fields are all read.
Expected<void, Error> ReadRecords(const cache_records::PivotCacheRecordsDoc& doc, pivot::PivotCache& cache,
                                  bool date1904);

/// The records part of `cache`, whose encoded definition part is `definition`.
Expected<std::vector<std::uint8_t>, Error> WriteRecords(const pivot::PivotCache& cache, ByteSpan definition,
                                                        bool date1904, const PivotCacheWritePlan* plan);

}  // namespace pivot_cache_bridge_detail
}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_PIVOT_CACHE_BRIDGE_INTERNAL_H_
