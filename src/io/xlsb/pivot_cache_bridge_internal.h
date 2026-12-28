// Record helpers shared by the translation units of the XLSB pivot cache bridge
// (pivot_cache_bridge.cpp, pivot_cache_formula_bridge.cpp). Internal to them.

#ifndef FORMULON_IO_XLSB_PIVOT_CACHE_BRIDGE_INTERNAL_H_
#define FORMULON_IO_XLSB_PIVOT_CACHE_BRIDGE_INTERNAL_H_

#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "excel_profile.h"
#include "io/xlsb/pivot_cache_definition_records.h"
#include "io/xlsb/pivot_calc_item_records.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_formula_host.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/strings.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace pivot_cache_bridge_detail {

namespace pcd = pivot_cache_definition;

inline constexpr const char* kContext = "context=xlsb_pivot_cache_bridge";

inline Error Corrupt(const std::string& message) {
  return make_error(FormulonErrorCode::kIoXlsbRecordCorrupt, "xlsb pivot cache: " + message, kContext);
}

inline Error Unmeasured(const std::string& what) {
  return make_error(FormulonErrorCode::kIoXlsbUnknownRecord, "unmeasured xlsb pivot cache state: " + what, kContext);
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

/// The calculated item `in` holds, resolved against `cache`, whose fields are all read.
Expected<pivot::PivotCalculatedItem, Error> ReadCalcItem(const pivot_calc::CalcItem& in,
                                                         const pivot::PivotCache& cache);

/// The formula text of the calculated field `in`, resolved against `cache`, whose fields are all read.
Expected<std::string, Error> ReadFieldFormula(const pcd::Field& in, const pivot::PivotCache& cache);

/// Sets `out`'s formula and names table from a calculated field's formula; false when the records cannot hold it.
bool WriteFieldFormula(const std::string& text, std::optional<pivot::ParsedFormula>* parsed,
                       const pivot::PivotCache& cache, ExcelHost host, pcd::Field* out);

/// Encodes a calculated item into `out`; false when the records cannot hold it.
bool WriteCalcItem(const pivot::PivotCalculatedItem& in, std::optional<pivot::ParsedFormula>* parsed,
                   const pivot::PivotCache& cache, ExcelHost host, pivot_calc::CalcItem* out);

}  // namespace pivot_cache_bridge_detail
}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_PIVOT_CACHE_BRIDGE_INTERNAL_H_
