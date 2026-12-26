#include "io/xlsb/frt_formula.h"

#include <utility>

#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

Error Truncated() {
  return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "future-record formula truncated",
                    "context=xlsb_frt_formula");
}

}  // namespace

std::optional<FrtFormulaExtent> frt_formula_extent(ByteSpan p) {
  if (p.size < 12U) {
    return std::nullopt;
  }
  const std::size_t cce = load_u32(p.data + 4);
  const std::size_t cb = load_u32(p.data + 8);
  if (p.size - 12U < cce || p.size - 12U - cce < cb) {
    return std::nullopt;
  }
  return FrtFormulaExtent{cce, cb};
}

bool skip_frt_formula_header(ByteSpan& p) {
  auto header = read_u32(p);
  if (!header || (header.value() != 0U && header.value() != kFrtHeaderFormulas)) {
    return false;
  }
  if (header.value() == kFrtHeaderFormulas) {
    auto count = read_u32(p);
    if (!count) {
      return false;
    }
    for (std::uint32_t i = 0; i < count.value(); ++i) {
      const auto extent = frt_formula_extent(p);
      if (!extent) {
        return false;
      }
      p.data += extent->size();
      p.size -= extent->size();
    }
  }
  return true;
}

Expected<std::string, Error> read_frt_formula(ByteSpan& cursor, std::uint32_t base_row, std::uint32_t base_col,
                                              const FeatureFormulaReadContext& ctx) {
  const auto extent = frt_formula_extent(cursor);
  if (!extent || load_u32(cursor.data) != kFrtItemFlags) {
    return Truncated();
  }
  const std::size_t cce = extent->cce;
  const std::size_t cb = extent->cb;
  // Re-frame as cce, rgce, cb, rgcb for the feature-formula decoder.
  std::vector<std::uint8_t> legacy;
  emit_u32(legacy, static_cast<std::uint32_t>(cce));
  legacy.insert(legacy.end(), cursor.data + 12, cursor.data + 12 + cce);
  emit_u32(legacy, static_cast<std::uint32_t>(cb));
  legacy.insert(legacy.end(), cursor.data + 12 + cce, cursor.data + 12 + cce + cb);
  cursor.data += 12U + cce + cb;
  cursor.size -= 12U + cce + cb;
  ByteSpan inner{legacy.data(), legacy.size()};
  return read_feature_formula(inner, base_row, base_col, ctx);
}

void emit_frt_formula(std::vector<std::uint8_t>& dst, const EncodedFeatureFormula& formula) {
  const std::vector<std::uint8_t>& b = formula.bytes;
  const std::size_t cce = b.size() >= 4U ? load_u32(b.data()) : 0U;
  const std::size_t cb = b.size() >= 8U + cce ? load_u32(b.data() + 4 + cce) : 0U;
  emit_u32(dst, kFrtItemFlags);
  emit_u32(dst, static_cast<std::uint32_t>(cce));
  emit_u32(dst, static_cast<std::uint32_t>(cb));
  dst.insert(dst.end(), b.begin() + 4, b.begin() + 4 + static_cast<std::ptrdiff_t>(cce));
  dst.insert(dst.end(), b.begin() + 8 + static_cast<std::ptrdiff_t>(cce), b.end());
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
