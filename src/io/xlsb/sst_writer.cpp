//
// Implementation of the XLSB shared-string-table emitter.

#include "io/xlsb/sst_writer.h"

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <vector>

#include "io/ooxml/shared_strings_writer.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/rich_str.h"
#include "io/xlsb/run_fonts.h"
#include "phonetic.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/heap_budget.h"
#include "utils/status_macros.h"

namespace formulon {
namespace io {
namespace xlsb {

Expected<std::vector<std::uint8_t>, Error> emit_sst(const SharedStrings& sst, const RunFonts& fonts) {
  std::vector<std::uint8_t> body;
  // Reserve a generous lower-bound: 16 bytes for the framing
  // (begin + end records) plus 8 for the begin payload, plus a
  // per-item average of ~8 bytes of framing on top of the string
  // body. Resizing is amortised; this just prevents pathological
  // small reallocations on workbooks with many strings.
  const std::size_t framing = 32U + sst.entries().size() * 16U;
  RETURN_IF_ERROR(check_heap({framing}));
  body.reserve(framing);

  // BrtBeginSst payload: (u32 cstTotal, u32 cstUnique), cell references then distinct strings.
  {
    std::vector<std::uint8_t> p;
    emit_u32(p, sst.total_count());
    emit_u32(p, static_cast<std::uint32_t>(sst.entries().size()));
    emit_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtBeginSst), p);
  }

  // One BrtSSTItem per entry: (u8 flags, XLWideString[, runs][, phonetic tail]).
  std::vector<std::uint8_t> p;
  for (const SharedStringEntry& entry : sst.entries()) {
    RETURN_IF_ERROR(check_room_to_append(body));
    std::optional<std::vector<StrRun>> runs = fonts.entries_of(entry.format);
    if (!runs) {
      return not_writable("cell_rich_text", 0U);
    }
    if (!entry.format.empty() && !entry.format.front().font) {
      runs->erase(runs->begin());
    }
    p.clear();
    emit_rich_str(p, entry.text, *runs, entry.phonetic, entry.phonetic_props, entry.phonetic_present);
    emit_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtSSTItem), p);
  }

  emit_empty_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtEndSst));
  return body;
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
