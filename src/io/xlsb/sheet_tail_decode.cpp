// MS-XLSB worksheet tail features the model owns and the writer re-emits from `Sheet`: sheet and range
// protection, scenarios, cell watches, ignored errors, the AutoFilter, the phonetic settings, the
// conditional-formatting and data-validation blocks and the sheet's closing revision uid.

#include <cstddef>
#include <cstdint>
#include <iterator>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/sheet_phonetic.h"
#include "io/xlsb/auto_filter_records.h"
#include "io/xlsb/cell_watch_records.h"
#include "io/xlsb/cf_records.h"
#include "io/xlsb/dv_records.h"
#include "io/xlsb/feature_formula.h"
#include "io/xlsb/frt_records.h"
#include "io/xlsb/guid_text.h"
#include "io/xlsb/ignored_error_records.h"
#include "io/xlsb/protection_records.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/scenario_records.h"
#include "io/xlsb/sheet_properties_records.h"
#include "io/xlsb/sheet_reader.h"
#include "io/xlsb/sheet_reader_internal.h"
#include "sheet.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/status_macros.h"
#include "utils/structured_log.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace detail {

Expected<bool, Error> DecodeTailFeature(ByteSpan& cursor, const std::uint8_t* framed, const XlsbRecord& rec,
                                        SheetDecodeState& state, Sheet& sheet, const FeatureFormulaReadContext& ctx) {
  const auto type = static_cast<XlsbRecordType>(rec.type);
  if (rec.type == kBrtSheetProtection || rec.type == kBrtSheetProtectionIso) {
    SheetProtection& protection = sheet.mutable_protection();
    const bool ok = rec.type == kBrtSheetProtection ? decode_sheet_protection(rec.payload, protection)
                                                    : decode_sheet_protection_iso(rec.payload, protection);
    if (!ok) {
      StructuredLog("xlsb.protection.retained_raw").field("record_type", static_cast<std::int64_t>(rec.type)).warn();
      RetainTailRecord(state, type, framed, static_cast<std::size_t>(cursor.data - framed));
    }
    return true;
  }
  if (rec.type == kBrtRangeProtection || rec.type == kBrtRangeProtectionIso) {
    // An Iso record is decoded together with the BrtRangeProtection after it.
    ByteSpan iso{};
    ByteSpan payload = rec.payload;
    bool paired = rec.type == kBrtRangeProtection;
    if (!paired) {
      ByteSpan peek = cursor;
      auto next = read_record(peek);
      if (next && next.value().type == kBrtRangeProtection) {
        iso = rec.payload;
        payload = next.value().payload;
        cursor = peek;
        paired = true;
      }
    }
    ProtectedRange range;
    const RangeProtectionRead read =
        paired ? decode_range_protection(payload, iso, range) : RangeProtectionRead::kUndecodable;
    if (read == RangeProtectionRead::kDecoded) {
      state.protected_ranges.push_back(std::move(range));
    } else if (read == RangeProtectionRead::kSecurityDescriptor) {
      // The binary descriptor has no model field; the records go back out as read.
      RetainTailRecord(state, type, framed, static_cast<std::size_t>(cursor.data - framed));
    } else {
      ++state.skipped_features;
      StructuredLog("xlsb.reader.skipped")
          .field("kind", std::string_view("protected_range"))
          .field("sheet", static_cast<std::int64_t>(ctx.sheet_index))
          .warn();
    }
    return true;
  }
  if (rec.type == kBrtBeginScenMan) {
    // A block that decodes whole becomes the `<scenarios>` child; any other is kept as read.
    std::vector<XlsbRecord> records{rec};
    for (;;) {
      ASSIGN_OR_RETURN(auto next, read_record(cursor));
      if (next.type == kBrtEndScenMan) {
        break;
      }
      records.push_back(next);
    }
    std::optional<std::string> xml = decode_scenarios(records);
    if (xml) {
      state.scenarios = std::move(*xml);
    } else {
      StructuredLog("xlsb.feature.retained_raw").field("record_type", static_cast<std::int64_t>(rec.type)).warn();
      RetainTailRecord(state, type, framed, static_cast<std::size_t>(cursor.data - framed));
    }
    return true;
  }
  if (rec.type == kBrtBeginCellWatches) {
    // A block whose every record decodes becomes the `<cellWatches>` child; any other is kept as read.
    std::vector<std::string> refs;
    bool decoded = true;
    for (;;) {
      ASSIGN_OR_RETURN(auto next, read_record(cursor));
      if (next.type == kBrtEndCellWatches) {
        break;
      }
      std::optional<std::string> ref;
      if (next.type == kBrtCellWatch) {
        ref = decode_cell_watch(next.payload);
      }
      if (ref) {
        refs.push_back(std::move(*ref));
      } else {
        decoded = false;
      }
    }
    if (decoded) {
      state.cell_watches.insert(state.cell_watches.end(), refs.begin(), refs.end());
    } else {
      StructuredLog("xlsb.feature.retained_raw").field("record_type", static_cast<std::int64_t>(rec.type)).warn();
      RetainTailRecord(state, type, framed, static_cast<std::size_t>(cursor.data - framed));
    }
    return true;
  }
  if (rec.type == kBrtBeginCellIgnoreECs) {
    // A block whose every record decodes becomes the `<ignoredErrors>` child; any other is kept as read.
    std::vector<std::string> elements;
    bool decoded = true;
    for (;;) {
      ASSIGN_OR_RETURN(auto next, read_record(cursor));
      if (next.type == kBrtEndCellIgnoreECs) {
        break;
      }
      std::optional<std::string> element;
      if (next.type == kBrtCellIgnoreEC) {
        element = decode_ignored_error(next.payload);
      }
      if (element) {
        elements.push_back(std::move(*element));
      } else {
        decoded = false;
      }
    }
    if (decoded) {
      state.ignored_errors.insert(state.ignored_errors.end(), elements.begin(), elements.end());
    } else {
      StructuredLog("xlsb.feature.retained_raw").field("record_type", static_cast<std::int64_t>(rec.type)).warn();
      RetainTailRecord(state, type, framed, static_cast<std::size_t>(cursor.data - framed));
    }
    return true;
  }
  if (rec.type == kBeginAFilter) {
    ByteSpan after = cursor;
    auto filter = read_auto_filter_block(after, rec.payload);
    std::vector<std::uint8_t> rewritten;
    if (filter && emit_auto_filter_block(rewritten, filter.value()) == 0U) {
      sheet.set_auto_filter(std::move(filter.value()));
      cursor = after;
      return true;
    }
    // A block the model would not write back whole is kept, through its BrtEndAFilter.
    for (;;) {
      ASSIGN_OR_RETURN(auto next, read_record(cursor));
      if (next.type == kBrtEndAFilter) {
        break;
      }
    }
    StructuredLog("xlsb.feature.retained_raw").field("record_type", static_cast<std::int64_t>(rec.type)).warn();
    RetainTailRecord(state, type, framed, static_cast<std::size_t>(cursor.data - framed));
    return true;
  }
  if (rec.type == kBrtPhoneticInfo) {
    PhoneticProperties props;
    if (decode_phonetic_info(rec.payload, props)) {
      set_sheet_phonetic_properties(sheet, props);
    } else {
      RetainTailRecord(state, type, framed, static_cast<std::size_t>(cursor.data - framed));
    }
    state.merges_seen = true;
    return true;
  }
  if (rec.type == kAcBegin && is_acuid_begin(rec.payload)) {
    // The sheet's own wrapper is the one BrtEndSheet follows.
    ByteSpan after = cursor;
    auto uid = read_record(after);
    auto end = read_record(after);
    ByteSpan peek = after;
    auto next = read_record(peek);
    if (uid && uid.value().type == kUid && uid.value().payload.size == kGuidBytes && end &&
        end.value().type == kAcEnd && next &&
        next.value().type == static_cast<std::uint16_t>(XlsbRecordType::BrtEndSheet)) {
      set_sheet_uid(sheet, uid.value().payload.data);
      cursor = after;
      return true;
    }
  }
  const bool is_cf = rec.type == kBrtBeginConditionalFormatting;
  if (!is_cf && rec.type != kBrtBeginDVals) {
    return false;
  }
  const std::uint16_t end_type = is_cf ? kBrtEndConditionalFormatting : kBrtEndDVals;
  for (;;) {
    ASSIGN_OR_RETURN(auto next, read_record(cursor));
    if (next.type == end_type) {
      break;
    }
  }
  const ByteSpan block{framed, static_cast<std::size_t>(cursor.data - framed)};
  // Both block kinds sit after the merged cells; later records follow them.
  state.merges_seen = true;
  bool decoded = false;
  if (is_cf) {
    if (auto format = decode_cf_block(block, ctx)) {
      sheet.mutable_conditional_formats().push_back(std::move(*format));
      decoded = true;
    }
  } else if (std::string attrs; auto validations = decode_dv_block(block, ctx, &attrs)) {
    if (sheet.validations_extra_attrs().empty()) {
      sheet.set_validations_extra_attrs(std::move(attrs));
    }
    std::vector<DataValidation>& dst = sheet.mutable_validations();
    dst.insert(dst.end(), std::make_move_iterator(validations->begin()), std::make_move_iterator(validations->end()));
    decoded = true;
  }
  if (!decoded) {
    StructuredLog("xlsb.feature.retained_raw").field("record_type", static_cast<std::int64_t>(rec.type)).warn();
    RetainTailRecord(state, type, block.data, block.size);
  }
  return true;
}

}  // namespace detail
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
