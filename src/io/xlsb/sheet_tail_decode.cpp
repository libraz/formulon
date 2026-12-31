// MS-XLSB worksheet tail features the model owns and the writer re-emits from `Sheet`: sheet and range
// protection, scenarios, the data consolidation, custom properties, cell watches, ignored errors, web-publish items,
// the AutoFilter, the sheet's sort state, the phonetic settings, the conditional-formatting and data-validation blocks
// and the sheet's closing revision uid.

#include <cstddef>
#include <cstdint>
#include <iterator>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/auto_filter_xml.h"
#include "io/sheet_phonetic.h"
#include "io/xlsb/auto_filter_records.h"
#include "io/xlsb/cell_watch_records.h"
#include "io/xlsb/cf_records.h"
#include "io/xlsb/custom_property_records.h"
#include "io/xlsb/data_consolidate_records.h"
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
#include "io/xlsb/web_publish_records.h"
#include "sheet.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/status_macros.h"
#include "utils/structured_log.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace detail {
namespace {

/// Keeps the feature block `framed` .. `end` as read.
void RetainFeature(SheetDecodeState& state, XlsbRecordType type, const std::uint8_t* framed, const std::uint8_t* end) {
  StructuredLog("xlsb.feature.retained_raw").field("record_type", static_cast<std::int64_t>(type)).warn();
  RetainTailRecord(state, type, framed, static_cast<std::size_t>(end - framed));
}

/// A record block that becomes one retained worksheet child when it decodes whole.
struct ChildBlock {
  std::uint16_t begin;
  std::uint16_t end;
  std::optional<std::string> (*decode)(const std::vector<XlsbRecord>&);
  std::optional<std::string> SheetDecodeState::*element;
};

constexpr ChildBlock kChildBlocks[] = {
    {kBrtBeginScenMan, kBrtEndScenMan, decode_scenarios, &SheetDecodeState::scenarios},
    {kBrtBeginDCon, kBrtEndDCon, decode_data_consolidate, &SheetDecodeState::data_consolidate},
    {kBrtBeginWebPubItems, kBrtEndWebPubItems, decode_web_publish_items, &SheetDecodeState::web_publish_items},
};

/// Moves `cursor` past the next `end_type` record.
Expected<void, Error> SkipThrough(ByteSpan& cursor, std::uint16_t end_type) {
  for (;;) {
    ASSIGN_OR_RETURN(auto next, read_record(cursor));
    if (next.type == end_type) {
      return Expected<void, Error>::Ok();
    }
  }
}

/// Decodes the AutoFilter block whose BrtBeginAFilter is `begin`; `framed` starts the block with its revision-uid
/// wrapper. A block the model would not write back whole is kept as read, through its BrtEndAFilter.
Expected<void, Error> DecodeAutoFilter(ByteSpan& cursor, const std::uint8_t* framed, const XlsbRecord& begin,
                                       std::string uid, SheetDecodeState& state, Sheet& sheet) {
  ByteSpan after = cursor;
  auto filter = read_auto_filter_block(after, begin.payload);
  std::vector<std::uint8_t> rewritten;
  if (filter && emit_auto_filter_block(rewritten, filter.value()) == 0U) {
    sheet.set_auto_filter(std::move(filter.value()));
    state.auto_filter_uid = std::move(uid);
    cursor = after;
    return Expected<void, Error>::Ok();
  }
  RETURN_IF_ERROR(SkipThrough(cursor, kBrtEndAFilter));
  RetainFeature(state, static_cast<XlsbRecordType>(begin.type), framed, cursor.data);
  return Expected<void, Error>::Ok();
}

}  // namespace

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
  for (const ChildBlock& block : kChildBlocks) {
    if (rec.type != block.begin) {
      continue;
    }
    std::vector<XlsbRecord> records{rec};
    for (;;) {
      ASSIGN_OR_RETURN(auto next, read_record(cursor));
      if (next.type == block.end) {
        break;
      }
      records.push_back(next);
    }
    if (std::optional<std::string> xml = block.decode(records)) {
      state.*block.element = std::move(xml);
    } else {
      RetainFeature(state, type, framed, cursor.data);
    }
    return true;
  }
  if (rec.type == kBrtBigName) {
    if (std::optional<std::string> property = decode_custom_property(rec.payload)) {
      state.custom_properties.push_back(std::move(*property));
    } else {
      RetainFeature(state, type, framed, cursor.data);
    }
    return true;
  }
  if (rec.type == kBrtBeginCellWatches || rec.type == kBrtBeginCellIgnoreECs) {
    // A block whose every record decodes becomes the `<cellWatches>` or `<ignoredErrors>` child; any other is kept as
    // read.
    const bool watches = rec.type == kBrtBeginCellWatches;
    const std::uint16_t end_type = watches ? kBrtEndCellWatches : kBrtEndCellIgnoreECs;
    const std::uint16_t item_type = watches ? kBrtCellWatch : kBrtCellIgnoreEC;
    std::vector<std::string> texts;
    bool decoded = true;
    for (;;) {
      ASSIGN_OR_RETURN(auto next, read_record(cursor));
      if (next.type == end_type) {
        break;
      }
      std::optional<std::string> text;
      if (next.type == item_type) {
        text = watches ? decode_cell_watch(next.payload) : decode_ignored_error(next.payload);
      }
      if (text) {
        texts.push_back(std::move(*text));
      } else {
        decoded = false;
      }
    }
    std::vector<std::string>& dst = watches ? state.cell_watches : state.ignored_errors;
    if (decoded) {
      dst.insert(dst.end(), texts.begin(), texts.end());
    } else {
      RetainFeature(state, type, framed, cursor.data);
    }
    return true;
  }
  if (rec.type == kBeginAFilter) {
    RETURN_IF_ERROR(DecodeAutoFilter(cursor, framed, rec, std::string(), state, sheet));
    return true;
  }
  if (rec.type == kBrtBeginSortState) {
    ByteSpan after = cursor;
    if (auto sort = read_sort_state_block(after, rec.payload)) {
      state.sort_state = serialize_sort_state(sort.value());
      cursor = after;
      return true;
    }
    RETURN_IF_ERROR(SkipThrough(cursor, kBrtEndSortState));
    RetainFeature(state, type, framed, cursor.data);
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
    // The sheet's own wrapper is the one BrtEndSheet follows; the AutoFilter's comes right before it.
    ByteSpan after = cursor;
    auto uid = read_record(after);
    auto end = read_record(after);
    ByteSpan peek = after;
    auto next = read_record(peek);
    if (uid && uid.value().type == kUid && uid.value().payload.size == kGuidBytes && end &&
        end.value().type == kAcEnd && next) {
      if (next.value().type == static_cast<std::uint16_t>(XlsbRecordType::BrtEndSheet)) {
        set_sheet_uid(sheet, uid.value().payload.data);
        cursor = after;
        return true;
      }
      if (next.value().type == kBeginAFilter) {
        cursor = peek;
        RETURN_IF_ERROR(
            DecodeAutoFilter(cursor, framed, next.value(), FormatGuid(uid.value().payload.data), state, sheet));
        return true;
      }
    }
  }
  const bool is_cf = rec.type == kBrtBeginConditionalFormatting;
  if (!is_cf && rec.type != kBrtBeginDVals) {
    return false;
  }
  RETURN_IF_ERROR(SkipThrough(cursor, is_cf ? kBrtEndConditionalFormatting : kBrtEndDVals));
  const ByteSpan block{framed, static_cast<std::size_t>(cursor.data - framed)};
  // Both block kinds sit after the merged cells; later records follow them.
  state.merges_seen = true;
  bool decoded = false;
  if (is_cf) {
    if (auto format = decode_cf_block(block, ctx)) {
      sheet.mutable_conditional_formats().push_back(std::move(*format));
      decoded = true;
    }
  } else if (std::string attrs; auto dvs = decode_dv_block(block, ctx, &attrs)) {
    if (sheet.validations_extra_attrs().empty()) {
      sheet.set_validations_extra_attrs(std::move(attrs));
    }
    std::vector<DataValidation>& dst = sheet.mutable_validations();
    dst.insert(dst.end(), std::make_move_iterator(dvs->validations.begin()),
               std::make_move_iterator(dvs->validations.end()));
    // A container holding records outside the model is also kept, as the slots the save rewrites.
    state.skipped_features += dvs->undecoded;
    decoded = dvs->undecoded == 0U;
  }
  if (!decoded) {
    RetainFeature(state, type, framed, cursor.data);
  }
  return true;
}

}  // namespace detail
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
