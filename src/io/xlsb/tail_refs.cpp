#include "io/xlsb/tail_refs.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "auto_filter.h"
#include "cf/cf_rule_traits.h"
#include "io/xlsb/cf_records.h"
#include "io/xlsb/cf_x14_records_internal.h"
#include "io/xlsb/dv_records.h"
#include "io/xlsb/feature_formula.h"
#include "io/xlsb/frt_formula.h"
#include "io/xlsb/frt_records.h"
#include "io/xlsb/ptg.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/rgce_walk.h"
#include "parser/reference.h"
#include "sheet.h"

namespace formulon::io::xlsb {

using detail::RgceCursor;

namespace {

// BrtBeginWebPubItem source type of a range item.
constexpr std::uint32_t kWebSourceRange = 4U;
// The record count of a BrtBeginDVals header follows its window fields; BrtBeginDVals14 has a FRTHeader ahead.
constexpr std::size_t kDValsCountOffset = 14U;
constexpr std::size_t kFrtHeaderBytes = 4U;

/// Where the Sqrfx of a record starts: after a future record's header holding one range list and no other content
/// than the type allows, or after the fixed fields of a legacy record. Nothing for any other record or shape.
std::optional<std::size_t> SqrefOffset(const FramedRecord& rec) {
  constexpr std::size_t kFutureOffset = 12U;
  constexpr std::uint32_t kBoth = kFrtHeaderSqrefs | kFrtHeaderFormulas;
  if (rec.type == kBrtDVal) {
    return 4U;
  }
  if (rec.type == kBrtBeginConditionalFormatting) {
    return 8U;
  }
  if (rec.payload.size < kFutureOffset || load_u32(rec.payload.data + 4) != 1U) {
    return std::nullopt;
  }
  const std::uint32_t header = load_u32(rec.payload.data);
  const bool supported = (rec.type == kBeginCondFmt14 && header == kFrtHeaderSqrefs) ||
                         (rec.type == kSparkline && header == kBoth) ||
                         (rec.type == kDVal14 && (header == kFrtHeaderSqrefs || header == kBoth));
  return supported ? std::optional<std::size_t>(kFutureOffset) : std::nullopt;
}

/// The ranges of a record `SqrefOffset` knows; `rest` is the offset of whatever follows the Sqrfx.
bool ParseRanges(const FramedRecord& rec, std::vector<MergeRange>& ranges, std::size_t& rest) {
  const std::optional<std::size_t> offset = SqrefOffset(rec);
  if (!offset || rec.payload.size < *offset) {
    return false;
  }
  ByteSpan cursor{rec.payload.data + *offset, rec.payload.size - *offset};
  if (!read_sqref(cursor, ranges)) {
    return false;
  }
  rest = rec.payload.size - cursor.size;
  return true;
}

/// A slot's records with a keep mask and per-record replacement payloads.
struct Edit {
  std::vector<FramedRecord> recs;
  std::vector<bool> keep;
  std::vector<std::optional<std::vector<std::uint8_t>>> payload;

  std::size_t Find(std::size_t from, std::uint16_t type) const {
    for (std::size_t i = from; i < recs.size(); ++i) {
      if (recs[i].type == type) {
        return i;
      }
    }
    return recs.size();
  }

  bool AnyKept(std::size_t from, std::size_t until, std::uint16_t type) const {
    for (std::size_t i = from; i < until; ++i) {
      if (keep[i] && recs[i].type == type) {
        return true;
      }
    }
    return false;
  }

  void Drop(std::size_t first, std::size_t last) {
    for (std::size_t i = first; i <= last && i < recs.size(); ++i) {
      keep[i] = false;
    }
  }

  /// Drops each kept `begin`..`end` span holding no kept `member`, with the
  /// future-record brackets around it.
  void DropEmpty(std::uint16_t begin, std::uint16_t end, std::uint16_t member) {
    for (std::size_t i = 0; i < recs.size(); ++i) {
      if (!keep[i] || recs[i].type != begin) {
        continue;
      }
      const std::size_t close = Find(i, end);
      if (close == recs.size() || AnyKept(i, close, member)) {
        continue;
      }
      const bool framed =
          i > 0U && recs[i - 1U].type == kFrtBegin && close + 1U < recs.size() && recs[close + 1U].type == kFrtEnd;
      Drop(framed ? i - 1U : i, framed ? close + 1U : close);
    }
  }

  void Write(std::vector<std::uint8_t>& buf) const {
    std::vector<std::uint8_t> out;
    for (std::size_t i = 0; i < recs.size(); ++i) {
      if (!keep[i]) {
        continue;
      }
      if (payload[i]) {
        emit_record(out, recs[i].type, *payload[i]);
      } else {
        append_record(out, buf, recs[i]);
      }
    }
    buf = std::move(out);
  }
};

Edit Open(const std::vector<std::uint8_t>& buf) {
  Edit edit;
  edit.recs = split_records(buf);
  edit.keep.assign(edit.recs.size(), true);
  edit.payload.resize(edit.recs.size());
  return edit;
}

/// The id and order class of the x14 rule opened by record `rule`, whose block ends at record `limit`.
X14CfRuleRef Rule14Ref(const Edit& edit, std::size_t rule, std::size_t limit) {
  X14CfRuleRef ref;
  detail::Rule14Kind kind = detail::ReadRule14Kind(edit.recs[rule].payload);
  ref.id = std::move(kind.id);
  const std::optional<cf::RuleType> type = kind.type;
  if (!type) {
    return ref;
  }
  bool formula = false;
  bool splits = cf::far_edge_edit_splits_type(*type);
  const std::size_t end = std::min(edit.Find(rule, detail::kEndCfRule14), limit);
  for (std::size_t k = rule + 1U; k < end; ++k) {
    if (edit.recs[k].type != kCfvo14) {
      continue;
    }
    formula = formula || (*type == cf::RuleType::IconSet && detail::IsFormulaCfvo14(edit.recs[k].payload));
    const std::optional<cf::CfvoType> cfvo = detail::Cfvo14Type(edit.recs[k].payload);
    splits = splits || (cfvo.has_value() && cf::far_edge_edit_splits_threshold(*cfvo));
  }
  ref.rule_class = x14_cf_rule_class(*type, formula);
  ref.far_edge_splits = splits;
  return ref;
}

std::vector<std::uint8_t> CurrentPayload(const Edit& edit, std::size_t i) {
  const ByteSpan p = edit.recs[i].payload;
  return edit.payload[i] ? *edit.payload[i] : std::vector<std::uint8_t>(p.data, p.data + p.size);
}

std::size_t CountKept(const Edit& edit, std::size_t from, std::size_t until, std::uint16_t type) {
  std::size_t n = 0;
  for (std::size_t i = from; i < until; ++i) {
    n += edit.keep[i] && edit.recs[i].type == type ? 1U : 0U;
  }
  return n;
}

std::size_t CountAll(const Edit& edit, std::size_t from, std::size_t until, std::uint16_t type) {
  std::size_t n = 0;
  for (std::size_t i = from; i < until; ++i) {
    n += edit.recs[i].type == type ? 1U : 0U;
  }
  return n;
}

/// The first record of the validation at `record`: its revision-uid wrapper, or itself when it has none.
std::size_t ValidationStart(const Edit& edit, std::size_t record) {
  const auto at = [&edit](std::size_t i) { return XlsbRecord{edit.recs[i].type, edit.recs[i].payload}; };
  return record >= 3U && is_acuid_wrapper(at(record - 3U), at(record - 2U), at(record - 1U)) ? record - 3U : record;
}

/// Settles the validation containers of kind `begin`..`end` after records were dropped: an emptied one goes, the
/// record count of another, at `count_offset` of its header, follows.
void SettleValidations(Edit& edit, std::uint16_t begin, std::uint16_t end, std::uint16_t item,
                       std::size_t count_offset) {
  edit.DropEmpty(begin, end, item);
  for (std::size_t i = edit.Find(0, begin); i < edit.recs.size(); i = edit.Find(i + 1U, begin)) {
    const std::size_t close = edit.Find(i, end);
    const std::size_t kept = CountKept(edit, i, close, item);
    if (!edit.keep[i] || kept == CountAll(edit, i, close, item) || edit.recs[i].payload.size < count_offset + 4U) {
      continue;
    }
    std::vector<std::uint8_t> out = CurrentPayload(edit, i);
    store_u32(out.data() + count_offset, static_cast<std::uint32_t>(kept));
    edit.payload[i] = std::move(out);
  }
}

void RemapSlotSqrefs(std::vector<std::uint8_t>& buf, SqrefRemap remap, CfSqrefRemap cf_remap,
                     CfBlockSqrefRemap cf_block_remap, SqrefRemap dv_remap) {
  Edit edit = Open(buf);
  bool changed = false;
  for (std::size_t i = 0; i < edit.recs.size(); ++i) {
    const FramedRecord& rec = edit.recs[i];
    std::vector<MergeRange> ranges;
    std::size_t rest = 0;
    if (!edit.keep[i] || !ParseRanges(rec, ranges, rest)) {
      continue;
    }
    const std::vector<MergeRange> before = ranges;
    std::size_t first = i;
    std::size_t last = i;
    if (rec.type == kBeginCondFmt14) {
      std::vector<X14CfRuleRef> rules;
      last = edit.Find(i, kEndCondFmt14);
      for (std::size_t k = i + 1U; k < last; ++k) {
        if (edit.recs[k].type == kBeginCfRule14) {
          rules.push_back(Rule14Ref(edit, k, last));
        }
      }
      cf_remap(ranges, rules);
    } else if (rec.type == kBrtBeginConditionalFormatting) {
      last = edit.Find(i, kBrtEndConditionalFormatting);
      if (const std::optional<cf::ConditionalFormat> kinds = read_cf_block_kinds(edit.recs, i, last)) {
        cf_block_remap(ranges, *kinds);
      } else {
        // A rule outside the supported set moves its block as it does an x14 one.
        cf_remap(ranges, {X14CfRuleRef{}});
      }
    } else if (rec.type == kBrtDVal || rec.type == kDVal14) {
      first = ValidationStart(edit, i);
      dv_remap(ranges);
    } else {
      remap(ranges);
    }
    if (ranges.empty()) {
      edit.Drop(first, last);
      changed = true;
      continue;
    }
    if (before == ranges) {
      continue;
    }
    std::vector<std::uint8_t> out(rec.payload.data, rec.payload.data + *SqrefOffset(rec));
    emit_sqref(out, ranges);
    out.insert(out.end(), rec.payload.data + rest, rec.payload.data + rec.payload.size);
    edit.payload[i] = std::move(out);
    changed = true;
  }
  if (!changed) {
    return;
  }
  // A group left without sparklines goes whole, with the uid block ahead of it.
  for (std::size_t i = 0; i < edit.recs.size(); ++i) {
    if (!edit.keep[i] || edit.recs[i].type != kBeginSparklines) {
      continue;
    }
    const std::size_t close = edit.Find(i, kEndSparklines);
    if (close == edit.recs.size() || edit.AnyKept(i, close, kSparkline)) {
      continue;
    }
    std::size_t group = i;
    while (group > 0U && edit.recs[group].type != kBeginSparklineGroup) {
      --group;
    }
    const std::size_t group_end = edit.Find(close, kEndSparklineGroup);
    if (edit.recs[group].type != kBeginSparklineGroup || group_end == edit.recs.size()) {
      continue;
    }
    std::size_t first = group;
    if (first > 0U && edit.recs[first - 1U].type == kAcEnd) {
      std::size_t ac = first - 1U;
      while (ac > 0U && edit.recs[ac].type != kAcBegin) {
        --ac;
      }
      first = edit.recs[ac].type == kAcBegin ? ac : first;
    }
    edit.Drop(first, group_end);
  }
  edit.DropEmpty(kBeginSparklineGroups, kEndSparklineGroups, kBeginSparklineGroup);
  edit.DropEmpty(kBeginCfs14, kEndCfs14, kBeginCondFmt14);
  SettleValidations(edit, kBrtBeginDVals, kBrtEndDVals, kBrtDVal, kDValsCountOffset);
  SettleValidations(edit, kBeginDVals14, kEndDVals14, kDVal14, kFrtHeaderBytes + kDValsCountOffset);
  edit.Write(buf);
}

/// Offset and length of each rgce of a legacy record, whose formulas are each cce, rgce, cb and rgcb: the two of a
/// BrtDVal, and those of a BrtBeginCFRule or BrtCFVO with a non-zero cbFmla. False when the record is cut short.
bool LegacyFormulaSpans(const FramedRecord& rec, std::vector<std::pair<std::size_t, std::size_t>>& spans) {
  constexpr std::size_t kRuleSizesOffset = 30U;
  constexpr std::size_t kCfvoSizeOffset = 20U;
  spans.clear();
  const ByteSpan p = rec.payload;
  ByteSpan cursor = p;
  std::size_t count = 2U;
  std::size_t strings = 4U;
  if (rec.type == kBrtDVal) {
    std::vector<MergeRange> ranges;
    if (!read_u32(cursor) || !read_sqref(cursor, ranges)) {
      return false;
    }
  } else {
    const bool rule = rec.type == kBrtBeginCFRule;
    const std::size_t sizes = rule ? kRuleSizesOffset : kCfvoSizeOffset;
    const std::size_t slots = rule ? 3U : 1U;
    if (p.size < sizes + 4U * slots) {
      return false;
    }
    count = 0;
    for (std::size_t i = 0; i < slots; ++i) {
      count += load_u32(p.data + sizes + 4U * i) != 0U ? 1U : 0U;
    }
    strings = rule ? 1U : 0U;
    cursor = ByteSpan{p.data + sizes + 4U * slots, p.size - sizes - 4U * slots};
  }
  for (std::size_t i = 0; i < strings; ++i) {
    if (!read_xlnullablewidestring(cursor)) {
      return false;
    }
  }
  for (std::size_t i = 0; i < count; ++i) {
    ByteSpan rgce;
    ByteSpan rgcb;
    if (!take_feature_formula(cursor, &rgce, &rgcb)) {
      return false;
    }
    if (rgce.size != 0U) {
      spans.emplace_back(static_cast<std::size_t>(rgce.data - p.data), rgce.size);
    }
  }
  return true;
}

/// Offset and length of each rgce in a future record: the header flags, the
/// range list when flagged, then u32 formula count and per formula u32
/// flags, cce, cb, rgce, rgcb. False for a header carrying anything else
/// before the formulas.
bool FormulaSpans(ByteSpan p, std::vector<std::pair<std::size_t, std::size_t>>& spans) {
  spans.clear();
  if (p.size < 4U) {
    return false;
  }
  const std::uint32_t flags = load_u32(p.data);
  if ((flags & kFrtHeaderFormulas) == 0U) {
    return true;
  }
  if ((flags & kFrtHeaderRefs) != 0U) {
    return false;
  }
  ByteSpan cursor{p.data + 4, p.size - 4U};
  if ((flags & kFrtHeaderSqrefs) != 0U) {
    auto count = read_u32(cursor);
    if (!count) {
      return false;
    }
    std::vector<MergeRange> ranges;
    for (std::uint32_t i = 0; i < count.value(); ++i) {
      if (!read_u32(cursor) || !read_sqref(cursor, ranges)) {
        return false;
      }
    }
  }
  auto count = read_u32(cursor);
  if (!count) {
    return false;
  }
  for (std::uint32_t i = 0; i < count.value(); ++i) {
    const auto extent = frt_formula_extent(cursor);
    if (!extent) {
      return false;
    }
    spans.emplace_back(static_cast<std::size_t>(cursor.data - p.data) + 12U, extent->cce);
    cursor = ByteSpan{cursor.data + extent->size(), cursor.size - extent->size()};
  }
  return true;
}

/// What a formula's references resolve through: the sheet names behind
/// `ixti`, and for a formula anchored to a range, its base cell before and
/// after the edit.
struct RefContext {
  const std::vector<XlsbExternSheetEntry>& sheets;
  const parser::RefTransform& transform;
  std::optional<PtgBaseCell> old_base;
  std::optional<PtgBaseCell> new_base;
};

/// Rewrites one PtgRef / PtgArea (plain, N or 3d) whose payload starts at
/// `at` through `ctx`. A reference the transform removes becomes the error
/// form of the same Ptg. False when a relative token has no base to resolve
/// against.
bool RemapRefToken(std::uint8_t* tag, const RefContext& ctx) {
  const std::uint8_t kind = *tag & 0x1FU;
  const bool three_d = kind == 0x1AU || kind == 0x1BU;
  const bool relative = kind == 0x0CU || kind == 0x0DU;
  const bool area = kind == 0x05U || kind == 0x0DU || kind == 0x1BU;
  std::uint8_t* at = tag + 1 + (three_d ? 2 : 0);
  std::string_view sheet;
  if (three_d) {
    const std::uint16_t ixti = load_u16(tag + 1);
    // A multi-sheet span keeps its coordinates under a row/column edit.
    if (ixti >= ctx.sheets.size() || ctx.sheets[ixti].unresolved || ctx.sheets[ixti].first.empty() ||
        ctx.sheets[ixti].first != ctx.sheets[ixti].last) {
      return true;
    }
    sheet = ctx.sheets[ixti].first;
  }
  if (relative && (!ctx.old_base || !ctx.new_base)) {
    return false;
  }
  const auto load = [&](std::uint32_t row, std::uint16_t col) {
    parser::Reference r;
    r.sheet = sheet;
    r.row = row;
    r.col = col & kPtgColumnMask;
    r.col_abs = (col & kPtgColumnRelativeBit) == 0U;
    r.row_abs = (col & kPtgRowRelativeBit) == 0U;
    if (relative) {
      r.row = r.row_abs ? r.row : (ctx.old_base->row + r.row) & kPtgRowMask;
      r.col = r.col_abs ? r.col : (ctx.old_base->col + r.col) & kPtgColumnMask;
    }
    return r;
  };
  const auto store = [&](std::uint8_t* row_at, std::uint8_t* col_at, const parser::Reference& r) {
    std::uint32_t row = r.row;
    std::uint32_t col = r.col;
    if (relative) {
      row = r.row_abs ? row : (row - ctx.new_base->row) & kPtgRowMask;
      col = r.col_abs ? col : (col - ctx.new_base->col) & kPtgColumnMask;
    }
    store_u32(row_at, row);
    store_u16(col_at, static_cast<std::uint16_t>(col | (r.col_abs ? 0U : kPtgColumnRelativeBit) |
                                                 (r.row_abs ? 0U : kPtgRowRelativeBit)));
  };
  const auto to_error = [&]() {
    const std::uint8_t error_kind = three_d ? kind + 2U : (area ? 0x0BU : 0x0AU);
    *tag = static_cast<std::uint8_t>((*tag & 0x60U) | error_kind);
    std::fill(at, at + (area ? 12 : 6), std::uint8_t{0});
  };
  if (!area) {
    const std::optional<parser::Reference> out = ctx.transform.apply(load(load_u32(at), load_u16(at + 4)));
    if (!out) {
      to_error();
    } else {
      store(at, at + 4, *out);
    }
    return true;
  }
  parser::Reference first = load(load_u32(at), load_u16(at + 8));
  parser::Reference last = load(load_u32(at + 4), load_u16(at + 10));
  const bool cols = a1::spans_all_rows(first.row, last.row) && first.row_abs && last.row_abs;
  const bool rows = !cols && a1::spans_all_cols(first.col, last.col) && first.col_abs && last.col_abs;
  first.is_full_col = last.is_full_col = cols;
  first.is_full_row = last.is_full_row = rows;
  const auto out = ctx.transform.apply_range(first, last);
  if (!out) {
    to_error();
    return true;
  }
  store(at, at + 8, out->first);
  store(at + 4, at + 10, out->second);
  return true;
}

/// Rewrites every reference in `rgce[0, cce)` in place. False when a token
/// cannot be stepped over or resolved; the caller then keeps the record.
bool RemapRgce(std::uint8_t* rgce, std::size_t cce, const RefContext& ctx) {
  for (RgceCursor cur{rgce, cce}; !cur.Done(); cur.Advance()) {
    if (!cur.Load()) {
      return false;
    }
    const std::uint8_t kind = cur.Kind();
    const bool ref = cur.Op() >= 0x20U && (kind == 0x04U || kind == 0x05U || kind == 0x0CU || kind == 0x0DU ||
                                           kind == 0x1AU || kind == 0x1BU);
    if (ref && !RemapRefToken(rgce + cur.i, ctx)) {
      return false;
    }
  }
  return true;
}

/// The base cell of `ranges` once `transform` has moved them, or nothing
/// when it removes them all.
std::optional<PtgBaseCell> MovedBase(const std::vector<MergeRange>& ranges, const parser::RefTransform& transform) {
  std::optional<PtgBaseCell> base;
  for (const MergeRange& r : ranges) {
    parser::Reference first;
    first.row = r.first_row;
    first.col = r.first_col;
    parser::Reference last;
    last.row = r.last_row;
    last.col = r.last_col;
    const auto out = transform.apply_range(first, last);
    if (!out) {
      continue;
    }
    base = PtgBaseCell{base ? std::min(base->row, out->first.row) : out->first.row,
                       base ? std::min(base->col, out->first.col) : out->first.col};
  }
  return base;
}

void RemapSlotFormulas(std::vector<std::uint8_t>& buf, const std::vector<XlsbExternSheetEntry>& sheets,
                       const parser::RefTransform& transform, bool anchor_moves) {
  Edit edit = Open(buf);
  bool changed = false;
  RefContext ctx{sheets, transform, std::nullopt, std::nullopt};
  for (std::size_t i = 0; i < edit.recs.size(); ++i) {
    const FramedRecord& rec = edit.recs[i];
    const bool block = rec.type == kBeginCondFmt14 || rec.type == kBrtBeginConditionalFormatting;
    const bool validation = rec.type == kBrtDVal || rec.type == kDVal14;
    if (block || validation || rec.type == kEndCondFmt14 || rec.type == kBrtEndConditionalFormatting) {
      // Formulas inside a block, or in a validation, are anchored to its range's top-left cell.
      std::vector<MergeRange> ranges;
      std::size_t rest = 0;
      const bool anchored = (block || validation) && ParseRanges(rec, ranges, rest);
      const MergeRange base = sqref_base(ranges);
      ctx.old_base = anchored ? std::optional<PtgBaseCell>(PtgBaseCell{base.first_row, base.first_col}) : std::nullopt;
      if (anchor_moves && anchored) {
        ranges = {MergeRange{base.first_row, base.first_col, base.first_row, base.first_col}};
      }
      ctx.new_base = anchored ? MovedBase(ranges, transform) : std::nullopt;
      if (!validation) {
        continue;
      }
    }
    const bool legacy = rec.type == kBrtDVal || rec.type == kBrtBeginCFRule || rec.type == kBrtCFVO;
    if (!legacy && rec.type != kDVal14 && rec.type != kSparkline && rec.type != kBeginCfRule14 && rec.type != kCfvo14) {
      continue;
    }
    std::vector<std::pair<std::size_t, std::size_t>> spans;
    if (!(legacy ? LegacyFormulaSpans(rec, spans) : FormulaSpans(rec.payload, spans)) || spans.empty()) {
      continue;
    }
    RefContext record_ctx = ctx;
    if (rec.type == kSparkline) {
      record_ctx.old_base = record_ctx.new_base = std::nullopt;
    }
    std::vector<std::uint8_t> out(rec.payload.data, rec.payload.data + rec.payload.size);
    bool ok = true;
    for (const auto& [offset, cce] : spans) {
      ok = ok && RemapRgce(out.data() + offset, cce, record_ctx);
    }
    if (!ok || std::equal(out.begin(), out.end(), rec.payload.data)) {
      continue;
    }
    edit.payload[i] = std::move(out);
    changed = true;
  }
  if (changed) {
    edit.Write(buf);
  }
}

void CloneSlotSparklines(std::vector<std::uint8_t>& buf, const std::vector<XlsbExternSheetEntry>& sheets,
                         const SparklineClone& clone) {
  const Edit edit = Open(buf);
  std::vector<std::uint8_t> out;
  bool changed = false;
  for (const FramedRecord& rec : edit.recs) {
    append_record(out, buf, rec);
    std::vector<MergeRange> host;
    std::size_t rest = 0;
    if (rec.type != kSparkline || !ParseRanges(rec, host, rest) || host.size() != 1U || !clone.hosted(host.front())) {
      continue;
    }
    for (std::uint32_t step = 1; step <= clone.count; ++step) {
      const std::optional<MergeRange> moved = clone.host_at(host.front(), step);
      if (!moved) {
        break;
      }
      std::vector<std::uint8_t> payload(rec.payload.data, rec.payload.data + *SqrefOffset(rec));
      emit_sqref(payload, {*moved});
      payload.insert(payload.end(), rec.payload.data + rest, rec.payload.data + rec.payload.size);
      std::vector<std::pair<std::size_t, std::size_t>> spans;
      const TranslateTransform transform(clone.row_axis, step);
      const RefContext ctx{sheets, transform, std::nullopt, std::nullopt};
      bool ok = FormulaSpans(ByteSpan{payload.data(), payload.size()}, spans);
      for (const auto& [offset, cce] : spans) {
        ok = ok && RemapRgce(payload.data() + offset, cce, ctx);
      }
      if (ok) {
        emit_record(out, kSparkline, payload);
        changed = true;
      }
    }
  }
  if (changed) {
    buf = std::move(out);
  }
}

enum class Outcome { kUnchanged, kChanged, kEmptied };

/// Maps the Sqrfx at `offset` of record `i` through `remap`.
Outcome RemapSqrfxAt(Edit& edit, std::size_t i, std::size_t offset, SqrefRemap remap) {
  const ByteSpan p = edit.recs[i].payload;
  if (p.size < offset) {
    return Outcome::kUnchanged;
  }
  ByteSpan cursor{p.data + offset, p.size - offset};
  std::vector<MergeRange> ranges;
  if (!read_sqref(cursor, ranges)) {
    return Outcome::kUnchanged;
  }
  const std::vector<MergeRange> before = ranges;
  remap(ranges);
  if (ranges.empty()) {
    return Outcome::kEmptied;
  }
  if (ranges == before) {
    return Outcome::kUnchanged;
  }
  std::vector<std::uint8_t> out(p.data, p.data + offset);
  emit_sqref(out, ranges);
  out.insert(out.end(), cursor.data, cursor.data + cursor.size);
  edit.payload[i] = std::move(out);
  return Outcome::kChanged;
}

/// Maps the RfX at `offset` of record `i`, or with `cell` the u32 row / col
/// pair there, through `remap`.
Outcome RemapRectAt(Edit& edit, std::size_t i, std::size_t offset, bool cell, SqrefRemap remap) {
  const ByteSpan p = edit.recs[i].payload;
  if (p.size < offset + (cell ? 8U : 16U)) {
    return Outcome::kUnchanged;
  }
  const std::uint8_t* at = p.data + offset;
  MergeRange rect;
  if (cell) {
    rect = MergeRange{load_u32(at), load_u32(at + 4), load_u32(at), load_u32(at + 4)};
  } else {
    ByteSpan cursor{at, 16U};
    rect = read_rfx(cursor).value();
  }
  if (!in_grid(rect)) {
    return Outcome::kUnchanged;
  }
  std::vector<MergeRange> ranges{rect};
  remap(ranges);
  if (ranges.empty()) {
    return Outcome::kEmptied;
  }
  if (ranges.front() == rect) {
    return Outcome::kUnchanged;
  }
  std::vector<std::uint8_t> out = CurrentPayload(edit, i);
  if (cell) {
    store_u32(out.data() + offset, ranges.front().first_row);
    store_u32(out.data() + offset + 4, ranges.front().first_col);
  } else {
    std::vector<std::uint8_t> rfx;
    emit_rfx(rfx, ranges.front());
    std::copy(rfx.begin(), rfx.end(), out.begin() + static_cast<std::ptrdiff_t>(offset));
  }
  edit.payload[i] = std::move(out);
  return Outcome::kChanged;
}

/// After input cells were dropped: a scenario left without one goes, the
/// others' counts follow, and the manager's current / shown indexes clamp to
/// the last scenario left.
void SettleScenarios(Edit& edit) {
  for (std::size_t man = edit.Find(0, kBrtBeginScenMan); man < edit.recs.size();
       man = edit.Find(man + 1U, kBrtBeginScenMan)) {
    const std::size_t man_end = edit.Find(man, kBrtEndScenMan);
    if (man_end == edit.recs.size()) {
      return;
    }
    std::uint16_t remaining = 0;
    bool removed = false;
    for (std::size_t sct = edit.Find(man, kBrtBeginSct); sct < man_end; sct = edit.Find(sct + 1U, kBrtBeginSct)) {
      const std::size_t sct_end = edit.Find(sct, kBrtEndSct);
      const std::size_t kept = CountKept(edit, sct, sct_end, kBrtSlc);
      if (sct_end < man_end && kept == 0U) {
        edit.Drop(sct, sct_end);
        removed = true;
        continue;
      }
      ++remaining;
      if (sct_end < man_end && kept != CountAll(edit, sct, sct_end, kBrtSlc) && edit.recs[sct].payload.size >= 2U) {
        std::vector<std::uint8_t> out = CurrentPayload(edit, sct);
        store_u16(out.data(), static_cast<std::uint16_t>(kept));
        edit.payload[sct] = std::move(out);
      }
    }
    if (!removed) {
      continue;
    }
    if (remaining == 0U) {
      edit.Drop(man, man_end);
      continue;
    }
    if (edit.recs[man].payload.size < 4U) {
      continue;
    }
    std::vector<std::uint8_t> out = CurrentPayload(edit, man);
    for (std::size_t field = 0; field < 4U; field += 2U) {
      // 0xFFFF is an absent current / shown index, which stays absent.
      const std::uint16_t index = load_u16(out.data() + field);
      if (index != 0xFFFFU && index >= remaining) {
        store_u16(out.data() + field, static_cast<std::uint16_t>(remaining - 1U));
      }
    }
    edit.payload[man] = std::move(out);
  }
}

/// Moves the AutoFilter block at `begin` by the model's own rule. A column id
/// and a sort condition each move independently of the others, so
/// `shift_auto_filter` runs once per piece on a filter holding only that
/// piece. Returns true when the block changed.
bool RemapAutoFilter(Edit& edit, std::size_t begin, const StructuralEdit& e) {
  const std::size_t end = edit.Find(begin, kBrtEndAFilter);
  if (end == edit.recs.size() || edit.recs[begin].payload.size < 16U) {
    return false;
  }
  ByteSpan cursor{edit.recs[begin].payload.data, 16U};
  AutoFilter whole;
  whole.range = read_rfx(cursor).value();
  const auto moved = [&e](AutoFilter filter) -> std::optional<AutoFilter> {
    if (!shift_auto_filter(filter, e, /*header_delete_removes=*/true)) {
      return std::nullopt;
    }
    return filter;
  };
  const std::optional<AutoFilter> range = moved(whole);
  if (!range) {
    edit.Drop(begin, end);
    return true;
  }
  bool changed = false;
  const auto store_rfx = [&edit, &changed](std::size_t i, std::size_t offset, const MergeRange& rect) {
    std::vector<std::uint8_t> out = CurrentPayload(edit, i);
    std::vector<std::uint8_t> rfx;
    emit_rfx(rfx, rect);
    std::copy(rfx.begin(), rfx.end(), out.begin() + static_cast<std::ptrdiff_t>(offset));
    edit.payload[i] = std::move(out);
    changed = true;
  };
  if (!(range->range == whole.range)) {
    store_rfx(begin, 0U, range->range);
  }
  std::optional<SortState> sort;
  std::size_t sort_begin = end;
  std::size_t conditions_left = 0;
  bool condition_dropped = false;
  for (std::size_t i = begin + 1U; i < end; ++i) {
    const FramedRecord& rec = edit.recs[i];
    if (rec.type == kBrtBeginFilterColumn && rec.payload.size >= 4U) {
      AutoFilter one = whole;
      one.columns.emplace_back().col_id = load_u32(rec.payload.data);
      const std::optional<AutoFilter> after = moved(one);
      if (after->columns.empty()) {
        edit.Drop(i, edit.Find(i, kBrtEndFilterColumn));
        changed = true;
      } else if (after->columns.front().col_id != one.columns.front().col_id) {
        std::vector<std::uint8_t> out = CurrentPayload(edit, i);
        store_u32(out.data(), after->columns.front().col_id);
        edit.payload[i] = std::move(out);
        changed = true;
      }
    } else if (rec.type == kBrtBeginSortState && rec.payload.size >= 18U) {
      ByteSpan at{rec.payload.data + 2, 16U};
      sort.emplace().ref = read_rfx(at).value();
      sort_begin = i;
      AutoFilter with_sort = whole;
      with_sort.sort = sort;
      const std::optional<AutoFilter> after = moved(with_sort);
      if (after->sort && !(after->sort->ref == sort->ref)) {
        store_rfx(i, 2U, after->sort->ref);
      }
    } else if (rec.type == kBrtBeginSortCond && sort && rec.payload.size >= 18U) {
      ByteSpan at{rec.payload.data + 2, 16U};
      AutoFilter with_cond = whole;
      with_cond.sort = sort;
      with_cond.sort->conditions.emplace_back().ref = read_rfx(at).value();
      const std::optional<AutoFilter> after = moved(with_cond);
      if (!after->sort || after->sort->conditions.empty()) {
        edit.Drop(i, edit.Find(i, kBrtEndSortCond));
        condition_dropped = changed = true;
      } else {
        ++conditions_left;
        if (!(after->sort->conditions.front().ref == with_cond.sort->conditions.front().ref)) {
          store_rfx(i, 2U, after->sort->conditions.front().ref);
        }
      }
    }
  }
  if (condition_dropped && conditions_left == 0U && sort_begin < end) {
    edit.Drop(sort_begin, edit.Find(sort_begin, kBrtEndSortState));
  }
  return changed;
}

/// Moves the manual breaks of the BrtBeginRwBrk / BrtBeginColBrk block at
/// `begin` as the model moves its own: a break in the deleted band goes, the
/// block's total and manual counts follow, and an emptied block goes.
bool RemapBreaks(Edit& edit, std::size_t begin, std::uint16_t end_type, const StructuralEdit& e) {
  const std::size_t end = edit.Find(begin, end_type);
  if (end == edit.recs.size() || edit.recs[begin].payload.size < 8U) {
    return false;
  }
  bool changed = false;
  std::uint32_t kept = 0;
  std::uint32_t manual = 0;
  for (std::size_t i = begin + 1U; i < end; ++i) {
    const FramedRecord& rec = edit.recs[i];
    if (rec.type != kBrtBrk || rec.payload.size < 16U) {
      continue;
    }
    const std::uint32_t id = load_u32(rec.payload.data);
    std::vector<MergeRange> at{MergeRange{id, id, id, id}};
    shift_sqref_ranges(at, e.index, e.count, e.is_delete, e.row_axis);
    if (at.empty()) {
      edit.Drop(i, i);
      changed = true;
      continue;
    }
    ++kept;
    manual += load_u32(rec.payload.data + 12) != 0U ? 1U : 0U;
    const std::uint32_t moved = e.row_axis ? at.front().first_row : at.front().first_col;
    if (moved != id) {
      std::vector<std::uint8_t> out = CurrentPayload(edit, i);
      store_u32(out.data(), moved);
      edit.payload[i] = std::move(out);
      changed = true;
    }
  }
  if (!changed) {
    return false;
  }
  if (kept == 0U) {
    edit.Drop(begin, end);
    return true;
  }
  std::vector<std::uint8_t> out = CurrentPayload(edit, begin);
  store_u32(out.data(), kept);
  store_u32(out.data() + 4, manual);
  edit.payload[begin] = std::move(out);
  return true;
}

void RemapSlotChildRefs(std::vector<std::uint8_t>& buf, const StructuralEdit& e) {
  const auto move = [&e](std::vector<MergeRange>& ranges) { shift_reference_ranges(ranges, e); };
  const auto cut = [&e](std::vector<MergeRange>& ranges) { cut_sqref_ranges(ranges, e); };
  Edit edit = Open(buf);
  bool changed = false;
  bool cells_dropped = false;
  const auto note = [&changed](Outcome outcome) {
    changed = changed || outcome != Outcome::kUnchanged;
    return outcome == Outcome::kEmptied;
  };
  for (std::size_t i = 0; i < edit.recs.size(); ++i) {
    if (!edit.keep[i]) {
      continue;
    }
    switch (edit.recs[i].type) {
      case kBeginAFilter: {
        changed = RemapAutoFilter(edit, i, e) || changed;
        i = std::min(edit.Find(i, kBrtEndAFilter), edit.recs.size() - 1U);
        break;
      }
      case kBrtBeginRwBrk:
      case kBrtBeginColBrk:
        // Page breaks follow the row and column geometry, which a band edit leaves alone.
        if ((edit.recs[i].type == kBrtBeginRwBrk) == e.row_axis && !e.band.has_value()) {
          changed =
              RemapBreaks(edit, i, edit.recs[i].type == kBrtBeginRwBrk ? kBrtEndRwBrk : kBrtEndColBrk, e) || changed;
        }
        break;
      case kBrtRangeProtection:
        if (note(RemapSqrfxAt(edit, i, 2U, move))) {
          edit.Drop(i, i);
        }
        break;
      case kBrtSlc:
        if (note(RemapRectAt(edit, i, 0U, true, move))) {
          edit.Drop(i, i);
          cells_dropped = true;
        }
        break;
      case kBrtBeginSortState:
        if (note(RemapRectAt(edit, i, 2U, false, move))) {
          edit.Drop(i, edit.Find(i, kBrtEndSortState));
        }
        break;
      case kBrtBeginSortCond:
        if (note(RemapRectAt(edit, i, 2U, false, move))) {
          edit.Drop(i, edit.Find(i, kBrtEndSortCond));
        }
        break;
      case kBrtCellWatch: {
        // A watch on a deleted cell keeps its address.
        const Outcome outcome = RemapRectAt(edit, i, 0U, true, move);
        changed = changed || outcome == Outcome::kChanged;
        break;
      }
      case kBrtCellIgnoreEC:
        // The first entry an edit empties takes every later entry with it.
        if (note(RemapSqrfxAt(edit, i, 4U, cut))) {
          for (std::size_t j = i; j < edit.recs.size() && edit.recs[j].type == kBrtCellIgnoreEC; ++j) {
            edit.Drop(j, j);
          }
        }
        break;
      case kBrtBeginWebPubItem:
        if (edit.recs[i].payload.size >= 4U && load_u32(edit.recs[i].payload.data) == kWebSourceRange &&
            note(RemapRectAt(edit, i, 9U, false, move))) {
          edit.Drop(i, edit.Find(i, kBrtEndWebPubItem));
        }
        break;
      default:
        break;
    }
  }
  if (!changed) {
    return;
  }
  if (cells_dropped) {
    SettleScenarios(edit);
  }
  edit.DropEmpty(kBrtBeginSortState, kBrtEndSortState, kBrtBeginSortCond);
  edit.DropEmpty(kBrtBeginCellIgnoreECs, kBrtEndCellIgnoreECs, kBrtCellIgnoreEC);
  edit.DropEmpty(kBrtBeginWebPubItems, kBrtEndWebPubItems, kBrtBeginWebPubItem);
  for (std::size_t i = edit.Find(0, kBrtBeginWebPubItems); i < edit.recs.size();
       i = edit.Find(i + 1U, kBrtBeginWebPubItems)) {
    const std::size_t close = edit.Find(i, kBrtEndWebPubItems);
    const auto kept = static_cast<std::uint32_t>(CountKept(edit, i, close, kBrtBeginWebPubItem));
    if (edit.keep[i] && edit.recs[i].payload.size >= 4U && load_u32(edit.recs[i].payload.data) != kept) {
      std::vector<std::uint8_t> out = CurrentPayload(edit, i);
      store_u32(out.data(), kept);
      edit.payload[i] = std::move(out);
    }
  }
  edit.Write(buf);
}

}  // namespace

void remap_tail_sqrefs(XlsbSheetTail& tail, SqrefRemap remap, CfSqrefRemap cf_remap, CfBlockSqrefRemap cf_block_remap,
                       SqrefRemap dv_remap) {
  for (std::vector<std::uint8_t>* slot :
       {&tail.before_merges, &tail.after_merges_before_hyperlinks, &tail.after_hyperlinks}) {
    RemapSlotSqrefs(*slot, remap, cf_remap, cf_block_remap, dv_remap);
  }
}

void remap_tail_child_refs(XlsbSheetTail& tail, const StructuralEdit& edit) {
  for (std::vector<std::uint8_t>* slot :
       {&tail.before_merges, &tail.after_merges_before_hyperlinks, &tail.after_hyperlinks}) {
    RemapSlotChildRefs(*slot, edit);
  }
}

void remap_tail_formulas(XlsbSheetTail& tail, const parser::RefTransform& transform, bool anchor_moves) {
  for (std::vector<std::uint8_t>* slot :
       {&tail.before_merges, &tail.after_merges_before_hyperlinks, &tail.after_hyperlinks}) {
    RemapSlotFormulas(*slot, tail.extern_sheets, transform, anchor_moves);
  }
}

void clone_tail_sparklines(XlsbSheetTail& tail, const SparklineClone& clone) {
  for (std::vector<std::uint8_t>* slot :
       {&tail.before_merges, &tail.after_merges_before_hyperlinks, &tail.after_hyperlinks}) {
    CloneSlotSparklines(*slot, tail.extern_sheets, clone);
  }
}

}  // namespace formulon::io::xlsb
