// @size-budget: 15 KB

#include <algorithm>
#include <array>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <functional>
#include <initializer_list>
#include <limits>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#include "cf/cf_rule_traits.h"
#include "cf/cf_x14_id.h"
#include "io/cf_writer.h"
#include "io/writer_common.h"
#include "io/xlsb/cf_records.h"
#include "io/xlsb/cf_x14_link.h"
#include "io/xlsb/cf_x14_records_internal.h"
#include "io/xlsb/dxf_props.h"
#include "io/xlsb/feature_formula.h"
#include "io/xlsb/frt_formula.h"
#include "io/xlsb/frt_records.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/tail_refs.h"
#include "io/xlsb/workbook_bin_writer.h"
#include "io/xml_utils.h"
#include "parser/parser.h"
#include "utils/status_macros.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {

using detail::DecodeColor14;
using detail::DecodeColorScaleRule14;
using detail::DecodeDataBarRule14;
using detail::DecodeIconRule14;
using detail::EmitColorScaleRule14;
using detail::EmitDataBar14;
using detail::EmitDataBarRule14;
using detail::EmitIconRule14;
using detail::kBar14Border;
using detail::kBar14Gradient;
using detail::kBar14NegativeBorder;
using detail::kBar14NegativeFill;
using detail::kBeginDataBar14;
using detail::kCfvo14Types;
using detail::kColor14;
using detail::kDataBar14Bytes;
using detail::kEndCfRule14;
using detail::kEndDataBar14;
using detail::kRule14GuidOffset;

namespace {

constexpr std::size_t kDataBarRule14Bytes = 70;
// A standalone formula rule (one naming another sheet): BrtBeginCFRule14 is
// an FRTHeader (0, or 0x04 with a formula list: u32 count, one FRTFormula
// per non-zero cbFmla), then iType, iTemplate, dxfId, iPri, iParam, two
// zero u32, the BrtBeginCFRule flag word, cbFmla1..3 (cce), strParam (an
// empty string unless a text rule), the rule GUID and fGuid = 1. dxfId
// indexes the styles part's BrtDXF list (-1 for none); BrtEndCFRule14 may
// be preceded by a copy of that dxf: BrtBeginDXFs (FRTBlank, count 1), one
// BrtDXF prefixed by an FRTBlank, BrtEndDXFs.
constexpr std::size_t kRule14TailBytes = kGuidBytes + 4U;

}  // namespace

namespace {

/// A linked data-bar payload head: iPri 0xFFFFFFFF and iTemplate 0, as opposed to a standalone rule's iPri > 0.
bool IsLinkedDataBarHead(ByteSpan p) {
  return p.size == kDataBarRule14Bytes && p.data[4] == 4U && static_cast<std::int32_t>(load_u32(p.data + 16)) <= 0 &&
         load_u32(p.data + 8) == 0U;
}

}  // namespace

void apply_x14_data_bar_overlays(ByteSpan records, std::vector<cf::ConditionalFormat>& formats) {
  // State of the x14 rule being read; `measured` drops to false at the
  // first record outside the supported data-bar shape.
  struct Rule14 {
    bool measured = false;
    bool has_bar = false;
    bool show_value = true;
    std::string id;
    std::uint16_t flags = 0;
    cf::DataBarSpec bar;
    std::vector<cf::Color> colors;
    std::vector<cf::CfvoType> bounds;
  } rule14;
  ByteSpan cursor = records;
  while (cursor.size != 0U) {
    auto rec_or = read_record(cursor);
    if (!rec_or) {
      return;
    }
    const XlsbRecord& rec = rec_or.value();
    const std::uint8_t* d = rec.payload.data;
    if (rec.type == kBeginCfRule14) {
      rule14 = Rule14{};
      rule14.measured = IsLinkedDataBarHead(rec.payload);
      if (rule14.measured) {
        rule14.id = FormatGuid(d + kRule14GuidOffset);
      }
    } else if (rec.type == kBeginDataBar14 && rule14.measured) {
      rule14.measured = rec.payload.size == kDataBar14Bytes && d[0] == 0U && d[1] == 0U && d[2] == 0U && d[3] == 0U &&
                        d[4] <= 100U && d[5] <= 100U && d[6] <= 1U && d[7] <= 2U && d[8] <= 2U &&
                        (d[9] & 0xF0U) == 0U && d[10] == 0U;
      if (rule14.measured) {
        rule14.has_bar = true;
        rule14.show_value = d[6] == 1U;
        rule14.bar.min_length_pct = d[4];
        rule14.bar.max_length_pct = d[5];
        rule14.bar.direction = static_cast<cf::DataBarDirection>(d[7]);
        rule14.bar.axis_position = static_cast<cf::DataBarAxisPosition>(d[8]);
        rule14.flags = d[9];
        rule14.bar.gradient = (rule14.flags & kBar14Gradient) != 0U;
      }
    } else if (rec.type == kCfvo14 && rule14.measured && rule14.has_bar) {
      if (const std::optional<cf::CfvoType> type = detail::Cfvo14Type(rec.payload)) {
        rule14.bounds.push_back(*type);
      }
    } else if (rec.type == kColor14 && rule14.measured) {
      const std::optional<cf::Color> color = DecodeColor14(rec.type, rec.payload);
      rule14.measured = color.has_value();
      if (color) {
        rule14.colors.push_back(*color);
      }
    } else if (rec.type == kEndCfRule14 && rule14.measured && rule14.has_bar) {
      const bool border = (rule14.flags & kBar14Border) != 0U;
      const bool negative_fill = (rule14.flags & kBar14NegativeFill) != 0U;
      const bool negative_border = border && (rule14.flags & kBar14NegativeBorder) != 0U;
      const bool axis = rule14.bar.axis_position != cf::DataBarAxisPosition::None;
      const std::size_t expected = static_cast<std::size_t>(border) + static_cast<std::size_t>(negative_fill) +
                                   static_cast<std::size_t>(negative_border) + static_cast<std::size_t>(axis);
      for (cf::ConditionalFormat& format : formats) {
        for (cf::CFRule& rule : format.rules) {
          // The payload mirrors the legacy rule's showValue.
          if (rule.id != rule14.id || !rule.data_bar || rule14.colors.size() != expected ||
              rule.data_bar->show_value != rule14.show_value) {
            continue;
          }
          cf::DataBarSpec& out = *rule.data_bar;
          std::size_t next = 0;
          if (border) {
            out.border = rule14.colors[next++];
          }
          if (negative_fill) {
            out.negative_fill = rule14.colors[next++];
          } else {
            out.negative_fill.reset();
          }
          if (negative_border) {
            out.negative_border = rule14.colors[next++];
          }
          if (axis) {
            out.axis_color = rule14.colors[next++];
          }
          out.axis_position = rule14.bar.axis_position;
          out.direction = rule14.bar.direction;
          out.gradient = rule14.bar.gradient;
          out.borderless_negative_border = !border && (rule14.flags & kBar14NegativeBorder) != 0U;
          const std::uint8_t legacy_min = out.min_length_pct;
          const std::uint8_t legacy_max = out.max_length_pct;
          out.min_length_pct = rule14.bar.min_length_pct;
          out.max_length_pct = rule14.bar.max_length_pct;
          cf::settle_data_bar_lengths(out, legacy_min, legacy_max);
          if (rule14.bounds.size() == 2U) {
            cf::settle_data_bar_bounds(out, rule14.bounds[0], rule14.bounds[1]);
          }
        }
      }
      rule14.measured = false;
    }
  }
}

namespace {

bool IsMeasuredDataBarRule14(const FramedRecord& rec) {
  return rec.type == kBeginCfRule14 && IsLinkedDataBarHead(rec.payload);
}

/// True when the retained BrtCFVO14 `payload` states `v`; one whose value cannot be read is compared by type.
bool StatesThreshold14(ByteSpan payload, const cf::CfValueObject& v, const MergeRange& base,
                       const FeatureFormulaReadContext& ctx) {
  if (detail::Cfvo14Type(payload) != std::optional<cf::CfvoType>(v.type)) {
    return false;
  }
  const std::optional<cf::CfValueObject> held = detail::DecodeCfvo14(payload, /*icon=*/false, base, ctx);
  return !held || held->value == v.value;
}

/// A retained x14 data-bar rule (`recs[first..last]`, BrtBeginCFRule14 to
/// BrtEndCFRule14) rewritten from `bar`, whose block starts at `base`, or the
/// source bytes when its BrtBeginDataBar14 is not the supported shape. A
/// threshold that already states `bar`'s keeps its record.
Expected<std::vector<std::uint8_t>, Error> RewriteRule14(const std::vector<std::uint8_t>& buf,
                                                         const std::vector<FramedRecord>& recs, std::size_t first,
                                                         std::size_t last, const cf::DataBarSpec& bar,
                                                         const MergeRange& base, const FeatureFormulaReadContext& read,
                                                         const FeatureFormulaWriteContext& write) {
  std::vector<std::uint8_t> out;
  std::vector<std::uint8_t> colors;
  bool colors_pending = false;
  const std::array<const cf::CfValueObject*, 2> bounds = {&bar.min, &bar.max};
  std::size_t bound = 0;
  for (std::size_t i = first; i <= last; ++i) {
    const FramedRecord& rec = recs[i];
    if (rec.type == kBeginDataBar14) {
      if (rec.payload.size != kDataBar14Bytes) {
        std::vector<std::uint8_t> raw;
        for (std::size_t k = first; k <= last; ++k) {
          append_record(raw, buf, recs[k]);
        }
        return raw;
      }
      EmitDataBar14(out, colors, bar);
      colors_pending = true;
    } else if (rec.type == kColor14) {
      continue;
    } else if (rec.type == kCfvo14 && bound < bounds.size() &&
               !StatesThreshold14(rec.payload, *bounds[bound], base, read)) {
      RETURN_IF_ERROR(detail::EmitCfvo14(out, *bounds[bound++], /*icon=*/false, base, write));
    } else {
      bound += rec.type == kCfvo14 ? 1U : 0U;
      if (colors_pending && rec.type != kCfvo14) {
        out.insert(out.end(), colors.begin(), colors.end());
        colors_pending = false;
      }
      append_record(out, buf, rec);
    }
  }
  return out;
}

std::size_t FindType(const std::vector<FramedRecord>& recs, std::size_t from, std::size_t until, std::uint16_t type) {
  for (std::size_t i = from; i < until; ++i) {
    if (recs[i].type == type) {
      return i;
    }
  }
  return until;
}

/// The sqref of a BrtBeginConditionalFormatting14: FRTHeader flags 0x02, one
/// FRTSqref (flags, Sqrfx), then ccf and fPivot. False for any other shape.
bool ParseBlockHead(const FramedRecord& rec, std::vector<MergeRange>& ranges) {
  const ByteSpan p = rec.payload;
  if (p.size < 12U || load_u32(p.data) != 2U || load_u32(p.data + 4) != 1U) {
    return false;
  }
  ByteSpan cursor{p.data + 12, p.size - 12U};
  return read_sqref(cursor, ranges) && cursor.size == 8U && load_u32(cursor.data + 4) <= 1U;
}

/// fPivot of a head `ParseBlockHead` accepts: the block holds pivot-scoped rules.
bool BlockHeadPivot(const FramedRecord& rec) {
  return load_u32(rec.payload.data + rec.payload.size - 4U) == 1U;
}

/// What a rule callback decides for one x14 rule.
struct RuleOutcome {
  enum class Kind { kKeep, kDrop, kReplace } kind = Kind::kKeep;
  std::vector<std::uint8_t> bytes;
};

/// Per-rule callback of `RewriteX14Rules`; `ctx` is the pointer handed to it.
using X14RuleVisit = RuleOutcome (*)(void* ctx, const std::vector<FramedRecord>& recs, std::size_t first,
                                     std::size_t last, const std::vector<MergeRange>& ranges, std::size_t block);

/// The `X14RuleVisit` that calls the callable of type `Visit` at `ctx`.
template <typename Visit>
RuleOutcome CallX14RuleVisit(void* ctx, const std::vector<FramedRecord>& recs, std::size_t first, std::size_t last,
                             const std::vector<MergeRange>& ranges, std::size_t block) {
  return (*static_cast<Visit*>(ctx))(recs, first, last, ranges, block);
}

/// Rebuilds the x14 CF containers of `records`, passing every rule
/// (`recs[first..last]`, BrtBeginCFRule14 to BrtEndCFRule14), its block's
/// ranges (empty when its head is not the supported shape) and the index of
/// its block's head record to `visit`. A
/// block's ccf follows the rules it keeps; a block or
/// container left empty goes. Records outside a container pass through.
void RewriteX14Rules(std::vector<std::uint8_t>& records, X14RuleVisit visit, void* ctx) {
  const std::vector<FramedRecord> recs = split_records(records);
  std::vector<std::uint8_t> out;
  const std::size_t n = recs.size();
  for (std::size_t i = 0; i < n;) {
    const std::size_t close = FindType(recs, i, n, kEndCfs14);
    const bool container = recs[i].type == kFrtBegin && i + 1U < n && recs[i + 1U].type == kBeginCfs14 &&
                           close + 1U < n && recs[close + 1U].type == kFrtEnd;
    if (!container) {
      append_record(out, records, recs[i]);
      ++i;
      continue;
    }
    std::vector<std::uint8_t> inner;
    for (std::size_t k = i + 2U; k < close;) {
      const std::size_t block_end = FindType(recs, k, close, kEndCondFmt14);
      if (recs[k].type != kBeginCondFmt14 || block_end == close) {
        append_record(inner, records, recs[k]);
        ++k;
        continue;
      }
      std::vector<MergeRange> ranges;
      const bool head_ok = ParseBlockHead(recs[k], ranges);
      std::vector<std::uint8_t> block;
      std::size_t rules = 0;
      std::size_t kept = 0;
      for (std::size_t l = k + 1U; l < block_end;) {
        const std::size_t rule_end = FindType(recs, l, block_end, kEndCfRule14);
        if (recs[l].type != kBeginCfRule14 || rule_end == block_end) {
          append_record(block, records, recs[l]);
          ++l;
          continue;
        }
        ++rules;
        RuleOutcome outcome = visit(ctx, recs, l, rule_end, head_ok ? ranges : std::vector<MergeRange>{}, k);
        if (outcome.kind == RuleOutcome::Kind::kKeep) {
          for (std::size_t m = l; m <= rule_end; ++m) {
            append_record(block, records, recs[m]);
          }
          ++kept;
        } else if (outcome.kind == RuleOutcome::Kind::kReplace) {
          block.insert(block.end(), outcome.bytes.begin(), outcome.bytes.end());
          ++kept;
        }
        l = rule_end + 1U;
      }
      if (kept != 0U || rules == 0U) {
        if (kept != rules && head_ok) {
          std::vector<std::uint8_t> head(recs[k].payload.data, recs[k].payload.data + recs[k].payload.size);
          store_u32(head.data() + head.size() - 8U, static_cast<std::uint32_t>(kept));
          emit_record(inner, kBeginCondFmt14, head);
        } else {
          append_record(inner, records, recs[k]);
        }
        inner.insert(inner.end(), block.begin(), block.end());
        append_record(inner, records, recs[block_end]);
      }
      k = block_end + 1U;
    }
    if (!inner.empty()) {
      append_record(out, records, recs[i]);
      append_record(out, records, recs[i + 1U]);
      out.insert(out.end(), inner.begin(), inner.end());
      append_record(out, records, recs[close]);
      append_record(out, records, recs[close + 1U]);
    }
    i = close + 2U;
  }
  if (n != 0U) {
    records = std::move(out);
  }
}

/// Splices `groups` (whole BrtBeginConditionalFormatting14 blocks) into the
/// retained x14 container of `records`, at its start when `front`, else at
/// its end, or appends a new container.
void InsertX14Blocks(std::vector<std::uint8_t>& records, const std::vector<std::uint8_t>& groups, bool front = false) {
  const std::vector<FramedRecord> recs = split_records(records);
  for (std::size_t i = 0; i + 1U < recs.size(); ++i) {
    if (recs[i].type == kFrtBegin && recs[i + 1U].type == kBeginCfs14) {
      const std::size_t close = FindType(recs, i, recs.size(), kEndCfs14);
      if (close != recs.size()) {
        const std::size_t at = front ? recs[i + 2U].begin : recs[close].begin;
        records.insert(records.begin() + static_cast<std::ptrdiff_t>(at), groups.begin(), groups.end());
        return;
      }
    }
  }
  const std::vector<std::uint8_t> block = frt_container_block(recs, kBeginCfs14, kEndCfs14, groups);
  // The x14 container leads the worksheet future records; Excel keeps the
  // sheet's revision-uid wrapper last.
  std::size_t at = records.size();
  for (const FramedRecord& r : recs) {
    if (r.type == kFrtBegin) {
      at = r.begin;
      break;
    }
  }
  if (at == records.size() && recs.size() >= 3U && recs[recs.size() - 3U].type == kAcBegin) {
    at = recs[recs.size() - 3U].begin;
  }
  records.insert(records.begin() + static_cast<std::ptrdiff_t>(at), block.begin(), block.end());
}

bool SameSqref(const std::vector<cf::CFCellRange>& a, const std::vector<MergeRange>& b) {
  if (a.size() != b.size()) {
    return false;
  }
  for (std::size_t i = 0; i < a.size(); ++i) {
    if (a[i].first.row != b[i].first_row || a[i].first.col != b[i].first_col || a[i].last.row != b[i].last_row ||
        a[i].last.col != b[i].last_col) {
      return false;
    }
  }
  return true;
}

/// BrtBeginConditionalFormatting14 for `ranges` holding `rules` rules.
void EmitBlockHead(std::vector<std::uint8_t>& dst, const std::vector<MergeRange>& ranges, std::uint32_t rules,
                   bool pivot) {
  std::vector<std::uint8_t> head = {0x02, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00};
  emit_sqref(head, ranges);
  emit_u32(head, rules);
  emit_u32(head, pivot ? 1U : 0U);
  emit_record(dst, kBeginCondFmt14, head);
}

}  // namespace

Expected<void, Error> reconcile_x14_data_bars(std::vector<std::uint8_t>& records,
                                              const std::vector<cf::ConditionalFormat>& formats,
                                              std::unordered_set<std::string>& linked, std::string_view own_sheet,
                                              const FeatureFormulaWriteContext& ctx,
                                              const std::vector<XlsbExternSheetEntry>& extern_sheets) {
  std::unordered_map<std::string, std::pair<const cf::ConditionalFormat*, const cf::DataBarSpec*>> model;
  // The payloads of bars whose ranges changed: one block over the new ranges per legacy block, as Excel writes them.
  struct MovedBlock {
    const cf::ConditionalFormat* format;
    bool pivot;
    std::uint32_t rules;
    std::vector<std::uint8_t> bytes;
  };
  std::vector<MovedBlock> moved;
  for (const cf::ConditionalFormat& format : formats) {
    for (const cf::CFRule& rule : format.rules) {
      if (!rule.id.empty() && rule.data_bar && !is_x14_only_rule(rule, own_sheet, &ctx.sheet_names)) {
        model.emplace(rule.id, std::make_pair(&format, &*rule.data_bar));
      }
    }
  }
  const FeatureFormulaLoadView load_view(ctx, extern_sheets, own_sheet);
  Expected<void, Error> status = Expected<void, Error>::Ok();
  auto visit = [&](const std::vector<FramedRecord>& recs, std::size_t first, std::size_t last,
                   const std::vector<MergeRange>& ranges, std::size_t block) {
    RuleOutcome outcome;
    if (!status || !IsMeasuredDataBarRule14(recs[first])) {
      return outcome;
    }
    const std::string id = FormatGuid(recs[first].payload.data + kRule14GuidOffset);
    const auto it = model.find(id);
    if (it == model.end()) {
      outcome.kind = RuleOutcome::Kind::kDrop;
      return outcome;
    }
    const cf::ConditionalFormat* const format = it->second.first;
    auto rewritten = RewriteRule14(records, recs, first, last, *it->second.second,
                                   sqref_base(cf::merge_ranges_of(format->sqref)), load_view.context(), ctx);
    if (!rewritten) {
      status = rewritten.error();
      return outcome;
    }
    outcome.bytes = std::move(rewritten).value();
    linked.insert(id);
    if (ranges.empty() || SameSqref(format->sqref, ranges)) {
      outcome.kind = RuleOutcome::Kind::kReplace;
      return outcome;
    }
    outcome.kind = RuleOutcome::Kind::kDrop;
    const bool pivot = BlockHeadPivot(recs[block]);
    auto target = std::find_if(moved.begin(), moved.end(), [&](const MovedBlock& candidate) {
      return candidate.format == format && candidate.pivot == pivot;
    });
    if (target == moved.end()) {
      target = moved.insert(moved.end(), MovedBlock{format, pivot, 0U, {}});
    }
    ++target->rules;
    target->bytes.insert(target->bytes.end(), outcome.bytes.begin(), outcome.bytes.end());
    return outcome;
  };
  RewriteX14Rules(records, &CallX14RuleVisit<decltype(visit)>, &visit);
  RETURN_IF_ERROR(status);
  std::vector<std::uint8_t> groups;
  for (const MovedBlock& block : moved) {
    EmitBlockHead(groups, cf::merge_ranges_of(block.format->sqref), block.rules, block.pivot);
    groups.insert(groups.end(), block.bytes.begin(), block.bytes.end());
    emit_empty_record(groups, kEndCondFmt14);
  }
  if (!groups.empty()) {
    InsertX14Blocks(records, groups);
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> add_x14_data_bars(std::vector<std::uint8_t>& records,
                                        const std::vector<cf::ConditionalFormat>& formats,
                                        std::unordered_set<std::string>& linked, std::string_view own_sheet,
                                        const FeatureFormulaWriteContext& ctx) {
  std::vector<std::uint8_t> groups;
  for (const cf::ConditionalFormat& format : formats) {
    const std::vector<MergeRange> ranges = cf::merge_ranges_of(format.sqref);
    const MergeRange base = sqref_base(ranges);
    // Excel writes one x14 block per legacy block, holding every payload that block's rules need.
    std::vector<const cf::CFRule*> pending;
    for (const cf::CFRule& rule : format.rules) {
      if (rule.id.empty() || !rule.data_bar || linked.count(rule.id) != 0U || !data_bar_needs_x14(*rule.data_bar) ||
          is_x14_only_rule(rule, own_sheet, &ctx.sheet_names)) {
        continue;
      }
      pending.push_back(&rule);
      linked.insert(rule.id);
    }
    if (pending.empty()) {
      continue;
    }
    EmitBlockHead(groups, ranges, static_cast<std::uint32_t>(pending.size()), format.pivot_scope);
    for (const cf::CFRule* rule : pending) {
      std::array<std::uint8_t, kGuidBytes> guid{};
      if (!ParseGuid(rule->id, guid)) {
        return refuse_write("XLSB conditional format x14 link id is not a GUID: " + rule->id);
      }
      const cf::DataBarSpec& bar = *rule->data_bar;
      std::vector<std::uint8_t> rule14(kDataBarRule14Bytes, 0U);
      rule14[4] = 4U;
      std::fill(rule14.begin() + 16, rule14.begin() + 20, std::uint8_t{0xFF});
      std::copy(guid.begin(), guid.end(), rule14.begin() + static_cast<std::ptrdiff_t>(kRule14GuidOffset));
      rule14[66] = 1U;
      emit_record(groups, kBeginCfRule14, rule14);
      std::vector<std::uint8_t> colors;
      EmitDataBar14(groups, colors, bar);
      for (const cf::CfValueObject* v : {&bar.min, &bar.max}) {
        RETURN_IF_ERROR(detail::EmitCfvo14(groups, *v, /*icon=*/false, base, ctx));
      }
      groups.insert(groups.end(), colors.begin(), colors.end());
      emit_empty_record(groups, kEndDataBar14);
      emit_empty_record(groups, kEndCfRule14);
    }
    emit_empty_record(groups, kEndCondFmt14);
  }
  if (!groups.empty()) {
    InsertX14Blocks(records, groups);
  }
  return Expected<void, Error>::Ok();
}

namespace {

bool IsVisualRule(cf::RuleType type) {
  return type == cf::RuleType::ColorScale || type == cf::RuleType::DataBar || type == cf::RuleType::IconSet;
}

/// The dxf copy between the rule head and BrtEndCFRule14
/// (`recs[from..until)`): nothing, or BrtBeginDXFs, one BrtDXF, BrtEndDXFs.
/// False for any other run, or for a copy that states formatting the
/// rule's dxfId does not name.
bool IsDxfCopy(const std::vector<FramedRecord>& recs, std::size_t from, std::size_t until, bool has_dxf) {
  if (from == until) {
    return true;
  }
  if (until - from != 3U) {
    return false;
  }
  const ByteSpan begin = recs[from].payload;
  const ByteSpan dxf = recs[from + 1U].payload;
  // BrtDXF after its FRTBlank: u16 flags, u16 reserved, u16 property count.
  return recs[from].type == kBrtBeginDxfs && begin.size == 8U && load_u32(begin.data) == 0U &&
         load_u32(begin.data + 4) == 1U && recs[from + 1U].type == kBrtDxf && dxf.size >= 10U &&
         load_u32(dxf.data) == 0U && (has_dxf || (dxf.data[8] == 0U && dxf.data[9] == 0U)) &&
         recs[from + 2U].type == kBrtEndDxfs && recs[from + 2U].payload.size == 0U;
}

/// The fields of a standalone formula rule's BrtBeginCFRule14, its
/// FRTFormulas left encoded.
struct Rule14Head {
  std::vector<ByteSpan> formulas;
  std::uint32_t dxf = kNoDxf;
  std::int32_t priority = 0;
  bool slot1 = false;
  bool slot2 = false;
  std::string id;
};

/// `p` read as a standalone non-visual rule with iPri > 0 and a GUID, or
/// nothing for any other shape. `rule` receives its kind fields.
std::optional<Rule14Head> ParseRule14Head(ByteSpan p, cf::CFRule& rule) {
  Rule14Head head;
  auto header = read_u32(p);
  if (!header || (header.value() != 0U && header.value() != kFrtHeaderFormulas)) {
    return std::nullopt;
  }
  if (header.value() == kFrtHeaderFormulas) {
    auto count = read_u32(p);
    if (!count || count.value() == 0U || count.value() > 2U) {
      return std::nullopt;
    }
    for (std::uint32_t i = 0; i < count.value(); ++i) {
      const auto extent = frt_formula_extent(p);
      if (!extent) {
        return std::nullopt;
      }
      const std::size_t size = extent->size();
      head.formulas.push_back(ByteSpan{p.data, size});
      p.data += size;
      p.size -= size;
    }
  }
  const std::optional<CfRuleHead> fixed = read_cf_rule_head(p);
  if (!fixed || !fixed->reserved_zero || fixed->formula_bytes[2] != 0U || fixed->priority <= 0) {
    return std::nullopt;
  }
  auto text = read_xlnullablewidestring(p);
  if (!text || p.size != kRule14TailBytes || load_u32(p.data + kGuidBytes) != 1U) {
    return std::nullopt;
  }
  if (!decode_cf_rule_fields(fixed->fields, std::move(text).value(), rule) || IsVisualRule(rule.type)) {
    return std::nullopt;
  }
  head.slot1 = fixed->formula_bytes[0] != 0U;
  head.slot2 = fixed->formula_bytes[1] != 0U;
  const std::size_t slots = static_cast<std::size_t>(head.slot1) + static_cast<std::size_t>(head.slot2);
  if (slots != head.formulas.size() || (slots != 0U && !cf_rule_has_formulas(rule.type))) {
    return std::nullopt;
  }
  head.dxf = fixed->dxf;
  head.priority = fixed->priority;
  head.id = FormatGuid(p.data);
  return head;
}

/// The standalone formula rule `recs[first..last]`, or nothing when any
/// record is outside the shape above or the rule is a visual one.
std::optional<cf::CFRule> DecodeFormulaRule14(const std::vector<FramedRecord>& recs, std::size_t first,
                                              std::size_t last, const MergeRange& base,
                                              const FeatureFormulaReadContext& ctx) {
  cf::CFRule rule;
  std::optional<Rule14Head> head = ParseRule14Head(recs[first].payload, rule);
  if (!head || !IsDxfCopy(recs, first + 1U, last, head->dxf != kNoDxf) || recs[last].payload.size != 0U) {
    return std::nullopt;
  }
  std::vector<std::string> formulas;
  for (ByteSpan span : head->formulas) {
    auto f = read_frt_formula(span, base.first_row, base.first_col, ctx);
    if (!f) {
      return std::nullopt;
    }
    formulas.push_back(std::move(f).value());
  }
  std::size_t next = 0;
  if (head->slot1) {
    rule.formula1 = std::move(formulas[next++]);
  }
  if (head->slot2) {
    rule.formula2 = std::move(formulas[next++]);
  }
  // An empty token list is an absent formula that keeps the other one in its slot, as in BrtBeginCFRule.
  for (std::optional<std::string>* slot : {&rule.formula1, &rule.formula2}) {
    if (slot->has_value() && (*slot)->empty()) {
      slot->reset();
    }
  }
  rule.priority = head->priority;
  if (head->dxf != kNoDxf) {
    rule.dxf_id = head->dxf;
  }
  rule.id = std::move(head->id);
  return rule;
}

/// `rule` as a standalone BrtBeginCFRule14 .. BrtEndCFRule14 under `id`.
/// `dxf_copy` (framed records, possibly none) goes before BrtEndCFRule14;
/// dxfId alone names the formatting.
Expected<void, Error> EmitFormulaRule14(std::vector<std::uint8_t>& dst, const cf::CFRule& rule, const std::string& id,
                                        const MergeRange& base, const FeatureFormulaWriteContext& ctx,
                                        const std::vector<std::uint8_t>& dxf_copy = {}) {
  ASSIGN_OR_RETURN(CfRuleFields fields, encode_cf_rule_fields(rule));
  std::array<std::uint8_t, kGuidBytes> guid{};
  if (!ParseGuid(id, guid)) {
    return refuse_write("XLSB conditional format x14 rule id is not a GUID: " + id);
  }
  if (rule.priority <= 0) {
    return refuse_write("XLSB conditional format x14 rule needs a positive priority");
  }
  std::array<std::uint32_t, 2> cb{};
  std::vector<std::uint8_t> list;
  std::uint32_t count = 0;
  if (cf_rule_has_formulas(rule.type)) {
    const std::optional<std::string>* sources[2] = {&rule.formula1, &rule.formula2};
    for (std::size_t i = 0; i < 2U; ++i) {
      if (!sources[i]->has_value() || (*sources[i])->empty()) {
        continue;
      }
      ASSIGN_OR_RETURN(const EncodedFeatureFormula f, encode_cf_formula(**sources[i], base, ctx));
      emit_frt_formula(list, f);
      const std::vector<std::uint8_t>& bytes = f.bytes;
      const std::optional<std::uint32_t> size =
          bytes.size() >= 4U ? frt_formula_size_field(bytes.data() + 4, load_u32(bytes.data())) : std::nullopt;
      cb[i] = size.value_or(f.cb_fmla);
      ++count;
    }
  }
  std::vector<std::uint8_t> p;
  emit_u32(p, count != 0U ? kFrtHeaderFormulas : 0U);
  if (count != 0U) {
    emit_u32(p, count);
    p.insert(p.end(), list.begin(), list.end());
  }
  emit_u32(p, fields.itype);
  emit_u32(p, fields.tmpl);
  emit_u32(p, rule.dxf_id.value_or(kNoDxf));
  emit_u32(p, static_cast<std::uint32_t>(rule.priority));
  emit_u32(p, fields.param);
  emit_u32(p, 0U);
  emit_u32(p, 0U);
  emit_u16(p, fields.flags);
  emit_u32(p, cb[0]);
  emit_u32(p, cb[1]);
  emit_u32(p, 0U);
  const bool has_text =
      rule.text.has_value() && (rule.type == cf::RuleType::ContainsText || rule.type == cf::RuleType::NotContainsText ||
                                rule.type == cf::RuleType::BeginsWith || rule.type == cf::RuleType::EndsWith);
  emit_xlnullablewidestring(p, has_text ? std::string_view(*rule.text) : std::string_view());
  p.insert(p.end(), guid.begin(), guid.end());
  emit_u32(p, 1U);
  emit_record(dst, kBeginCfRule14, p);
  dst.insert(dst.end(), dxf_copy.begin(), dxf_copy.end());
  emit_empty_record(dst, kEndCfRule14);
  return Expected<void, Error>::Ok();
}

}  // namespace

bool is_x14_icon_set_rule(const cf::CFRule& rule) {
  return rule.type == cf::RuleType::IconSet && rule.icon_set.has_value() && !rule.icon_set->custom_icons.empty();
}

bool is_x14_only_rule(const cf::CFRule& rule, std::string_view own_sheet, const std::vector<std::string>* sheet_list) {
  return is_x14_icon_set_rule(rule) || cf::rule_is_x14_only(rule, own_sheet, sheet_list);
}

bool is_x14_visual_rule(const cf::CFRule& rule, std::string_view own_sheet,
                        const std::vector<std::string>* sheet_list) {
  return IsVisualRule(rule.type) && is_x14_only_rule(rule, own_sheet, sheet_list);
}

namespace {

/// `ids` plus the non-empty id of every rule in `formats`.
std::unordered_set<std::string> CollectRuleIds(const std::vector<cf::ConditionalFormat>& formats,
                                               std::unordered_set<std::string> ids = {}) {
  for (const cf::ConditionalFormat& format : formats) {
    for (const cf::CFRule& rule : format.rules) {
      if (!rule.id.empty()) {
        ids.insert(rule.id);
      }
    }
  }
  return ids;
}

/// A model block over `ranges`, holding no rules yet.
cf::ConditionalFormat NewBlockFormat(const std::vector<MergeRange>& ranges, bool pivot) {
  cf::ConditionalFormat format;
  format.sqref = cf::sqref_of(ranges);
  format.pivot_scope = pivot;
  return format;
}

}  // namespace

void take_x14_rules(std::vector<std::uint8_t>& records, const FeatureFormulaReadContext& ctx,
                    std::vector<cf::ConditionalFormat>& formats) {
  // x14 rules may share an id with each other; one a legacy rule holds is that rule's own copy.
  const std::unordered_set<std::string> legacy_ids = CollectRuleIds(formats);
  // The model block the current x14 block's formula rules join.
  std::size_t open_block = std::numeric_limits<std::size_t>::max();
  std::size_t open_format = 0;
  auto visit = [&](const std::vector<FramedRecord>& recs, std::size_t first, std::size_t last,
                   const std::vector<MergeRange>& ranges, std::size_t block) {
    RuleOutcome outcome;
    if (ranges.empty()) {
      return outcome;
    }
    const bool pivot = BlockHeadPivot(recs[block]);
    const MergeRange base = sqref_base(ranges);
    std::optional<cf::CFRule> rule = DecodeIconRule14(recs, first, last, base, ctx);
    if (!rule) {
      rule = DecodeDataBarRule14(recs, first, last, base, ctx);
    }
    if (!rule) {
      rule = DecodeColorScaleRule14(recs, first, last, base, ctx);
    }
    if (!rule) {
      std::optional<cf::CFRule> formula_rule = DecodeFormulaRule14(recs, first, last, base, ctx);
      if (!formula_rule || legacy_ids.count(formula_rule->id) != 0U) {
        return outcome;
      }
      if (block != open_block) {
        formats.push_back(NewBlockFormat(ranges, pivot));
        open_block = block;
        open_format = formats.size() - 1U;
      }
      formats[open_format].rules.push_back(std::move(*formula_rule));
      // The records stay as the placeholder `reconcile_x14_rules` rewrites,
      // so the sheet references they index keep their table.
      return outcome;
    }
    // Excel also writes the rule as a legacy icon set without the custom
    // icons; that copy and this one are a single rule.
    const auto is_shadow = [&rule](const cf::CFRule& other) {
      if (other.type != cf::RuleType::IconSet || !other.icon_set || !other.icon_set->custom_icons.empty()) {
        return false;
      }
      const cf::IconSetSpec& a = *other.icon_set;
      const cf::IconSetSpec& b = *rule->icon_set;
      const auto same_cfvo = [](const cf::CfValueObject& x, const cf::CfValueObject& y) {
        return x.type == y.type && x.value == y.value && x.gte == y.gte;
      };
      return a.name == b.name && a.reverse == b.reverse && a.show_value == b.show_value &&
             a.thresholds.size() == b.thresholds.size() && same_cfvo(a.floor, b.floor) &&
             std::equal(a.thresholds.begin(), a.thresholds.end(), b.thresholds.begin(), same_cfvo);
    };
    bool merged = false;
    const bool custom_icons = rule->icon_set.has_value() && !rule->icon_set->custom_icons.empty();
    for (cf::ConditionalFormat& format : formats) {
      if (!custom_icons || format.pivot_scope != pivot || !SameSqref(format.sqref, ranges)) {
        continue;
      }
      const auto shadow = std::find_if(format.rules.begin(), format.rules.end(), is_shadow);
      if (shadow != format.rules.end()) {
        shadow->icon_set->custom_icons = std::move(rule->icon_set->custom_icons);
        shadow->id = rule->id;
        merged = true;
        break;
      }
    }
    if (merged) {
      outcome.kind = RuleOutcome::Kind::kDrop;
      return outcome;
    }
    const auto same = std::find_if(formats.begin(), formats.end(), [&ranges, pivot](const cf::ConditionalFormat& f) {
      return f.pivot_scope == pivot && SameSqref(f.sqref, ranges);
    });
    if (same != formats.end()) {
      same->rules.push_back(std::move(*rule));
    } else {
      cf::ConditionalFormat format = NewBlockFormat(ranges, pivot);
      format.rules.push_back(std::move(*rule));
      formats.push_back(std::move(format));
    }
    outcome.kind = RuleOutcome::Kind::kDrop;
    return outcome;
  };
  RewriteX14Rules(records, &CallX14RuleVisit<decltype(visit)>, &visit);
}

bool tail_holds_unmodelled_cf(const XlsbSheetTail& tail, const std::vector<cf::ConditionalFormat>& formats) {
  std::unordered_set<std::string> model_ids = CollectRuleIds(formats);
  for (const std::vector<std::uint8_t>* slot :
       {&tail.before_merges, &tail.after_merges_before_hyperlinks, &tail.after_hyperlinks}) {
    ByteSpan cursor{slot->data(), slot->size()};
    while (cursor.size != 0U) {
      auto rec = read_record(cursor);
      if (!rec) {
        return true;
      }
      const ByteSpan p = rec.value().payload;
      if (rec.value().type == kBrtBeginConditionalFormatting) {
        return true;
      }
      // Every BrtBeginCFRule14 ends with the rule GUID and fGuid.
      if (rec.value().type == kBeginCfRule14 &&
          (p.size < kRule14TailBytes || model_ids.count(FormatGuid(p.data + p.size - kRule14TailBytes)) == 0U)) {
        return true;
      }
    }
  }
  return false;
}

namespace {

/// The iPri field of a BrtBeginCFRule14 payload `p`, past its optional FRTFormula list; null when the head does not
/// frame.
const std::uint8_t* Rule14PriorityField(ByteSpan p) {
  if (!skip_frt_formula_header(p)) {
    return nullptr;
  }
  // iType, iTemplate and dxfId precede iPri.
  if (p.size < 16U) {
    return nullptr;
  }
  return p.data + 12;
}

/// Appends to `out` the offset in `bytes` of every rule priority a save writes back as stored: each BrtBeginCFRule's,
/// and each positive one of a BrtBeginCFRule14 whose rule `model_ids` does not hold. False when one cannot be located.
bool RetainedPriorityOffsets(const std::vector<std::uint8_t>& bytes, const std::unordered_set<std::string>& model_ids,
                             std::vector<std::size_t>& out) {
  ByteSpan cursor{bytes.data(), bytes.size()};
  while (cursor.size != 0U) {
    auto rec = read_record(cursor);
    if (!rec) {
      return false;
    }
    const ByteSpan p = rec.value().payload;
    const std::uint8_t* field = nullptr;
    if (rec.value().type == kBrtBeginCFRule) {
      // iType, iTemplate, dxfId, then iPri.
      if (p.size < 16U) {
        return false;
      }
      field = p.data + 12;
    } else if (rec.value().type == kBeginCfRule14) {
      cf::CFRule scratch;
      const std::optional<Rule14Head> head = ParseRule14Head(p, scratch);
      if (head && model_ids.count(head->id) != 0U) {
        // Rewritten from the model on save.
        continue;
      }
      field = Rule14PriorityField(p);
      if (field == nullptr) {
        return false;
      }
      // A linked data-bar payload carries no priority (iPri 0xFFFFFFFF).
      if (static_cast<std::int32_t>(load_u32(field)) <= 0) {
        continue;
      }
    } else {
      continue;
    }
    out.push_back(static_cast<std::size_t>(field - bytes.data()));
  }
  return true;
}

/// A rule the reader adopted into the model: a save drops its records when the model no longer holds the rule.
bool IsAdoptedFormulaRule14(const std::vector<FramedRecord>& recs, std::size_t first, std::size_t last,
                            const std::vector<MergeRange>& ranges, const FeatureFormulaReadContext& read_ctx) {
  cf::CFRule kind;
  const std::optional<Rule14Head> head = ParseRule14Head(recs[first].payload, kind);
  return !ranges.empty() && head && IsDxfCopy(recs, first + 1U, last, head->dxf != kNoDxf) &&
         DecodeFormulaRule14(recs, first, last, sqref_base(ranges), read_ctx).has_value();
}

}  // namespace

bool retained_cf_priorities(const Workbook& wb, std::size_t sheet_index, std::vector<std::int64_t>* out) {
  const Sheet& sheet = wb.sheet(sheet_index);
  const XlsbSheetTail& tail = sheet.xlsb_tail();
  const std::vector<cf::ConditionalFormat>& formats = sheet.conditional_formats();
  std::unordered_set<std::string> model_ids = CollectRuleIds(formats);
  // The save-time context, built when the first record needs it.
  std::vector<std::string> sheet_names;
  std::vector<OrderedName> ordered_names;
  NameTable name_table;
  SheetRangeTable no_ranges;
  std::optional<FeatureFormulaWriteContext> write_ctx;
  std::optional<FeatureFormulaLoadView> load_view;
  std::vector<std::int64_t> priorities;
  for (const std::vector<std::uint8_t>* tail_slot :
       {&tail.before_merges, &tail.after_merges_before_hyperlinks, &tail.after_hyperlinks}) {
    // Without the records `reconcile_x14_rules` drops.
    std::vector<std::uint8_t> pruned = *tail_slot;
    auto visit = [&](const std::vector<FramedRecord>& recs, std::size_t first, std::size_t last,
                     const std::vector<MergeRange>& ranges, std::size_t) {
      RuleOutcome outcome;
      const std::optional<Rule14Head> head = [&] {
        cf::CFRule kind;
        return ParseRule14Head(recs[first].payload, kind);
      }();
      if (ranges.empty() || !head || model_ids.count(head->id) != 0U) {
        return outcome;
      }
      if (!load_view) {
        sheet_names = sheet_names_of(wb);
        BuildOrderedNames(wb, ordered_names);
        name_table = BuildNameTableForScope(wb, ordered_names, static_cast<std::int32_t>(sheet_index));
        write_ctx.emplace(FeatureFormulaWriteContext{sheet_names, no_ranges, name_table, wb.excel_profile().host});
        load_view.emplace(*write_ctx, tail.extern_sheets, sheet.name());
      }
      if (IsAdoptedFormulaRule14(recs, first, last, ranges, load_view->context())) {
        outcome.kind = RuleOutcome::Kind::kDrop;
      }
      return outcome;
    };
    RewriteX14Rules(pruned, &CallX14RuleVisit<decltype(visit)>, &visit);
    std::vector<std::size_t> offsets;
    if (!RetainedPriorityOffsets(pruned, model_ids, offsets)) {
      return false;
    }
    for (const std::size_t at : offsets) {
      // Signed, as the model reads and writes the field.
      priorities.push_back(static_cast<std::int32_t>(load_u32(pruned.data() + at)));
    }
  }
  *out = std::move(priorities);
  return true;
}

bool retained_cf_priority_max(const Workbook& wb, std::size_t sheet_index, std::int64_t* out_max) {
  std::vector<std::int64_t> priorities;
  if (!retained_cf_priorities(wb, sheet_index, &priorities)) {
    return false;
  }
  std::int64_t max = 0;
  for (const std::int64_t priority : priorities) {
    max = std::max(max, priority);
  }
  *out_max = max;
  return true;
}

bool remap_retained_cf_priorities(Workbook& wb, std::size_t sheet_index, FunctionRef<std::int64_t(std::int64_t)> map) {
  Sheet& sheet = wb.sheet(sheet_index);
  const std::unordered_set<std::string> model_ids = CollectRuleIds(sheet.conditional_formats());
  XlsbSheetTail tail = sheet.xlsb_tail();
  for (std::vector<std::uint8_t>* slot :
       {&tail.before_merges, &tail.after_merges_before_hyperlinks, &tail.after_hyperlinks}) {
    std::vector<std::size_t> offsets;
    if (!RetainedPriorityOffsets(*slot, model_ids, offsets)) {
      return false;
    }
    for (const std::size_t at : offsets) {
      const std::int64_t stored = static_cast<std::int32_t>(load_u32(slot->data() + at));
      const std::int64_t mapped = map(stored);
      if (mapped == stored) {
        continue;
      }
      if (mapped < 1 || mapped > std::numeric_limits<std::int32_t>::max()) {
        return false;
      }
      store_u32(slot->data() + at, static_cast<std::uint32_t>(mapped));
    }
  }
  sheet.set_xlsb_tail(std::move(tail));
  return true;
}

void collect_x14_rule_ids(const std::vector<std::uint8_t>& records, std::unordered_set<std::string>& ids) {
  ByteSpan cursor{records.data(), records.size()};
  while (cursor.size != 0U) {
    auto rec = read_record(cursor);
    if (!rec) {
      return;
    }
    const ByteSpan p = rec.value().payload;
    // Every BrtBeginCFRule14 ends with the rule GUID and fGuid.
    if (rec.value().type == kBeginCfRule14 && p.size >= kRule14TailBytes && load_u32(p.data + p.size - 4U) == 1U) {
      ids.insert(FormatGuid(p.data + p.size - kRule14TailBytes));
    }
  }
}

Expected<void, Error> reconcile_x14_rules(std::vector<std::uint8_t>& records,
                                          const std::vector<cf::ConditionalFormat>& formats,
                                          const FeatureFormulaWriteContext& ctx, std::string_view own_sheet,
                                          const std::vector<XlsbExternSheetEntry>& extern_sheets,
                                          std::unordered_set<const cf::CFRule*>& linked) {
  std::unordered_map<std::string, std::vector<std::pair<const cf::ConditionalFormat*, const cf::CFRule*>>> model;
  for (const cf::ConditionalFormat& format : formats) {
    for (const cf::CFRule& rule : format.rules) {
      if (!rule.id.empty() && !IsVisualRule(rule.type) && is_x14_only_rule(rule, own_sheet, &ctx.sheet_names)) {
        model[rule.id].emplace_back(&format, &rule);
      }
    }
  }
  const FeatureFormulaLoadView load_view(ctx, extern_sheets, own_sheet);
  const FeatureFormulaReadContext& read_ctx = load_view.context();
  Expected<void, Error> status = Expected<void, Error>::Ok();
  auto visit = [&](const std::vector<FramedRecord>& recs, std::size_t first, std::size_t last,
                   const std::vector<MergeRange>& ranges, std::size_t block) {
    RuleOutcome outcome;
    cf::CFRule kind;
    const std::optional<Rule14Head> head = ParseRule14Head(recs[first].payload, kind);
    if (!status || ranges.empty() || !head || !IsDxfCopy(recs, first + 1U, last, head->dxf != kNoDxf)) {
      return outcome;
    }
    const auto it = model.find(head->id);
    if (it == model.end()) {
      // Only a rule the reader adopted, since removed from the model or no
      // longer x14-only (the base records carry it), leaves; one it could not
      // adopt stays verbatim.
      if (IsAdoptedFormulaRule14(recs, first, last, ranges, read_ctx)) {
        outcome.kind = RuleOutcome::Kind::kDrop;
      }
      return outcome;
    }
    // No rule of the id has this block's ranges and scope: `add_x14_rules` writes those left over afresh.
    outcome.kind = RuleOutcome::Kind::kDrop;
    const auto match = std::find_if(it->second.begin(), it->second.end(), [&](const auto& entry) {
      return linked.count(entry.second) == 0U && entry.first->pivot_scope == BlockHeadPivot(recs[block]) &&
             SameSqref(entry.first->sqref, ranges);
    });
    if (match == it->second.end()) {
      return outcome;
    }
    const cf::CFRule& rule = *match->second;
    std::vector<std::uint8_t> dxf_copy;
    if (rule.dxf_id.value_or(kNoDxf) == head->dxf) {
      for (std::size_t i = first + 1U; i < last; ++i) {
        append_record(dxf_copy, records, recs[i]);
      }
    }
    std::vector<std::uint8_t> bytes;
    if (auto s = EmitFormulaRule14(bytes, rule, head->id, sqref_base(ranges), ctx, dxf_copy); !s) {
      status = std::move(s);
      outcome.kind = RuleOutcome::Kind::kKeep;
      return outcome;
    }
    outcome.kind = RuleOutcome::Kind::kReplace;
    outcome.bytes = std::move(bytes);
    linked.insert(&rule);
    return outcome;
  };
  RewriteX14Rules(records, &CallX14RuleVisit<decltype(visit)>, &visit);
  return status;
}

Expected<void, Error> add_x14_rules(std::vector<std::uint8_t>& records,
                                    const std::vector<cf::ConditionalFormat>& formats,
                                    const FeatureFormulaWriteContext& ctx, std::string_view own_sheet,
                                    std::size_t sheet_index, const std::unordered_set<const cf::CFRule*>& linked,
                                    const std::unordered_set<std::string>& retained_ids) {
  std::unordered_set<std::string> used_ids = CollectRuleIds(formats, retained_ids);
  // The rule's own id, else a generated one that is then taken.
  const auto rule_id = [&](const cf::CFRule& rule) {
    std::string id = rule.id;
    if (id.empty()) {
      id = cf::x14_rule_id(sheet_index, rule.priority > 0 ? static_cast<std::uint32_t>(rule.priority) : 0U, used_ids);
      used_ids.insert(id);
    }
    return id;
  };
  std::vector<std::uint8_t> groups;
  for (const cf::ConditionalFormat& format : formats) {
    if (format.sqref.empty()) {
      continue;
    }
    const std::vector<MergeRange> ranges = cf::merge_ranges_of(format.sqref);
    const MergeRange base = sqref_base(ranges);
    const auto is_visual = [&](const cf::CFRule& rule) {
      return is_x14_visual_rule(rule, own_sheet, &ctx.sheet_names);
    };
    const auto visual_rules =
        static_cast<std::uint32_t>(std::count_if(format.rules.begin(), format.rules.end(), is_visual));
    if (visual_rules != 0U) {
      EmitBlockHead(groups, ranges, visual_rules, format.pivot_scope);
      for (const cf::CFRule& rule : format.rules) {
        if (!is_visual(rule)) {
          continue;
        }
        const std::string id = rule_id(rule);
        Expected<void, Error> status =
            rule.type == cf::RuleType::DataBar      ? EmitDataBarRule14(groups, rule, id, base, ctx)
            : rule.type == cf::RuleType::ColorScale ? EmitColorScaleRule14(groups, rule, id, base, ctx)
                                                    : EmitIconRule14(groups, rule, id, base, ctx);
        if (!status) {
          return status;
        }
      }
      emit_empty_record(groups, kEndCondFmt14);
    }
    for (const cf::CFRule& rule : format.rules) {
      if (is_visual(rule) || !is_x14_only_rule(rule, own_sheet, &ctx.sheet_names) || linked.count(&rule) != 0U) {
        continue;
      }
      const std::string id = rule_id(rule);
      EmitBlockHead(groups, ranges, 1U, format.pivot_scope);
      if (auto s = EmitFormulaRule14(groups, rule, id, base, ctx); !s) {
        return s;
      }
      emit_empty_record(groups, kEndCondFmt14);
    }
  }
  // Excel orders rules stored in the extension alone before data-bar payloads.
  if (!groups.empty()) {
    InsertX14Blocks(records, groups, /*front=*/true);
  }
  return Expected<void, Error>::Ok();
}

namespace detail {

Rule14Kind ReadRule14Kind(ByteSpan head) {
  Rule14Kind kind;
  if (!skip_frt_formula_header(head)) {
    return kind;
  }
  const std::optional<CfRuleHead> fixed = read_cf_rule_head(head);
  if (!fixed) {
    return kind;
  }
  cf::CFRule rule;
  if (decode_cf_rule_fields(fixed->fields, std::nullopt, rule)) {
    kind.type = rule.type;
  }
  // strParam, then the rule GUID and fGuid close the record.
  if (read_xlnullablewidestring(head) && head.size == kRule14TailBytes && load_u32(head.data + kGuidBytes) == 1U) {
    kind.id = FormatGuid(head.data);
  }
  return kind;
}

std::optional<cf::CfvoType> Cfvo14Type(ByteSpan payload) {
  // iType, numParam, fSaveGTE, fGTE and cbFmla close the record, after a four-byte FRT header at least.
  constexpr std::size_t kTailBytes = 24U;
  if (payload.size < kTailBytes + 4U) {
    return std::nullopt;
  }
  const std::uint32_t itype = load_u32(payload.data + payload.size - kTailBytes);
  for (std::size_t i = 0; i < kCfvo14Types.size(); ++i) {
    if (kCfvo14Types[i] == itype) {
      return static_cast<cf::CfvoType>(i);
    }
  }
  return std::nullopt;
}

bool IsFormulaCfvo14(ByteSpan payload) {
  return Cfvo14Type(payload).has_value() && load_u32(payload.data) == kFrtHeaderFormulas;
}

}  // namespace detail

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
