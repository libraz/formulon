//
// MS-XLSB conditional-formatting block codec: one
// BrtBeginConditionalFormatting .. BrtEndConditionalFormatting run to and
// from a `cf::ConditionalFormat`. Layouts follow Excel 365
// (macOS) re-saves, cross-checked against the .xlsx Excel wrote for the
// same workbook; `cf_records.cpp` carries the field tables.
//
// Decoding is all-or-nothing per block: a block holding any value outside
// the supported set (a theme colour, an unsupported template, a pivot-scoped
// block, a formula the Ptg codec refuses) decodes to nothing, and the
// caller keeps its bytes verbatim instead.

#ifndef FORMULON_IO_XLSB_CF_RECORDS_H_
#define FORMULON_IO_XLSB_CF_RECORDS_H_

#include <array>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_set>
#include <vector>

#include "cf/cf_types.h"
#include "io/cf_layout.h"
#include "io/xlsb/feature_formula.h"
#include "io/xlsb/record.h"
#include "io/zip_reader.h"
#include "sheet_passthrough.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/function_ref.h"

namespace formulon {

class Workbook;

namespace io {
namespace xlsb {

inline constexpr std::uint16_t kBrtBeginConditionalFormatting = 461;
inline constexpr std::uint16_t kBrtEndConditionalFormatting = 462;

/// Parses a conditional-format threshold given as text; empty text is 0.
Expected<double, Error> parse_threshold_number(const std::string& text);

/// The rule-kind fields BrtBeginCFRule and BrtBeginCFRule14 share: iType,
/// iTemplate, iParam and the flag word (stopIfTrue 0x02, above 0x04, bottom
/// 0x08, percent 0x10).
struct CfRuleFields {
  std::uint32_t itype = 0;
  std::uint32_t tmpl = 0;
  std::uint32_t param = 0;
  std::uint16_t flags = 0;
};

/// The fixed fields of BrtBeginCFRule, which BrtBeginCFRule14 repeats after its FRT header: iType to cbFmla3.
struct CfRuleHead {
  CfRuleFields fields;
  std::uint32_t dxf = 0;
  std::int32_t priority = 0;  // signed, as the writer stores it
  bool reserved_zero = false;
  std::uint32_t formula_bytes[3] = {0, 0, 0};
};

/// Reads a `CfRuleHead` off the front of `p`; empty when `p` is too short.
std::optional<CfRuleHead> read_cf_rule_head(ByteSpan& p);

/// Appends what `read_cf_rule_head` reads: `fields`, the dxf and priority of `rule`, and the byte counts of its two
/// formulas.
void emit_cf_rule_head(std::vector<std::uint8_t>& p, const CfRuleFields& fields, const cf::CFRule& rule,
                       const std::array<std::uint32_t, 2>& formula_bytes);

/// Sets `rule`'s type, its type-specific fields, stopIfTrue and the text of
/// a text rule from `fields` and `text` (`nullopt` for a null string, kept
/// distinct from an empty one). False for a combination outside the
/// supported set.
bool decode_cf_rule_fields(const CfRuleFields& fields, std::optional<std::string> text, cf::CFRule& rule);

/// The fields `decode_cf_rule_fields` reads back as `rule`. Fails for a rule
/// type or value the records cannot carry.
Expected<CfRuleFields, Error> encode_cf_rule_fields(const cf::CFRule& rule);

/// False for an iType whose rules state no dxf (colour scale, data bar, icon
/// set): their dxfId slot names nothing whatever the styles part holds. Excel
/// writes 0 there for a data bar and -1 for an icon set in an x14 rule, and
/// -1 in a legacy rule.
bool cf_rule_type_has_dxf(std::uint32_t itype);

/// Whether the rule type stores formula slots (the rank / average /
/// uniqueness and visual rules carry none).
bool cf_rule_has_formulas(cf::RuleType type);

/// Decodes one framed block, starting at its BrtBeginConditionalFormatting
/// and ending with its BrtEndConditionalFormatting.
std::optional<cf::ConditionalFormat> decode_cf_block(ByteSpan block, const FeatureFormulaReadContext& ctx);

/// The block `recs[first..last]` by what an edit moves its ranges by: each rule's type and id and its thresholds'
/// types, with "=" standing for a threshold formula. Nothing when a rule or threshold kind is outside the supported
/// set. Unlike `decode_cf_block`, no other field is read or checked.
std::optional<cf::ConditionalFormat> read_cf_block_kinds(const std::vector<FramedRecord>& recs, std::size_t first,
                                                         std::size_t last);

/// Folds the x14 data-bar settings the legacy records cannot carry
/// (negative fill and border, axis position and colour, border, gradient,
/// bar lengths) onto the linked rules of `formats`, as the .xlsx reader
/// does with `<x14:dataBar>`. `records` is a run of framed tail records;
/// the x14 blocks stay retained verbatim. An x14 rule whose records hold
/// anything unsupported leaves its legacy rule as decoded.
void apply_x14_data_bar_overlays(ByteSpan records, std::vector<cf::ConditionalFormat>& formats);

/// Brings the x14 data-bar rules in a sheet's retained tail `records` in
/// line with the model: a rule linked to a model data bar has its
/// settings and changed thresholds rewritten, a
/// data-bar rule whose model rule is gone, or is now `is_x14_only_rule` and
/// so written as a standalone rule, is dropped, along with any block or
/// container that leaves empty. Every data-bar id still present is added to
/// `linked`. Records this does not recognise pass through.
Expected<void, Error> reconcile_x14_data_bars(std::vector<std::uint8_t>& records,
                                              const std::vector<cf::ConditionalFormat>& formats,
                                              std::unordered_set<std::string>& linked, std::string_view own_sheet,
                                              const FeatureFormulaWriteContext& ctx,
                                              const std::vector<XlsbExternSheetEntry>& extern_sheets);

/// Adds an x14 data-bar rule to `records` (the tail slot after the
/// hyperlinks) for every model data bar that needs one and is not in
/// `linked`, inside the retained x14 container when there is one, and adds
/// its id to `linked`. A data bar
/// `is_x14_only_rule` places in the x14 records is a standalone rule of its
/// own and gets no linked payload.
Expected<void, Error> add_x14_data_bars(std::vector<std::uint8_t>& records,
                                        const std::vector<cf::ConditionalFormat>& formats,
                                        std::unordered_set<std::string>& linked, std::string_view own_sheet,
                                        const FeatureFormulaWriteContext& ctx);

/// True for an icon-set rule with per-level custom icons. Such a rule has no
/// legacy record form: it is written as a standalone x14 rule
/// (BrtBeginCFRule14 with iPri > 0) and never as a BrtBeginCFRule.
bool is_x14_icon_set_rule(const cf::CFRule& rule);

/// True for a rule written only as a standalone x14 rule: a custom icon set,
/// or a rule with formula slots (or none, as top10 / aboveAverage /
/// uniqueness) whose formulas name a sheet
/// other than `own_sheet` (spellings resolved among `sheet_list`, see
/// `parser::references_other_sheet`), or a colour scale, data bar or icon
/// set with a threshold doing so. Any other visual rule stays a legacy record.
bool is_x14_only_rule(const cf::CFRule& rule, std::string_view own_sheet,
                      const std::vector<std::string>* sheet_list = nullptr);

/// `is_x14_only_rule` for a colour scale, data bar or icon set.
bool is_x14_visual_rule(const cf::CFRule& rule, std::string_view own_sheet,
                        const std::vector<std::string>* sheet_list = nullptr);

/// Stores in `out`, in record order, every priority held by a record of the
/// retained sheet tail that a save writes back as stored: a legacy rule of a
/// block `decode_cf_block` refused, or a standalone x14 rule (iPri > 0) that
/// `reconcile_x14_rules` neither rewrites from the sheet's rules nor drops as a
/// removed adopted rule. False, with `out` untouched, when a rule's priority cannot be located.
bool retained_cf_priorities(const Workbook& wb, std::size_t sheet_index, std::vector<std::int64_t>* out);

/// The largest of `retained_cf_priorities`; zero when none is positive.
bool retained_cf_priority_max(const Workbook& wb, std::size_t sheet_index, std::int64_t* out_max);

/// Replaces each priority `retained_cf_priorities` reads, and that of any
/// adopted x14 rule the save drops, by `map` of it; one `map` leaves equal is
/// kept as stored. `map` must be defined on every value. False, with the sheet
/// unchanged, when a priority cannot be located or a changed one falls outside
/// 1..INT32_MAX.
bool remap_retained_cf_priorities(Workbook& wb, std::size_t sheet_index, FunctionRef<std::int64_t(std::int64_t)> map);

/// Adds the id of every BrtBeginCFRule14 of `records` that ends with a GUID
/// and fGuid = 1 to `ids`.
void collect_x14_rule_ids(const std::vector<std::uint8_t>& records, std::unordered_set<std::string>& ids);

/// Moves every standalone x14 rule (iPri > 0) of the retained tail `records`
/// the model can hold into `formats`. A colour scale, data bar or icon set
/// joins a block with the same ranges and its records are dropped, along
/// with a block or container left empty; a custom icon set also merges into
/// its legacy shadow. Any other rule comes in as
/// one new block per x14 block, as the .xlsx reader adds
/// them; its records stay retained, so the sheet references of the tail keep
/// their table, and `reconcile_x14_rules` rewrites them from the model. A
/// rule holding anything outside the supported shape stays retained.
void take_x14_rules(std::vector<std::uint8_t>& records, const FeatureFormulaReadContext& ctx,
                    std::vector<cf::ConditionalFormat>& formats);

/// True when the retained sheet tail `tail` holds a conditional-format rule
/// `formats` does not: a legacy block `decode_cf_block` refused, or an x14
/// rule whose id names no rule of `formats`. Also true for a tail whose
/// records do not frame.
bool tail_holds_unmodelled_cf(const XlsbSheetTail& tail, const std::vector<cf::ConditionalFormat>& formats);

/// Rewrites, in place, every retained standalone formula rule of `records`
/// from the model rule with its id and its block's ranges, keeping Excel's dxf copy while the dxf is
/// unchanged, and adds that rule of `formats` to `linked`. A rule of an id the model holds over other
/// ranges only is dropped, as is one gone from the model that
/// `take_x14_rules` could adopt (decoded against the source
/// `extern_sheets`); one it could not adopt stays verbatim. A block or
/// container left empty goes. Fails for a formula the records cannot carry.
Expected<void, Error> reconcile_x14_rules(std::vector<std::uint8_t>& records,
                                          const std::vector<cf::ConditionalFormat>& formats,
                                          const FeatureFormulaWriteContext& ctx, std::string_view own_sheet,
                                          const std::vector<XlsbExternSheetEntry>& extern_sheets,
                                          std::unordered_set<const cf::CFRule*>& linked);

/// Adds every `is_x14_only_rule` rule of `formats` not in `linked` to the
/// tail slot `records`: visual rules one x14 block per model block, any
/// other rule one x14 block each, keeping its priority, ahead of the blocks
/// of a retained x14 container. A rule without an id gets
/// `cf::x14_rule_id(sheet_index, priority, ...)` for the write only, distinct
/// from every model id and every id in `retained_ids`. Fails
/// for a threshold, icon or formula the records cannot carry, or a level
/// count that does not match the set.
Expected<void, Error> add_x14_rules(std::vector<std::uint8_t>& records,
                                    const std::vector<cf::ConditionalFormat>& formats,
                                    const FeatureFormulaWriteContext& ctx, std::string_view own_sheet,
                                    std::size_t sheet_index, const std::unordered_set<const cf::CFRule*>& linked,
                                    const std::unordered_set<std::string>& retained_ids);

/// Emits `view` as one framed block, leaving out the rules
/// `is_x14_only_rule` places in the x14 records. A data bar's legacy record
/// carries its lengths, 10/90 for 0/100, as Excel does. A rule links to its x14
/// payload (BrtCFRuleExt) only when its id is in `linked` or in `payload_ids`
/// (see `collect_x14_rule_ids`). Fails on a rule the
/// records cannot carry (a formula the Ptg codec refuses, an x14 link id that
/// is not a GUID, a malformed number threshold).
Expected<void, Error> emit_cf_block(std::vector<std::uint8_t>& dst, const CfBlockView& view,
                                    const FeatureFormulaWriteContext& ctx,
                                    const std::unordered_set<std::string>& linked,
                                    const std::unordered_set<std::string>& payload_ids, std::string_view own_sheet);

/// The `<extLst>` content of `formats` the records have no place for, which the save reports as deferred
/// `conditional_format_extensions`: each block's own list, and each rule's list beyond the single x14 link.
std::size_t unwritten_cf_extensions(const std::vector<cf::ConditionalFormat>& formats);

/// The rule attributes of `formats` no record has a field for, which the save reports as deferred
/// `conditional_format_attributes`: an icon set's `percent="0"`.
std::size_t unwritten_cf_attributes(const std::vector<cf::ConditionalFormat>& formats);

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_CF_RECORDS_H_
