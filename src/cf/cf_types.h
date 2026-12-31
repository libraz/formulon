//
// Conditional-format data-model primitives shared by the workbook layer,
// the OOXML reader/writer, and the CF evaluator.
//
// This header is intentionally type-only: no behaviour, no allocation
// strategy, no evaluator hooks. Subsequent PRs build the evaluator,
// reader/writer, and sheet integration on top of these structures.

#ifndef FORMULON_CF_CF_TYPES_H_
#define FORMULON_CF_CF_TYPES_H_

#include <algorithm>
#include <array>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "cell.h"
#include "merge_range.h"
#include "styles.h"
#include "utils/a1_ref.h"
#include "utils/runtime_id.h"

namespace formulon::cf {

/// One of the seventeen `<cfRule>` types defined by ECMA-376
/// (`type` attribute on `<cfRule>`).
enum class RuleType : std::uint8_t {
  Expression = 0,
  CellIs = 1,
  ColorScale = 2,
  DataBar = 3,
  IconSet = 4,
  Top10 = 5,
  AboveAverage = 6,
  ContainsText = 7,
  NotContainsText = 8,
  BeginsWith = 9,
  EndsWith = 10,
  ContainsBlanks = 11,
  NotContainsBlanks = 12,
  ContainsErrors = 13,
  NotContainsErrors = 14,
  TimePeriod = 15,
  DuplicateValues = 16,
  UniqueValues = 17,
};

/// Comparison operator carried by `cellIs` rules.
enum class CellIsOperator : std::uint8_t {
  LessThan = 0,
  LessThanOrEqual = 1,
  Equal = 2,
  NotEqual = 3,
  GreaterThanOrEqual = 4,
  GreaterThan = 5,
  Between = 6,
  NotBetween = 7,
};

/// `<cfvo>` (conditional format value object) `type` attribute.
enum class CfvoType : std::uint8_t {
  Number = 0,
  Percent = 1,
  Percentile = 2,
  Min = 3,
  Max = 4,
  Formula = 5,
  AutoMin = 6,
  AutoMax = 7,
};

/// `<dataBar>` axis-position attribute (Excel 2010+ extension).
enum class DataBarAxisPosition : std::uint8_t {
  Automatic = 0,
  Middle = 1,
  None = 2,
};

/// `<x14:dataBar>` `direction` attribute: which edge the bar grows from.
/// `Context` follows the sheet's reading direction.
enum class DataBarDirection : std::uint8_t {
  Context = 0,
  LeftToRight = 1,
  RightToLeft = 2,
};

/// Built-in icon set. Names follow ECMA-376 / OOXML (`iconSet` element
/// `iconSet` attribute); `Three_Stars` .. `Five_Boxes` exist only as x14
/// (`x14:iconSet`), which is where Excel saves a rule drawing them.
enum class IconSetName : std::uint8_t {
  Three_Arrows = 0,
  Three_ArrowsGray = 1,
  Three_Flags = 2,
  Three_TrafficLights1 = 3,
  Three_TrafficLights2 = 4,
  Three_Signs = 5,
  Three_Symbols = 6,
  Three_Symbols2 = 7,
  Four_Arrows = 8,
  Four_ArrowsGray = 9,
  Four_RedToBlack = 10,
  Four_Rating = 11,
  Four_TrafficLights = 12,
  Five_Arrows = 13,
  Five_ArrowsGray = 14,
  Five_Rating = 15,
  Five_Quarters = 16,
  Three_Stars = 17,
  Three_Triangles = 18,
  Five_Boxes = 19,
};

/// OOXML `ST_IconSetType` and x14 `ST_IconSetType` spellings, indexed by `IconSetName`.
inline constexpr std::array<std::string_view, 20> kIconSetNames = {
    "3Arrows",     "3ArrowsGray", "3Flags",      "3TrafficLights1", "3TrafficLights2", "3Signs",         "3Symbols",
    "3Symbols2",   "4Arrows",     "4ArrowsGray", "4RedToBlack",     "4Rating",         "4TrafficLights", "5Arrows",
    "5ArrowsGray", "5Rating",     "5Quarters",   "3Stars",          "3Triangles",      "5Boxes"};

/// The leading `kIconSetNames` entries ECMA-376 `ST_IconSetType` spells; the rest are x14-only.
inline constexpr std::size_t kEcmaIconSetCount = static_cast<std::size_t>(IconSetName::Three_Stars);

/// Whether `name` exists only as an x14 icon set, outside the ECMA-376 `ST_IconSetType`.
constexpr bool is_x14_icon_set(IconSetName name) noexcept {
  return static_cast<std::size_t>(name) >= kEcmaIconSetCount;
}

/// Icons drawn by `name`; its rule carries `icon_count(name) - 1` thresholds.
constexpr std::size_t icon_count(IconSetName name) noexcept {
  constexpr std::uint8_t kCounts[] = {3, 3, 3, 3, 3, 3, 3, 3, 4, 4, 4, 4, 4, 5, 5, 5, 5, 3, 3, 5};
  static_assert(sizeof(kCounts) == kIconSetNames.size(), "one count per icon set");
  return kCounts[static_cast<std::size_t>(name)];
}

/// Number of icons in the `x14:cfIcon` icon set spelled `name`: every
/// `IconSetName` and `NoIcons` (one slot, id 0). 0 for any other spelling.
constexpr std::size_t cf_icon_set_icon_count(std::string_view name) noexcept {
  for (std::size_t i = 0; i < kIconSetNames.size(); ++i) {
    if (kIconSetNames[i] == name) {
      return icon_count(static_cast<IconSetName>(i));
    }
  }
  return name == "NoIcons" ? 1U : 0U;
}

/// `<cfRule type="timePeriod">` value bucket.
enum class TimePeriod : std::uint8_t {
  Today = 0,
  Yesterday = 1,
  Tomorrow = 2,
  Last7Days = 3,
  ThisWeek = 4,
  LastWeek = 5,
  NextWeek = 6,
  ThisMonth = 7,
  LastMonth = 8,
  NextMonth = 9,
};

/// RGBA colour of a CF element. Channels are 0-255 (sRGB), alpha opaque (255)
/// unless explicitly set. `spec` keeps a theme / indexed / auto colour as
/// written (`kNone` and `kRgb` mean the channels are the literal colour); for
/// those kinds the channels are only a black placeholder and the effective
/// colour is resolved at evaluation time against the workbook's theme and
/// palette, so theme edits are reflected.
struct Color {
  std::uint8_t r = 0;
  std::uint8_t g = 0;
  std::uint8_t b = 0;
  std::uint8_t a = 255;
  ColorSpec spec{};

  /// True when the colour must be resolved through `resolve_color`.
  bool is_symbolic() const noexcept {
    return spec.kind == ColorSpec::Kind::kTheme || spec.kind == ColorSpec::Kind::kIndexed ||
           spec.kind == ColorSpec::Kind::kAuto;
  }

  friend bool operator==(const Color& x, const Color& y) noexcept {
    return x.r == y.r && x.g == y.g && x.b == y.b && x.a == y.a && x.spec.kind == y.spec.kind &&
           x.spec.theme == y.spec.theme && x.spec.tint == y.spec.tint && x.spec.indexed == y.spec.indexed;
  }
  friend bool operator!=(const Color& x, const Color& y) noexcept { return !(x == y); }
};

/// Excel grid extent, mirrored from `Sheet::kMaxRows` / `Sheet::kMaxCols`
/// so `CFCellRange` can classify whole-column / whole-row ranges without a
/// heavy `sheet.h` include here. A `static_assert` in `cf_helpers.cpp`
/// keeps these in sync with the canonical `Sheet` constants.
inline constexpr std::uint32_t kCfMaxRows = a1::kMaxRows;
inline constexpr std::uint32_t kCfMaxCols = a1::kMaxCols;

/// Inclusive cell-range expressed as two `CellAddress` corners. `first`
/// is the top-left, `last` is the bottom-right; single-cell ranges have
/// `first == last`. `sqref` lists are `std::vector<CFCellRange>`; the
/// OOXML reader splits whitespace-separated A1 tokens into one entry
/// each.
///
/// Whole-column (`A:A`, `A:C`) and whole-row (`1:1`, `1:3`) sqref tokens are
/// stored at their full logical extent — a whole column covers every row
/// (0..kCfMaxRows-1), a whole row every column (0..kCfMaxCols-1) — so
/// membership tests work unchanged. `is_full_col()` / `is_full_row()`
/// recover the classification from that extent (matching Excel, which
/// treats `A:A` and `A1:A1048576` as identical); range-aware evaluation
/// clamps the unbounded axis to the sheet's used range, and the writer
/// spells them by their corners in both the legacy attribute and x14
/// `xm:sqref`, as Excel saves them. This keeps the struct layout
/// (and its C-ABI mirror `fm_cell_rect_t`) unchanged.
struct CFCellRange {
  CellAddress first{};
  CellAddress last{};

  /// True when the range spans every row of its column span (`A:A`, `A:C`).
  bool is_full_col() const noexcept { return a1::spans_all_rows(first.row, last.row); }
  /// True when the range spans every column of its row span (`1:1`, `1:3`).
  bool is_full_row() const noexcept { return a1::spans_all_cols(first.col, last.col); }

  friend bool operator==(CFCellRange a, CFCellRange b) noexcept { return a.first == b.first && a.last == b.last; }
  friend bool operator!=(CFCellRange a, CFCellRange b) noexcept { return !(a == b); }
};

/// `range` as the rectangle type shared with merges and filters.
inline MergeRange merge_range_of(CFCellRange range) noexcept {
  return MergeRange{range.first.row, range.first.col, range.last.row, range.last.col};
}

/// Each range of `sqref` as a `MergeRange`, in order.
inline std::vector<MergeRange> merge_ranges_of(const std::vector<CFCellRange>& sqref) {
  std::vector<MergeRange> out;
  out.reserve(sqref.size());
  for (const CFCellRange& range : sqref) {
    out.push_back(merge_range_of(range));
  }
  return out;
}

/// `ranges` as an sqref list, in order.
inline std::vector<CFCellRange> sqref_of(const std::vector<MergeRange>& ranges) {
  std::vector<CFCellRange> out;
  out.reserve(ranges.size());
  for (const MergeRange& r : ranges) {
    out.push_back(CFCellRange{CellAddress{r.first_row, r.first_col}, CellAddress{r.last_row, r.last_col}});
  }
  return out;
}

/// Top-left corner of the bounding box of `sqref` (min row, min column over
/// every range) -- the cell Excel anchors a rule's relative formulas at. It
/// need not lie inside any range. An empty `sqref` yields A1.
inline CellAddress sqref_anchor(const std::vector<CFCellRange>& sqref) noexcept {
  if (sqref.empty()) {
    return CellAddress{0, 0};
  }
  CellAddress anchor = sqref.front().first;
  for (const CFCellRange& range : sqref) {
    if (range.first.row < anchor.row) {
      anchor.row = range.first.row;
    }
    if (range.first.col < anchor.col) {
      anchor.col = range.first.col;
    }
  }
  return anchor;
}

/// Which ranges a join pass unites: stacked ones over the same columns
/// (`kDown`) or side-by-side ones over the same rows (`kAcross`).
enum class JoinDirection { kDown, kAcross };

/// Repeatedly replaces two ranges that overlap or touch in `direction` over
/// the same span by their union, at the earlier range's position. True when
/// anything joined.
inline bool join_same_span_ranges(std::vector<CFCellRange>& ranges, JoinDirection direction) {
  bool any = false;
  bool joined = true;
  while (joined) {
    joined = false;
    for (std::size_t i = 0; i < ranges.size() && !joined; ++i) {
      for (std::size_t j = i + 1U; j < ranges.size() && !joined; ++j) {
        const CFCellRange& a = ranges[i];
        const CFCellRange& b = ranges[j];
        const bool joins = direction == JoinDirection::kDown
                               ? a.first.col == b.first.col && a.last.col == b.last.col &&
                                     a.first.row <= b.last.row + 1U && b.first.row <= a.last.row + 1U
                               : a.first.row == b.first.row && a.last.row == b.last.row &&
                                     a.first.col <= b.last.col + 1U && b.first.col <= a.last.col + 1U;
        if (joins) {
          ranges[i] = CFCellRange{{std::min(a.first.row, b.first.row), std::min(a.first.col, b.first.col)},
                                  {std::max(a.last.row, b.last.row), std::max(a.last.col, b.last.col)}};
          ranges.erase(ranges.begin() + static_cast<std::ptrdiff_t>(j));
          joined = true;
          any = true;
        }
      }
    }
  }
  return any;
}

/// The pieces Excel saves for a block's sqref: a downward join pass, then an
/// across one, repeated until the across pass joins nothing.
inline void join_cover_ranges(std::vector<CFCellRange>& ranges) {
  do {
    join_same_span_ranges(ranges, JoinDirection::kDown);
  } while (join_same_span_ranges(ranges, JoinDirection::kAcross));
}

/// Swaps the first two ranges when the first is a single cell.
inline void trade_single_cell_lead(std::vector<CFCellRange>& ranges) {
  if (ranges.size() >= 2U && ranges[0].first.row == ranges[0].last.row && ranges[0].first.col == ranges[0].last.col) {
    std::swap(ranges[0], ranges[1]);
  }
}

/// One `<cfvo>` entry — a threshold as a number / percent / percentile or
/// a formula, evaluated with the rule's sqref top-left as the reference cell.
struct CfValueObject {
  CfvoType type = CfvoType::Number;
  /// Source representation. For `Number`/`Percent`/`Percentile` this is a
  /// decimal literal (`"50"`, `"75.5"`) or a formula (see
  /// `cfvo_holds_formula`); for `Formula` it is a formula. Formulas are
  /// held without the leading `=`. `Min`/`Max`/`AutoMin`/`AutoMax` ignore
  /// this field.
  std::string value;
  /// `gte` controls the boundary comparison used by `iconSet` bucketing
  /// (`true` => `>=`; `false` => `>`). `colorScale` rules ignore this.
  bool gte = true;
};

/// `<colorScale>` sub-element of a `cfRule`. Two-stop scales use 2
/// thresholds + 2 colours; three-stop scales use 3 of each. Lengths must
/// match in any valid CF set.
struct ColorScaleSpec {
  std::vector<CfValueObject> thresholds;
  std::vector<Color> colors;
};

/// Excel's default `minLength` / `maxLength` of a data bar, as 0-100 percent.
inline constexpr std::uint8_t kDefaultDataBarMinLengthPct = 10;
inline constexpr std::uint8_t kDefaultDataBarMaxLengthPct = 90;

/// `<dataBar>` sub-element of a `cfRule`.
struct DataBarSpec {
  CfValueObject min{};
  CfValueObject max{};
  Color fill{};
  std::optional<Color> border;
  /// The colour negative bars state for themselves, which can equal `fill`; empty when they share `fill`.
  std::optional<Color> negative_fill;
  std::optional<Color> negative_border;
  /// The file asks for a negative border of its own on a bar without a border: it has no colour, and only `.xlsb`
  /// keeps the request.
  bool borderless_negative_border = false;
  DataBarAxisPosition axis_position = DataBarAxisPosition::Automatic;
  DataBarDirection direction = DataBarDirection::Context;
  Color axis_color{0, 0, 0, 255};
  bool gradient = true;
  bool show_value = true;
  /// `minLength` / `maxLength` from OOXML, expressed as 0-100 percent.
  std::uint8_t min_length_pct = kDefaultDataBarMinLengthPct;
  std::uint8_t max_length_pct = kDefaultDataBarMaxLengthPct;
};

/// One `<x14:cfIcon>`: the icon drawn for one level of a custom icon set.
struct CfIcon {
  /// `ST_IconSetType` spelling of the set the icon is taken from, including
  /// the x14-only sets (`3Triangles`, `3Stars`, `5Boxes`) and `NoIcons`,
  /// which draws nothing for the level.
  std::string icon_set;
  /// Zero-based position of the icon within `icon_set`; 0 for `NoIcons`.
  std::int32_t icon_id = 0;
};

/// `<iconSet>` sub-element of a `cfRule`.
struct IconSetSpec {
  IconSetName name = IconSetName::Three_Arrows;
  /// Lower bound of the lowest icon's bucket (the first `<cfvo>`). A cell
  /// below it gets no icon at all (for number, formula
  /// and percent floors); the usual `percent 0` floor admits every value.
  CfValueObject floor{CfvoType::Percent, "0", true};
  /// The N-1 boundaries between the buckets of an N-icon set. For example,
  /// the default `Three_Arrows` set carries two thresholds (33% / 67%).
  std::vector<CfValueObject> thresholds;
  bool reverse = false;
  bool show_value = true;
  /// `percent` attribute on `<iconSet>`, carried **round-trip only**: it
  /// is read, exposed, and re-emitted verbatim, and never consulted by
  /// evaluation. Each `<cfvo>` names its own `CfvoType`, and that type is
  /// the authoritative interpretation of the threshold — a `Number` cfvo
  /// stays a plain number under `percent=1` and a `Percent` cfvo stays a
  /// percentage under `percent=0`. Setting this field therefore changes
  /// the saved XML but not `resolve_icon_set()`'s bucketing; to change
  /// the interpretation, change the cfvo types. Same contract as
  /// `PivotField::passthrough_attrs`.
  bool percent = true;
  /// Per-level icon overrides of a custom icon set (x14 `cfIcon`), one per
  /// icon of the set; empty when the set draws its own icons. Round-trip and
  /// authoring only: evaluation still resolves the bucket against `name`.
  std::vector<CfIcon> custom_icons;
};

/// One `<cfRule>` definition. Matches the union of all rule types: the
/// engaged optional fields are determined by `type`. For example,
/// `cellIs` rules carry `op` and `formula1` (+ `formula2` for `Between`/
/// `NotBetween`); `colorScale` rules carry `color_scale`; etc.
struct CFRule {
  /// Stable identifier linking this rule to its richer `<x14:cfRule>`
  /// counterpart in the worksheet-level `<extLst>` overlay, which is
  /// where the settings the legacy schema has no attribute for live.
  ///
  /// In the file the link is a nested
  /// `<extLst><ext><x14:id>{GUID}</x14:id>` inside the `<cfRule>`, not an
  /// attribute on it: `CT_CfRule` has no `id` attribute, and Excel
  /// discards the attribute spelling on re-save. Empty for rules with no
  /// x14 counterpart, which is every rule in a pre-2010 file.
  std::string id;
  /// Session identity of a rule with no `id`, never saved and never read by a writer; assigned by
  /// `Workbook::cf_rule_runtime_id` (see `utils/runtime_id.h`).
  mutable RuntimeId runtime_id;
  RuleType type = RuleType::Expression;
  /// Workbook-global priority. Smaller numbers evaluate first.
  std::int32_t priority = 1;
  /// `stopIfTrue` attribute. When `true`, a successful match prevents
  /// later (higher-priority-number) rules from being evaluated for the
  /// same cell, even across sibling `<conditionalFormatting>` blocks.
  bool stop_if_true = false;
  /// Index into `styles.dxfs` populated by the OOXML reader. `nullopt`
  /// for visual rule types (colorScale / dataBar / iconSet) that
  /// describe their own rendering.
  std::optional<std::uint32_t> dxf_id;

  /// Primary formula source. Always present for `expression` and
  /// `cellIs`; optional for `containsText`/`beginsWith`/`endsWith`/
  /// `top10`/`aboveAverage` (Excel emits a derived formula but the
  /// canonical decision is on `op` + side-channel fields).
  std::optional<std::string> formula1;
  /// Secondary formula (Between / NotBetween).
  std::optional<std::string> formula2;
  /// Comparison operator for `cellIs` rules.
  std::optional<CellIsOperator> op;

  /// Visual-rule payloads. Engaged at most one at a time, matching the
  /// rule `type`.
  std::optional<ColorScaleSpec> color_scale;
  std::optional<DataBarSpec> data_bar;
  std::optional<IconSetSpec> icon_set;

  /// `top10` payload: rank, percent flag, bottom flag.
  std::optional<std::int32_t> rank;
  bool percent = false;
  bool bottom = false;

  /// `aboveAverage` payload.
  bool above_average = true;
  bool equal_average = false;
  std::optional<double> std_dev;

  /// `containsText`/`beginsWith`/`endsWith`/`notContainsText` literal.
  std::optional<std::string> text;

  /// `timePeriod` bucket.
  std::optional<TimePeriod> time_period;

  /// Verbatim, unparsed `<extLst>...</extLst>` XML captured from this
  /// rule's own `<cfRule>` element (`CT_CfRule`'s schema-trailing
  /// `extLst?`). Typically carries a 2010+ `<x14:id>` cross-reference to
  /// a richer `<x14:cfRule>` counterpart, or other forward-compat
  /// extension content this engine does not model. Round-tripped
  /// byte-for-byte by the writer; never interpreted. `nullopt` when the
  /// rule has no `<extLst>` child.
  std::optional<std::string> ext_lst_raw;
};

/// One `<conditionalFormatting>` block — the sqref union plus its rule
/// list. `pivot_scope` mirrors the OOXML attribute (rules attached to a
/// pivot table area rather than free-standing cells).
struct ConditionalFormat {
  std::vector<CFCellRange> sqref;
  std::vector<CFRule> rules;
  bool pivot_scope = false;

  /// Verbatim, unparsed `<extLst>...</extLst>` XML captured from this
  /// block's own `<conditionalFormatting>` element (`CT_ConditionalFormatting`'s
  /// schema-trailing `extLst?`, a sibling of the block's `<cfRule>`
  /// children — distinct from each rule's own `CFRule::ext_lst_raw`).
  /// Round-tripped byte-for-byte by the writer; never interpreted.
  /// `nullopt` when the block has no `<extLst>` child.
  std::optional<std::string> ext_lst_raw;
};

}  // namespace formulon::cf

#endif  // FORMULON_CF_CF_TYPES_H_
