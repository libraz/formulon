//
// Styles model: the flat in-memory `StylesTable` carrying every record kind
// the engine needs to round-trip a workbook: fonts, fills, borders, custom
// number-format strings, and the per-cell xf table that ties them together.
//
// Number-format strings are interned in a single `std::vector<std::string>`
// owned by `StylesTable`; `NumFmtRecord` carries only an integer index
// into that vector. The 164 built-in Excel format ids (0..163) are
// resolved through `builtin_num_fmt(id)` and never appear in
// `num_fmt_strings`.

#ifndef FORMULON_STYLES_H_
#define FORMULON_STYLES_H_

#include <array>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "excel_profile.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {

/// Original specification of an OOXML `<color>` element, preserved so a
/// theme / indexed / auto colour survives a read-modify-write cycle instead
/// of collapsing to RGB. When `kind != kNone`, this selector is authoritative
/// for writing; the parallel `*_argb` field on the owning record is not an
/// Excel-rendered colour for theme, indexed, or auto selectors. It is a
/// literal RGB value for `kRgb`, or a compatibility fallback for the other
/// selectors. With `kNone`, the writer emits the sibling `*_argb` as `rgb`.
struct ColorSpec {
  /// How the source `<color>` element expressed its value.
  enum class Kind : std::uint8_t {
    kNone = 0,  ///< No `<color>` element, or none of the recognised attributes.
    kRgb,       ///< `rgb="AARRGGBB"` (or 6-hex `RRGGBB`).
    kTheme,     ///< `theme="N"`.
    kIndexed,   ///< `indexed="N"` legacy palette index.
    kAuto,      ///< `auto="1"` system foreground / background.
  };
  Kind kind = Kind::kNone;
  std::uint32_t rgb = 0;      ///< AARRGGBB when `kind == kRgb`.
  std::uint32_t theme = 0;    ///< Theme index when `kind == kTheme`.
  double tint = 0.0;          ///< Tint (-1..1) of any kind; resolution applies it except to auto and indexed 64.
  std::uint32_t indexed = 0;  ///< Palette index when `kind == kIndexed`.
};

/// A spreadsheet colour's tint is a signed 16-bit fraction of this scale.
inline constexpr double kTintScale = 32767.0;

/// A spreadsheet colour's tint as Excel holds it: truncated toward zero to a
/// multiple of 1/32767. A tint too large to scale is kept as read. Chart and
/// shape colours keep their own precision.
inline double quantize_tint(double tint) {
  const double scaled = std::trunc(tint * kTintScale);
  return std::isfinite(scaled) ? scaled / kTintScale : tint;
}

/// One `<font>` entry inside `<fonts>`.
///
/// `name` is intentionally a `std::string` because the font-name domain
/// is open-set (system fonts, custom fonts, locale-specific variants);
/// the per-record overhead is acceptable. `color_argb` carries the raw
/// AARRGGBB packed colour. The sentinel `0xFF000000U` is preserved
/// verbatim and treated as "automatic" by the consumer. `color` preserves
/// the original `<color>` specification for round-tripping. `color_argb` is
/// literal RGB when `color.kind == kRgb`, and otherwise only a compatibility
/// fallback; it is not a resolved theme/indexed/auto render colour.
struct FontRecord {
  std::string name;
  double size = 11.0;
  /// False only for a parsed `<font>` with no `<sz>`: a differential font
  /// without one leaves the size unchanged. The fonts table always writes one.
  bool has_size = true;
  /// Presence bits preserve an explicit `val="0"` in differential fonts,
  /// where absence means "leave the source formatting unchanged".
  bool has_bold = false;
  bool bold = false;
  bool has_italic = false;
  bool italic = false;
  bool has_strike = false;
  bool strike = false;
  /// `<outline>`, `<shadow>`, `<condense>` and `<extend>` toggles, with the
  /// same presence rule as `has_bold` / `bold`.
  bool has_outline = false;
  bool outline = false;
  bool has_shadow = false;
  bool shadow = false;
  bool has_condense = false;
  bool condense = false;
  bool has_extend = false;
  bool extend = false;
  /// 0=none, 1=single, 2=double, 3=singleAccounting, 4=doubleAccounting.
  /// `has_underline` keeps an explicit `<u val="none"/>`, which a
  /// differential or run font writes to turn the underline off.
  bool has_underline = false;
  std::uint8_t underline = 0;
  /// `<vertAlign>` run: 0=baseline, 1=superscript, 2=subscript.
  /// `has_vert_align` keeps an explicit baseline the same way.
  bool has_vert_align = false;
  std::uint8_t vert_align = 0;
  /// `<family>` font-family class (0..5). `has_family` distinguishes an
  /// explicit `<family val="0"/>` from an absent element.
  bool has_family = false;
  std::uint8_t family = 0;
  /// `<charset>` codepage id (e.g. 128 = Shift_JIS, relevant to ja-JP
  /// font substitution). `has_charset` distinguishes an explicit value
  /// from an absent element.
  bool has_charset = false;
  std::uint8_t charset = 0;
  /// `<scheme>` theme-font link: 0=absent, 1=major, 2=minor. A ja-JP
  /// workbook's Normal font carries `scheme="minor"`, which is what makes
  /// Excel show it as the body font and re-resolve it when the theme
  /// changes; dropping the element rewrites the font as a literal name.
  /// The ordinals match XLSB `BrtFont`'s `bFontScheme`, so the binary and
  /// XML paths share this field without a mapping table.
  std::uint8_t scheme = 0;
  std::uint32_t color_argb = 0xFF000000U;
  ColorSpec color;
};

/// One `<stop>` of a `<gradientFill>`: a colour at a position in 0..1.
struct GradientStop {
  double position = 0.0;
  /// Literal RGB for `color.kind == kRgb`, a compatibility fallback otherwise.
  std::uint32_t argb = 0;
  ColorSpec color;
};

/// A `<gradientFill>`. `left` / `right` / `top` / `bottom` locate a path
/// gradient's focus (0..1); `degree` is a linear gradient's angle.
struct GradientFill {
  bool path = false;  ///< `type="path"`; false is the default `linear`.
  double degree = 0.0;
  double left = 0.0;
  double right = 0.0;
  double top = 0.0;
  double bottom = 0.0;
  std::vector<GradientStop> stops;
};

/// Most stops a `<gradientFill>` holds; a styles part or entry past it is refused.
// @limit: engine
inline constexpr std::size_t kMaxGradientStops = 1024U;

/// One `<fill>` entry inside `<fills>`.
///
/// `pattern` is the OOXML pattern index. `0=none`, `1=solid`,
/// `2..18` = the standard pattern set. `fg_argb` / `bg_argb` are literal
/// RGB values for RGB selectors or compatibility fallbacks otherwise.
/// When `has_gradient` is set the fill is a `<gradientFill>` described by
/// `gradient`, and the pattern fields are unused.
struct FillRecord {
  std::uint8_t pattern = 0;
  /// False for a `<patternFill>` without `patternType`, the form Excel writes
  /// for a dxf fill that sets only colours (in `.xlsb`, a dxf without the
  /// fill-pattern property). The writers then leave the pattern out.
  bool pattern_stated = true;
  std::uint32_t fg_argb = 0;
  std::uint32_t bg_argb = 0;
  /// Original `<fgColor>` / `<bgColor>` specifications, preserved for
  /// round-tripping. The `*_argb` fields are literal RGB for `kind == kRgb`
  /// and compatibility fallbacks otherwise, not resolved render colours.
  ColorSpec fg;
  ColorSpec bg;
  bool has_gradient = false;
  GradientFill gradient;
};

/// One side of a `<border>` (left/right/top/bottom/diagonal).
struct BorderSide {
  /// 0=none, 1=thin, 2=medium, 3=dashed, ..., 13=slantDashDot
  /// (OOXML border style ordinal).
  std::uint8_t style = 0;
  std::uint32_t color_argb = 0;
  /// Original `<color>` specification, preserved for round-tripping.
  /// `color_argb` is literal RGB for `kind == kRgb` and a compatibility
  /// fallback otherwise, not a resolved theme/indexed/auto colour.
  ColorSpec color;
  /// False only for a side a parsed `<border>` leaves out: a differential border without one leaves that edge
  /// unchanged. The `<borders>` list always writes all five.
  bool present = true;
};

/// One `<border>` entry inside `<borders>`.
struct BorderRecord {
  BorderSide left;
  BorderSide right;
  BorderSide top;
  BorderSide bottom;
  BorderSide diagonal;
  /// Presence bits keep a stated `diagonalUp="0"` / `diagonalDown="0"`, as FontRecord's do for its toggles.
  bool has_diagonal_up = false;
  bool diagonal_up = false;
  bool has_diagonal_down = false;
  bool diagonal_down = false;
  /// Attributes not represented by the model (`outline`, ...) retained as
  /// escaped ` name="value"` pairs.
  std::string extra_attrs;
  /// `<vertical>` / `<horizontal>` and any later children, retained verbatim
  /// after `<diagonal>`.
  std::string trailing_children_xml;
  /// `<start>` / `<end>`, which lead the sequence, retained verbatim before
  /// `<left>`.
  std::string leading_children_xml;
};

/// A `NumFmtRecord` string index that names no string.
inline constexpr std::uint32_t kNoNumFmtString = 0xFFFFFFFFU;

/// One `<numFmt>` entry inside `<numFmts>`. The format string itself is
/// stored once in `StylesTable::num_fmt_strings`; this record only
/// carries the id and indexes into that vector.
struct NumFmtRecord {
  std::uint16_t id = 0;
  /// The code that renders and saves (`"¥"0`).
  std::uint32_t format_string_index = 0;
  /// Read from a file. Excel renumbers and folds such a record when it loads
  /// the file, so a save rewrites it; a custom the API adds is renumbered
  /// after them, and a built-in id the API adds keeps its id.
  bool loaded = false;
  /// The code as entered through the API where entry read a currency sign as
  /// the locale currency (`$0` beside `"¥"0`); `kNoNumFmtString` otherwise.
  std::uint32_t entered_string_index = kNoNumFmtString;
  /// The entered (else rendering) code as Excel's NumberFormat spells it, where that drops a `\`
  /// (`num_fmt_spell_read_back`); `kNoNumFmtString` when it reads unchanged.
  std::uint32_t read_back_string_index = kNoNumFmtString;
};

/// Largest number-format id an `<xf>` can carry: the id is stored in 16 bits.
// @limit: format
inline constexpr std::uint32_t kMaxNumFmtId = 0xFFFFU;

/// Most custom number formats a workbook takes; Excel refuses a new code past it.
// @limit: excel
inline constexpr std::size_t kMaxCustomNumFmts = 206U;

/// One `<xf>` entry inside `<cellXfs>`. Indexes into the parallel
/// `fonts` / `fills` / `borders` vectors (`0` for the default record).
/// `num_fmt_id` references either a built-in (`0..163`) or a custom
/// entry registered in `num_fmts`.
struct CellXf {
  std::uint32_t font_index = 0;
  std::uint32_t fill_index = 0;
  std::uint32_t border_index = 0;
  std::uint16_t num_fmt_id = 0;
  /// Parent named-style record in `<cellStyleXfs>` for a `<cellXfs>` entry.
  std::uint32_t xf_id = 0;
  /// On a `<cellXfs>` entry, whether the group overrides the parent style's; on
  /// a `<cellStyleXfs>` entry, whether the named style includes the group.
  bool apply_number_format = false;
  bool apply_font = false;
  bool apply_fill = false;
  bool apply_border = false;
  bool apply_alignment = false;
  bool apply_protection = false;
  bool quote_prefix = false;
  /// 0=general, 1=left, 2=center, 3=right, 4=fill, 5=justify,
  /// 6=centerContinuous, 7=distributed.
  std::uint8_t horizontal_align = 0;
  /// 0=top, 1=center, 2=bottom (default), 3=justify, 4=distributed.
  std::uint8_t vertical_align = 2;
  bool wrap_text = false;
  /// OOXML `justifyLastLine`; retained verbatim so imports round-trip.
  bool justify_last_line = false;
  /// Whether the source `<xf>` carried an `<alignment>` child. This is
  /// separate from the effective alignment values because OOXML preserves
  /// an explicitly empty `<alignment/>` and explicit defaults such as
  /// `horizontal="general"` / `wrapText="0"`.
  bool has_alignment = false;
  /// Presence of the four alignment attributes whose schema defaults are
  /// indistinguishable from their effective values. These flags preserve an
  /// explicit default such as `horizontal="general"` or `wrapText="0"`.
  bool has_horizontal_align = false;
  bool has_vertical_align = false;
  bool has_wrap_text = false;
  bool has_justify_last_line = false;
  /// Optional OOXML alignment attributes. The `has_*` bits are required
  /// because the schema distinguishes an omitted attribute from an explicit
  /// zero / false value (for example `textRotation="0"` and
  /// `shrinkToFit="0"`).
  bool has_text_rotation = false;
  std::uint32_t text_rotation = 0;
  bool has_indent = false;
  std::uint32_t indent = 0;
  bool has_relative_indent = false;
  std::int32_t relative_indent = 0;
  bool has_shrink_to_fit = false;
  bool shrink_to_fit = false;
  bool has_reading_order = false;
  std::uint32_t reading_order = 0;
  /// Whether a `<protection>` child was present on the source `<xf>`.
  /// The OOXML schema default is `locked=true`, `hidden=false`; a common
  /// form ("protected sheet, a few input cells unlocked") sets
  /// `locked="0"` on those cells. Preserving the element verbatim keeps
  /// that form from collapsing back to all-locked on save. On write the
  /// `<protection>` element is emitted only when `has_protection` is set.
  bool has_protection = false;
  /// Presence of the two `<protection>` attributes, meaningful only with
  /// `has_protection`; an explicit `locked="1"` or `hidden="0"` is preserved
  /// this way. `locked` / `hidden` hold the schema default while the
  /// attribute is absent.
  bool has_locked = false;
  bool has_hidden = false;
  bool locked = true;
  bool hidden = false;
  /// Attributes not represented by the model (`pivotButton`, ...) retained
  /// as escaped ` name="value"` pairs.
  std::string extra_attrs;
  /// Children after `<protection>` (`extLst`), retained verbatim.
  std::string trailing_children_xml;
};

/// Returns the canonical alignment-child presence for an xf.
///
/// Callers that construct a `CellXf` directly may omit `has_alignment` while
/// still supplying a non-default alignment value. Treat those values as an
/// explicit alignment child so writer output and C-API deduplication agree
/// with records read from OOXML. An explicit `<alignment/>` is represented by
/// `has_alignment=true` even when every effective value is a schema default.
inline bool HasHorizontalAlign(const CellXf& xf) noexcept {
  return xf.has_horizontal_align || xf.horizontal_align != 0U;
}

inline bool HasVerticalAlign(const CellXf& xf) noexcept {
  return xf.has_vertical_align || xf.vertical_align != 2U;
}

inline bool HasWrapText(const CellXf& xf) noexcept {
  return xf.has_wrap_text || xf.wrap_text;
}

inline bool HasJustifyLastLine(const CellXf& xf) noexcept {
  return xf.has_justify_last_line || xf.justify_last_line;
}

inline bool HasAlignment(const CellXf& xf) noexcept {
  return xf.has_alignment || HasHorizontalAlign(xf) || HasVerticalAlign(xf) || HasWrapText(xf) ||
         HasJustifyLastLine(xf) || xf.has_text_rotation || xf.has_indent || xf.has_relative_indent ||
         xf.has_shrink_to_fit || xf.has_reading_order;
}

/// Whether the xf's `<protection>` states `locked`. A non-default value counts as
/// stated, so a record built directly with `locked = false` needs no `has_locked`.
inline bool HasLocked(const CellXf& xf) noexcept {
  return xf.has_protection && (xf.has_locked || !xf.locked);
}

/// Whether the xf's `<protection>` states `hidden`; a non-default value counts as stated.
inline bool HasHidden(const CellXf& xf) noexcept {
  return xf.has_protection && (xf.has_hidden || xf.hidden);
}

/// One `<dxf>` differential-format record. Unlike `<xf>`, a dxf stores
/// inline optional style fragments instead of indexes into the global
/// font/fill/border tables.
struct DifferentialFormat {
  bool has_font = false;
  FontRecord font;
  bool has_fill = false;
  FillRecord fill;
  bool has_border = false;
  BorderRecord border;
  bool has_num_fmt = false;
  std::uint16_t num_fmt_id = 0;
  std::string num_fmt_code;
  /// The number format was read from a file, so a save renumbers it as Excel's load does; one the API sets keeps
  /// its id.
  bool num_fmt_loaded = false;
  /// Serialized `<alignment>` / `<protection>` child elements. Their semantic
  /// content survives a read -> write round trip, though parsing may normalize
  /// lexical formatting. Empty when the child is absent. The writer re-emits
  /// them at their CT_Dxf positions (alignment after fill, protection after
  /// border).
  std::string alignment_xml;
  std::string protection_xml;
};

/// One `<cellStyle>` entry inside `<cellStyles>`. Defines a named cell
/// style ("Normal", "Heading 1", custom user names, etc.) that points
/// at a record in the parallel `<cellStyleXfs>` table via `xf_id`.
///
/// `builtin_id` is the OOXML built-in style ordinal (`0..kBuiltinIdMax`); the
/// sentinel `kBuiltinIdNone` indicates the style is custom and the
/// attribute should be omitted on write. `i_level` is the outline level
/// for built-in heading styles (0 for everything else).
struct CellStyleRecord {
  /// Sentinel for "no `builtinId` attribute" — picked above the OOXML
  /// built-in range so it cannot collide with a real id.
  static constexpr std::uint32_t kBuiltinIdNone = 0xFFFFFFFFU;
  /// Highest built-in style ordinal (53 = Explanatory Text); Excel loads
  /// and writes the whole 0..53 range.
  static constexpr std::uint32_t kBuiltinIdMax = 53U;

  std::string name;
  std::uint32_t xf_id = 0;
  std::uint32_t builtin_id = kBuiltinIdNone;
  std::uint32_t i_level = 0;
  bool hidden = false;
  bool custom_builtin = false;
};

/// `ST_TableStyleType` in schema order, which is also the xlsb element type value.
inline constexpr std::array<std::string_view, 28> kTableStyleElementTypes = {"wholeTable",
                                                                             "headerRow",
                                                                             "totalRow",
                                                                             "firstColumn",
                                                                             "lastColumn",
                                                                             "firstRowStripe",
                                                                             "secondRowStripe",
                                                                             "firstColumnStripe",
                                                                             "secondColumnStripe",
                                                                             "firstHeaderCell",
                                                                             "lastHeaderCell",
                                                                             "firstTotalCell",
                                                                             "lastTotalCell",
                                                                             "firstSubtotalColumn",
                                                                             "secondSubtotalColumn",
                                                                             "thirdSubtotalColumn",
                                                                             "firstSubtotalRow",
                                                                             "secondSubtotalRow",
                                                                             "thirdSubtotalRow",
                                                                             "blankRow",
                                                                             "firstColumnSubheading",
                                                                             "secondColumnSubheading",
                                                                             "thirdColumnSubheading",
                                                                             "firstRowSubheading",
                                                                             "secondRowSubheading",
                                                                             "thirdRowSubheading",
                                                                             "pageFieldLabels",
                                                                             "pageFieldValues"};

/// One `<tableStyleElement>`: the differential format a custom table or
/// PivotTable style applies to one region. `type` is the `ST_TableStyleType`
/// token; `size` is the band height/width of a stripe region (1 elsewhere).
struct TableStyleElement {
  std::string type;
  std::uint32_t size = 1;
  std::optional<std::uint32_t> dxf_id;
  /// Unmodelled attributes as escaped ` name="value"` pairs.
  std::string extra_attrs;
};

/// One custom `<tableStyle>`. `pivot` / `table` say which object kinds may
/// use it; both default to true as in the schema.
struct CustomTableStyle {
  std::string name;
  bool pivot = true;
  bool table = true;
  std::vector<TableStyleElement> elements;
  std::string extra_attrs;
};

/// The built-in defaults the desktop application uses when `<tableStyles>`
/// names none, and resets a removed default to.
inline constexpr std::string_view kBuiltinDefaultTableStyle = "TableStyleMedium2";
inline constexpr std::string_view kBuiltinDefaultPivotStyle = "PivotStyleLight16";

/// The family a built-in style name belongs to.
enum class BuiltinStyleFamily { kNone, kTable, kPivot, kSlicer };

/// The built-in family `name` names (`TableStyleMedium2`, `PivotStyleDark28`,
/// `SlicerStyleLight1`, matched case-insensitively), or `kNone`.
BuiltinStyleFamily builtin_style_family(std::string_view name) noexcept;

/// `<tableStyles>`: the custom styles plus the workbook's default table and
/// PivotTable style names (empty when the attribute is absent).
struct TableStylesSection {
  bool present = false;
  std::string default_table_style;
  std::string default_pivot_style;
  std::vector<CustomTableStyle> styles;
  std::string extra_attrs;

  /// The default table / PivotTable style in effect: the named one, else the built-in.
  std::string_view effective_table_default() const noexcept {
    return default_table_style.empty() ? kBuiltinDefaultTableStyle : std::string_view(default_table_style);
  }
  std::string_view effective_pivot_default() const noexcept {
    return default_pivot_style.empty() ? kBuiltinDefaultPivotStyle : std::string_view(default_pivot_style);
  }
};

/// Flat in-memory representation of the parsed `xl/styles.xml`.
///
/// Empty-document semantics: a `<styleSheet/>` (or any document missing
/// every section) yields a table whose `fonts` / `fills` / `borders`
/// each contain a single default record so `xf_index = 0` always
/// resolves, and whose `cell_xfs` contains a single default `CellXf{}`.
/// Callers may therefore index `cell_xfs[xf_index]` without further
/// bounds-checking once they have validated `xf_index < cell_xfs.size()`.
struct StylesTable {
  std::vector<FontRecord> fonts;
  std::vector<FillRecord> fills;
  std::vector<BorderRecord> borders;
  std::vector<NumFmtRecord> num_fmts;
  /// Interned format strings. Each `NumFmtRecord::format_string_index`
  /// points into this vector.
  std::vector<std::string> num_fmt_strings;
  std::vector<CellXf> cell_xfs;
  /// `<cellStyleXfs>` records — the named-style xf table. Empty when
  /// the workbook does not use named cell styles. Same shape as
  /// `cell_xfs`; the two tables are kept distinct because OOXML
  /// indexes them independently.
  std::vector<CellXf> cell_style_xfs;
  /// `<cellStyles>` records — named cell styles ("Normal", "Heading 1",
  /// custom user styles). Each entry's `xf_id` indexes into
  /// `cell_style_xfs`. Empty when the workbook does not declare any
  /// named cell styles.
  std::vector<CellStyleRecord> cell_styles;
  /// `<dxfs>` records referenced by conditional-format `dxfId`.
  std::vector<DifferentialFormat> dxfs;
  /// `<indexedColors>` palette as AARRGGBB, in palette order. Empty selects
  /// the built-in palette; a non-empty list overrides entry `i` for
  /// `i < indexed_colors.size()`.
  std::vector<std::uint32_t> indexed_colors;
  /// Namespace declarations and compatibility attributes from the
  /// `<styleSheet>` root that raw extension fragments depend on.
  std::string root_extra_attrs;
  /// Custom table / PivotTable styles and the default style names.
  TableStylesSection table_styles;
  /// Unmodelled top-level style sections retained verbatim. Their schema
  /// positions are fixed by `write_styles`, so a style-table edit does not
  /// discard custom palettes or extensions.
  ///
  /// `colors_xml` holds the `<colors>` element minus its `<indexedColors>`
  /// child (for example `<mruColors>`); empty when nothing else is present.
  std::string colors_xml;
  std::string ext_lst_xml;
  /// Complete top-level `<styleSheet>` children which the style model does
  /// not recognise. Preserved in source order to avoid silent deletion of
  /// extension data during a read-modify-write cycle.
  std::vector<std::string> unknown_top_level_xml;
};

/// The index of the cell style `name` resolves to (`sheet_names::resolve_by`), or
/// `sheet_names::kNotFound`. A custom style answers to its stored name; a
/// built-in one also to its name in `profile`'s locale. Among exact or narrow
/// matches the first record wins.
std::size_t resolve_cell_style(const StylesTable& styles, std::string_view name, ExcelProfile profile);

/// Removes the `<cellStyle>` `name` resolves to (`resolve_cell_style`) and
/// detaches the cell xfs that used it.
///
/// Every `cell_xfs` entry whose `xf_id` is the removed style's is repointed to
/// `0`, unless another named style still references that `cell_style_xfs`
/// record. A group whose `apply_*` flag is false takes the value of
/// `cell_style_xfs[0]` (Normal); a group whose flag is true keeps its own
/// value, and the flags themselves are left as they are. `cell_xfs` and
/// `cell_style_xfs` are never compacted, so every xf index stays valid.
///
/// Returns `kNotFound` when no style has that name and `kInvalidArgument`
/// when it is the Normal style (`builtin_id == 0`).
Expected<void, Error> remove_cell_style(StylesTable& styles, std::string_view name, ExcelProfile profile);

/// Replaces `cell_style_xfs[index]` with `record`, keeping the index. Every
/// built-in cell style pointing at the slot gets `custom_builtin`. Returns
/// `kIndexOutOfRange` past the table and `kInvalidArgument` when the record
/// names a font, fill or border the table does not have; nothing changes on
/// failure.
Expected<void, Error> set_cell_style_xf(StylesTable& styles, std::uint32_t index, const CellXf& record);

/// Dedup identity of a `<cellXfs>` / `<cellStyleXfs>` record: two records
/// with equal keys are written identically.
std::string cell_xf_key(const CellXf& value);

/// The six apply flags a save writes for a cell xf.
struct CellXfApplyFlags {
  bool number_format = false;
  bool font = false;
  bool alignment = false;
  bool border = false;
  bool fill = false;
  bool protection = false;
};

/// The apply flags Excel writes on save, whatever the stored ones say: a flag
/// is set exactly when that attribute group of `xf` differs from `parent`, the
/// `cell_style_xfs` record it names. Fonts, fills and borders compare by id.
CellXfApplyFlags effective_apply_flags(const CellXf& xf, const CellXf& parent);

/// `cell_xf_key` with the stored apply flags replaced by `effective_apply_flags`:
/// two cell xfs equal under it are written identically.
std::string cell_xf_save_key(const CellXf& xf, const CellXf& parent);

/// `cell_style_xfs[index]`, or a default record including every group when the
/// table has no such slot (the xf a writer synthesizes for an empty table).
const CellXf& cell_style_xf_or_default(const StylesTable& styles, std::uint32_t index);

/// Marks every formatting group of a `cell_style_xfs` record included, as a new
/// named style includes them.
void include_all_style_groups(CellXf& xf);

/// Index of the `cell_xfs` record whose `cell_xf_key` equals `candidate`'s,
/// appending `candidate` when none does.
std::uint32_t intern_cell_xf(StylesTable& styles, CellXf candidate);

/// First custom number-format id; ids below it are Excel's built-ins.
inline constexpr std::uint16_t kFirstCustomNumFmtId = 164U;

/// Returns the format string for a built-in Excel number-format id
/// (0..163). For ids outside the documented range returns an empty
/// string. The returned pointer is a static `.rodata` view with
/// program lifetime; the table lives in `styles.cpp` so the styles reader
/// and writer share a single definition.
const char* builtin_num_fmt(std::uint16_t id);

/// The custom record `id` resolves to: the first one in document order whose
/// string index is valid; null when none is.
const NumFmtRecord* custom_num_fmt_record(const formulon::StylesTable& styles, std::uint16_t id);

/// The code `record` renders and saves; `std::nullopt` when its string index is invalid.
std::optional<std::string_view> num_fmt_record_code(const formulon::StylesTable& styles, const NumFmtRecord& record);

/// Whether `record` reads as its built-in id under `profile`: a record read from a file, holding no entered code, on a
/// built-in id that has a reading, whose code is the one `profile`'s locale renders that id with, as Excel reads it.
bool num_fmt_record_reads_as_builtin(const formulon::StylesTable& styles, const NumFmtRecord& record,
                                     ExcelProfile profile);

/// The code `record` reads as under `profile`, before the read-back spelling: the entered code when it holds one; the
/// id's reading (`builtin_num_fmt_reading`) when `num_fmt_record_reads_as_builtin`; else `num_fmt_record_code`.
/// Matching an entered code against held records uses this form.
std::optional<std::string_view> num_fmt_record_reading(const formulon::StylesTable& styles, const NumFmtRecord& record,
                                                       ExcelProfile profile);

/// The code `record` reads back as under `profile`: `num_fmt_record_reading`, spelled as Excel's NumberFormat
/// spells a custom code (`read_back_string_index`).
std::optional<std::string_view> num_fmt_record_read_back(const formulon::StylesTable& styles,
                                                         const NumFmtRecord& record, ExcelProfile profile);

/// Fills `styles.num_fmts[index].read_back_string_index` from the record's entered (else rendering) code. Called once
/// the record's strings are final: when an entered code is added and after a load completes its codes.
void num_fmt_spell_read_back(formulon::StylesTable& styles, std::size_t index);

/// Resolves a number-format id using the effective OOXML mapping. A valid
/// custom record wins over the built-in slot, and duplicate ids resolve to
/// the first valid custom record in document order. `std::nullopt` means that
/// neither a valid custom record nor a non-empty built-in format exists.
std::optional<std::string_view> effective_num_fmt(const formulon::StylesTable& styles, std::uint16_t id);

/// Display resolution of `id` under `profile`: a valid custom record, then the
/// code the profile's locale renders the built-in id with, then
/// `builtin_num_fmt(id)`. The file keeps the id, so writers use the overload
/// above.
std::optional<std::string_view> effective_num_fmt(const formulon::StylesTable& styles, std::uint16_t id,
                                                  ExcelProfile profile);

/// `id` as a cell's number format reads back: a custom record's
/// `num_fmt_record_read_back`, else the code Excel's NumberFormat reads for
/// the built-in id (`builtin_num_fmt_reading`). Renderers and writers use
/// `effective_num_fmt`.
std::optional<std::string_view> read_back_num_fmt(const formulon::StylesTable& styles, std::uint16_t id,
                                                  ExcelProfile profile);

}  // namespace formulon

#endif  // FORMULON_STYLES_H_
