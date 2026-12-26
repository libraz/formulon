// The text body (`xdr:txBody`) of a drawing shape: the body Excel writes into a new shape or text box,
// and the text-frame properties a shape record carries (vertical anchor, insets, paragraph alignment,
// font size and font colour).
//
// A read states what the XML states and nothing inherited: `a:lstStyle` and `a:pPr/a:defRPr` are not
// resolved. Paragraph alignment comes from the first paragraph, font size and colour from its first run
// (`a:r` or `a:fld`), or from its paragraph mark when it has no run. A write applies the paragraph-level
// keys to every paragraph and the run-level keys to every run and every existing paragraph mark, so a
// body whose runs differ ends up uniform. This layer sees one `xdr:sp`; which object kinds may take text
// and whether an input equals the current read are the caller's decisions.

#ifndef FORMULON_DRAWING_SHAPE_TEXT_BODY_H_
#define FORMULON_DRAWING_SHAPE_TEXT_BODY_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string_view>

#include "drawing/drawing_color.h"
#include "excel_profile.h"
#include "pugixml.hpp"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {

class Workbook;

/// `a:bodyPr/@anchor`, the vertical placement of the text (`ST_TextAnchoringType`).
enum class ShapeTextAnchor : std::int32_t { kTop = 0, kCenter = 1, kBottom = 2, kJustify = 3, kDistributed = 4 };

/// `a:pPr/@algn`, the paragraph alignment (`ST_TextAlignType`).
enum class ShapeTextAlign : std::int32_t {
  kLeft = 0,
  kCenter = 1,
  kRight = 2,
  kJustify = 3,
  kDistributed = 4,
  kJustifyLow = 5,
  kThaiDistributed = 6
};

/// The text-frame properties of a shape; unset where the XML states none.
struct ShapeTextProps {
  std::optional<ShapeTextAnchor> anchor;  ///< `a:bodyPr/@anchor`.
  std::optional<ShapeTextAlign> align;    ///< The first paragraph's `a:pPr/@algn`.
  /// `a:bodyPr/@lIns`, `@tIns`, `@rIns`, `@bIns` in points; negative values are kept.
  std::optional<double> inset_left_pt, inset_top_pt, inset_right_pt, inset_bottom_pt;
  /// `@sz` of the first run's `a:rPr`, or of the first paragraph's `a:endParaRPr` when it has no run, in points.
  std::optional<double> font_size_pt;
  /// The `a:solidFill` colour beside `font_size_pt`'s `@sz`; unset for any other fill.
  std::optional<DrawingColor> font_color;
};

/// `write_text_props` field bits: the keys a write applies.
namespace text_prop_field {
inline constexpr std::uint32_t kAnchor = 1U << 0;
inline constexpr std::uint32_t kAlign = 1U << 1;
inline constexpr std::uint32_t kInsetLeft = 1U << 2;
inline constexpr std::uint32_t kInsetTop = 1U << 3;
inline constexpr std::uint32_t kInsetRight = 1U << 4;
inline constexpr std::uint32_t kInsetBottom = 1U << 5;
inline constexpr std::uint32_t kFontSize = 1U << 6;
inline constexpr std::uint32_t kFontColor = 1U << 7;
}  // namespace text_prop_field

/// The enum member whose index in `tokens` is the value of `attr`; unset when the attribute is absent or names none.
template <typename E, std::size_t N>
std::optional<E> token_value(const pugi::xml_attribute& attr, const char* const (&tokens)[N]) {
  for (std::size_t i = 0; attr && i < N; ++i) {
    if (std::string_view(attr.value()) == tokens[i]) {
      return static_cast<E>(i);
    }
  }
  return std::nullopt;
}

/// Whether `value` indexes a token of `tokens`.
template <typename E, std::size_t N>
bool token_valid(E value, const char* const (&)[N]) {
  return static_cast<std::size_t>(value) < N;
}

/// Whether `node` is an `a:r` or `a:fld` run.
bool is_run(const pugi::xml_node& node);

/// The first run of paragraph `p`, or a null node.
pugi::xml_node first_run(const pugi::xml_node& p);

/// Whether `node` is a fill element (`a:noFill`, `a:solidFill`, `a:gradFill`, `a:blipFill`, `a:pattFill`, `a:grpFill`).
bool is_fill_element(const pugi::xml_node& node);

/// Removes every fill child of `holder`.
void drop_fills(pugi::xml_node holder);

/// Appends to `sp` the `xdr:txBody` Excel writes into a new shape: `a:bodyPr`, an empty `a:lstStyle` and one
/// default paragraph (see `append_default_paragraph`). A shape's `a:bodyPr` is `vertOverflow="clip"
/// horzOverflow="clip" rtlCol="0" anchor="t"`; a text box's adds `vert="horz"` after `horzOverflow`.
void append_default_text_body(pugi::xml_node sp, bool text_box, ExcelLocale locale);

/// Appends to `body` the paragraph Excel writes into a new shape: `a:pPr algn="l"` (a shape only) and an
/// `a:endParaRPr` carrying `locale`'s language attributes and `sz="1100"`.
void append_default_paragraph(pugi::xml_node body, bool text_box, ExcelLocale locale);

/// The text-frame properties `sp` states; all unset when it has no `txBody`. An unknown token, an
/// unparseable number or a colour `read_drawing_color` cannot read leaves that key unset.
ShapeTextProps read_text_props(const Workbook& wb, pugi::xml_node sp);

/// Applies the keys `fields` names (`text_prop_field` bits) to `sp`: a key with a value sets it, a key
/// without one clears it. A set creates the default body when `sp` has none (shaped by `text_box` and
/// `locale`) and a default paragraph when the body has none; alignment goes to every paragraph, font size
/// and colour to every run and every existing paragraph mark, plus a new mark in a paragraph without runs.
/// A clear removes the attribute or fill element wherever a set would write it, and an `a:pPr` it leaves
/// empty. Every value is checked before anything changes: fails with `kInvalidArgument` for a token outside
/// its enum, a font size outside 1..4000 pt or not finite, an inset that is not finite or whose EMU value
/// leaves int32, or a colour `drawing_color::validate_input` refuses; with `kSecurityResourceLimit` for a
/// colour with more than `drawing_color::kMaxTransforms` transforms.
Expected<void, Error> write_text_props(pugi::xml_node sp, const ShapeTextProps& props, std::uint32_t fields,
                                       bool text_box, ExcelLocale locale);

}  // namespace formulon

#endif  // FORMULON_DRAWING_SHAPE_TEXT_BODY_H_
