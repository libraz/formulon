// The paint and text font a drawing shape is drawn with, resolved against the workbook theme.
//
// What `spPr` and the first text run state wins; what they leave out comes from the shape's `xdr:style`
// references into the theme's format scheme (`a:fmtScheme`). The scheme is read from the theme part on each
// call; a workbook without a usable one resolves against the scheme `io::build_default_theme_xml` writes. A
// placeholder colour (`phClr`) in a scheme entry takes the reference's colour with the reference's transforms
// followed by the entry's, rendered in one pass. An index past the end of a list takes its last entry.

#ifndef FORMULON_DRAWING_SHAPE_EFFECTIVE_STYLE_H_
#define FORMULON_DRAWING_SHAPE_EFFECTIVE_STYLE_H_

#include <cstddef>
#include <cstdint>
#include <optional>

#include "chart/chart_model.h"
#include "drawing/drawing_color.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {

class Workbook;

/// The paint and text font a shape or connector renders with.
struct ShapeEffectiveStyle {
  /// A colour with its rendered value, `none`, or `other` (a gradient, pattern or picture fill, or a solid fill
  /// whose colour cannot be stated).
  ChartFill fill;
  /// As `fill`, with width, dash and line ends; a `none` line carries nothing else.
  ChartLine line;
  /// The style's `a:fontRef`: 0 none, 1 major, 2 minor (the `FontRecord::scheme` ordinals).
  std::uint8_t font_scheme = 0;
  /// The first run's solid colour, or the paragraph mark's when the first paragraph has no run, else the
  /// style's font colour, else black.
  DrawingColor font_color;
  /// `@sz` from the same source as `font_color`, else 11.
  double font_size_pt = 0.0;
};

/// The resolved style of the shape or connector `object_id` on sheet `sheet`. Unset when the sheet has no
/// drawing or the id names no top-level shape or connector (a group, a picture, a chart, a missing id). Fails
/// with `kSheetIndexOutOfRange` for a bad sheet and with `kIoDrawingUnparseable` when the drawing part does not parse.
Expected<std::optional<ShapeEffectiveStyle>, Error> shape_effective_style(const Workbook& wb, std::size_t sheet,
                                                                          std::uint32_t object_id);

}  // namespace formulon

#endif  // FORMULON_DRAWING_SHAPE_EFFECTIVE_STYLE_H_
