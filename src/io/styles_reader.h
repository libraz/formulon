//
// `xl/styles.xml` reader. Decodes the OOXML styles part into a flat
// in-memory `StylesTable` carrying every record kind the engine needs
// to round-trip a workbook: fonts, fills, borders, custom number-format
// strings, and the per-cell xf table that ties them together.
//
// The record types and `builtin_num_fmt(id)` live in `styles.h`.

#ifndef FORMULON_IO_STYLES_READER_H_
#define FORMULON_IO_STYLES_READER_H_

#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "pugixml.hpp"
#include "styles.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {
namespace io {

/// Decodes one `CT_Dxf` element: a `<dxf>` of the `<dxfs>` table, or the
/// inline `<x14:dxf>` of an extension-only conditional-format rule. Fails with
/// `kSecurityResourceLimit` when a gradient fill holds more stops than
/// `kMaxGradientStops`.
Expected<DifferentialFormat, Error> read_dxf(const pugi::xml_node& dxf);

/// Reads a serialized `<alignment>` element (a dxf's `alignment_xml`) into the alignment fields of `out`, setting
/// `has_alignment`. An attribute that is malformed, outside its OOXML range or not held by the model is skipped.
/// Returns true when every attribute was read and the element has no children, so `out` writes back the same
/// element; false when something was skipped or `xml` is not an `<alignment>` element.
bool read_alignment_xml(std::string_view xml, CellXf* out);

/// Reads a serialized `<protection>` element (a dxf's `protection_xml`) into the protection fields of `out`,
/// setting `has_protection`. An attribute that is malformed or not held by the model is skipped. Returns true when
/// every attribute was read and the element has no children, so `out` writes back the same element; false when
/// something was skipped or `xml` is not a `<protection>` element.
bool read_protection_xml(std::string_view xml, CellXf* out);

/// Decodes one `CT_Font` element, or the `CT_RPrElt` run properties of a rich
/// text run, which name the font `<rFont>`. Fails with `kIoSheetCorrupt` when
/// `<family>` or `<charset>` is not an `xsd:int`, as Excel refuses the file.
Expected<FontRecord, Error> read_font(const pugi::xml_node& font);

/// Rewrites every out-of-range font / fill / border / `xfId` index in
/// `table` to the default record 0. Both styles readers run it once the tables are
/// decoded, so a stored index always resolves: `fm_styles_get_*` cannot fail on a
/// workbook that loaded, and the writers never re-emit a dangling
/// reference. A third-party `<xf fontId="7"/>` against a three-font table
/// opens in Excel with the default record, so the load is not refused.
void normalize_style_indices(StylesTable& table);

/// Parses an OOXML styles part.
///
/// Behaviour:
///   * Empty `<styleSheet/>` (no children) yields a table whose `fonts`,
///     `fills`, `borders`, and `cell_xfs` each contain a single default
///     entry so `xf_index = 0` is always resolvable.
///   * Sections present but empty (`<fonts count="0"/>`) similarly fall
///     back to the single-default-record shape.
///   * `<colors>`, `<tableStyles>`, and `<extLst>` are retained as raw XML;
///     other unrecognised children are accepted but ignored.
///   * Unknown attributes inside a recognised element are ignored.
///   * Every stored index resolves. A `fontId` / `fillId` / `borderId` /
///     `xfId` naming a record the part does not define is rewritten to
///     the default record `0`, matching Excel's own fallback: such a
///     workbook loads, its getters succeed, and the writer never
///     re-emits the dangling reference.
///
/// Errors:
///   * `kIoXmlParse` — pugixml could not parse the document.
///   * `kIoContentTypeInvalid` — the document parses but its root is
///     not `<styleSheet>`.
///   * `kIoSheetCorrupt` — a style `<xf>` carries a malformed alignment
///     boolean / enum / integer or an alignment value outside its OOXML
///     range. The error context identifies the table, xf index, and attribute.
Expected<StylesTable, Error> read_styles(const std::vector<std::uint8_t>& styles_bytes);

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_STYLES_READER_H_
