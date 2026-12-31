//
// MS-XLSB `xl/styles.bin` writer.  This is deliberately separate from the
// package writer: style records are a binary record stream, while the package
// envelope and relationships remain XML.

#ifndef FORMULON_IO_XLSB_STYLES_WRITER_H_
#define FORMULON_IO_XLSB_STYLES_WRITER_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <vector>

#include "excel_profile.h"
#include "io/dxf_save_plan.h"
#include "styles.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {

class CellStyleSavePlan;
class FontSavePlan;

namespace io {

class NumFmtSavePlan;

namespace xlsb {

/// Emits a complete, self-contained `xl/styles.bin` part for `table`.
///
/// Empty font/fill/border/XF collections are normalised to one default record,
/// as required by the XLSB collection contracts.  The writer preserves the
/// modelled font, fill (pattern and gradient), border, number-format, XF,
/// named-style and differential-format fields. Every gradient stop is written.
/// `plan` (null: every dxf in model order) selects and orders the dxfs written; a model dxf may repeat.
/// `style_plan` (null: as the model holds them) selects, names and orders the
/// BrtStyle records and style BrtXFs and remaps each cell BrtXF's parent.
/// `font_plan` (null: the model's fonts) supplies the BrtFont records, and
/// `appended_fonts` (null: none) the note run fonts written after them.
/// `num_fmt_plan` (null: the loaded records in load order) supplies the BrtFmt
/// records and the id each cell BrtXF is written with.
/// Fails with `kIoFeatureNotWritable` when an xf index outgrows its u16 field
/// or a dxf property outgrows its u16 size.
Expected<std::vector<std::uint8_t>, Error> write_styles_bin(const StylesTable& table, const DxfSavePlan* plan = nullptr,
                                                            const CellStyleSavePlan* style_plan = nullptr,
                                                            const FontSavePlan* font_plan = nullptr,
                                                            const std::vector<FontRecord>* appended_fonts = nullptr,
                                                            const NumFmtSavePlan* num_fmt_plan = nullptr);

/// The `<styleSheet>` content of `table` that `write_styles_bin` leaves out,
/// which the save reports as deferred `styles`: each `<colors>` child besides
/// the indexed palette and the recently used colours, each `<extLst>` entry other than a bare
/// built-in default slicer or timeline style, each unrecognised top-level
/// element, and each style record carrying a field the binary records have no
/// place for (a border's `<start>` / `<end>` / `<vertical>` / `<horizontal>`, a
/// dxf font's family, charset or scheme, an xf's relative indent or trailing
/// children, a built-in style id or level past a byte, unmodelled table-style
/// attributes, a font size outside 1 to 409.55 points).
std::size_t unwritten_styles(const StylesTable& table);

/// Appends `font` as one BrtFont record.
void emit_font_record(std::vector<std::uint8_t>& out, const FontRecord& font);

/// The xlsb value of a table style element type, `kTableStyleElementTypes.size()` for an unknown one.
std::uint32_t table_style_element_type(std::string_view type);

/// Whether the styles part writes `style`: one usable by tables, PivotTables or both, whose elements all name a known
/// type and a dxf. Any other custom style is left out and reported.
bool table_style_is_written(const CustomTableStyle& style);

/// The BrtDXF count of a source styles part whose BrtDXF records form one list
/// directly under its only BrtBeginDXFs (zero when it has neither); nullopt for
/// any other layout or a part that does not frame whole.
std::optional<std::size_t> styles_bin_dxf_count(const std::vector<std::uint8_t>& raw);

/// The source styles part `raw` with its dxf list written in `plan.order()`,
/// BrtBeginDXFs counting it, and every dxf slot mapped through `plan`; every
/// other record is byte-equal. Fails for a dxf list `styles_bin_dxf_count`
/// rejects or a dxf slot that cannot be located.
Expected<std::vector<std::uint8_t>, Error> compact_styles_bin(const std::vector<std::uint8_t>& raw,
                                                              const DxfSavePlan& plan);

/// The source styles part `raw` with each custom number-format code, a BrtFmt's
/// or a BrtDXF's, written as `escape_num_fmt_literals` gives it under `locale`
/// on its own id; every other record and property is byte-equal. `raw` itself when no code changes or the part does
/// not frame whole.
std::vector<std::uint8_t> escape_styles_bin_num_fmts(const std::vector<std::uint8_t>& raw, ExcelLocale locale);

/// The source styles part `raw` without the custom table styles a load discards (`builtin_style_family` names a
/// built-in), each with its revision-uid wrapper, and BrtBeginTableStyles counting the rest; every other record is
/// byte-equal. `raw` itself when none is named so or the part does not frame whole.
std::vector<std::uint8_t> drop_builtin_named_table_styles(const std::vector<std::uint8_t>& raw);

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_STYLES_WRITER_H_
