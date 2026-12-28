//
// Writer for `xl/styles.xml`. Symmetric counterpart of
// `src/io/styles_reader.{h,cpp}`: feeding the bytes produced here back
// into the reader must reproduce the input `StylesTable` (modulo
// canonical-form normalisations such as section ordering and the
// suppression of built-in number-format ids 0..163, which Excel rejects
// inside `<numFmts>`).
//
// Section ordering matches the OOXML schema requirement:
//   numFmts -> fonts -> fills -> borders -> cellStyleXfs -> cellXfs ->
//   cellStyles.
//
// When `cellStyleXfs` is empty, the writer emits a synthesized default
// `cellStyleXfs` record and a built-in `Normal` `cellStyles` entry. This is a
// writer-only normalization: the input table is never modified. Without a
// cell style save plan, existing non-empty named-style tables retain their
// source ordering; a plan selects, names and orders them as Excel saves.
// Dangling `xfId` references are emitted as `0` against the effective
// style-xf table; this normalization is also writer-only.
//
// Design references:
//   * src/io/styles_reader.h (sister reader; canonical schema)

#ifndef FORMULON_IO_STYLES_WRITER_H_
#define FORMULON_IO_STYLES_WRITER_H_

#include <cstdint>
#include <string>

#include "styles.h"

namespace formulon {
namespace io {

class DxfSavePlan;
class NumFmtSavePlan;

}  // namespace io

class CellStyleSavePlan;
class FontSavePlan;

namespace io {

/// Emits the OOXML `xl/styles.xml` document for `table`. The output
/// always begins with the canonical XML declaration and the
/// `<styleSheet xmlns="...">` root.
///
/// `num_fmt_plan` supplies the `<numFmts>` records and the id each
/// `<cellXfs>` entry is written with; null writes the loaded records in
/// declaration order, the custom ids (>= 164) and the built-in ids Excel's
/// own save declares with their code (`is_declared_num_fmt_id`).
///
/// Empty input (default-constructed `StylesTable`) yields a
/// minimal-but-valid styles document with one default font / fill /
/// border / cellXf record, plus the default `Normal` named-style pair. This
/// is the same shape Excel emits for a freshly-created workbook.
/// Explicitly present but empty `<alignment/>` children are retained via
/// `CellXf::has_alignment`, including when all alignment values are defaults.
/// The four `CellXf::has_*` alignment-attribute flags likewise preserve
/// explicit schema defaults such as `horizontal="general"` and `wrapText="0"`,
/// and `CellXf::has_locked` / `has_hidden` preserve an explicit `locked="1"` or
/// `hidden="0"`.
///
/// `dxf_plan` selects and orders the `<dxf>` records; null writes every model
/// dxf. Every `dxfId` is written as a model index; the caller rewrites the part
/// through the plan.
///
/// `style_plan` selects, names and orders `<cellStyles>` / `<cellStyleXfs>`
/// and remaps each `<cellXfs>` `xfId`; null writes the named styles as the
/// model holds them.
///
/// `font_plan` supplies the `<fonts>` written; null writes the model's fonts.
std::string write_styles(const StylesTable& table, const DxfSavePlan* dxf_plan = nullptr,
                         const CellStyleSavePlan* style_plan = nullptr, const FontSavePlan* font_plan = nullptr,
                         const NumFmtSavePlan* num_fmt_plan = nullptr);

/// Serialises one style record as the XML fragment `write_styles` emits
/// for it inside a `<dxf>`.
///
/// These exist so a caller that deduplicates style tables can decide
/// record identity by the writer's own rules instead of re-deriving which
/// presence flags and colour specifications are observable in the output.
/// Two records with equal fragments are indistinguishable in the emitted
/// document; two with different fragments are not interchangeable.
///
/// The `<fonts>` section writer substitutes `<name val="Calibri"/>` for an
/// empty font name where `font_fragment` omits `<name>` entirely, so the
/// fragment distinguishes a nameless font from an explicitly-Calibri one
/// that the section writer would render identically. That is the safe
/// direction for a dedup key: it never merges records the writer keeps
/// apart.
std::string font_fragment(const FontRecord& font);
/// Appends `font` as the `<rPr>` of a rich-text run, in the order `font_fragment` writes.
void append_run_properties(std::string& out, const FontRecord& font);
std::string fill_fragment(const FillRecord& fill);
std::string border_fragment(const BorderRecord& border);

/// Gradient numbers of `fill` that are NaN or infinite: `fill_fragment` leaves each out, so the reader's default
/// stands in. The table overload sums the fills and the dxf fills.
std::uint32_t unwritable_gradient_numbers(const FillRecord& fill);
std::uint32_t unwritable_gradient_numbers(const StylesTable& table);

/// Dedup identity of `fill`: its `fill_fragment`, plus the bits of every gradient number when one is unwritable, so
/// a NaN member never matches a fill stating the default.
std::string fill_identity(const FillRecord& fill);

/// Index of the `borders` record whose `border_fragment` equals `candidate`'s, appending `candidate` when none
/// does.
std::uint32_t intern_border(StylesTable& table, BorderRecord candidate);

/// True when `write_styles` emits `a` and `b` identically: engaged font / border children compare by their
/// fragments, the fill by `fill_identity`, the number format by id and code, and `<alignment>` / `<protection>` by the
/// element written for what they state.
bool dxf_records_equal(const DifferentialFormat& a, const DifferentialFormat& b);

/// Index of the `dxfs` record equal to `candidate` under `dxf_records_equal`, appending `candidate` when none is.
std::uint32_t intern_dxf(StylesTable& table, DifferentialFormat candidate);

/// Appends `xf`'s alignment as the `<alignment>` element `write_styles` emits for it, stating each attribute
/// whose presence the `Has*` helpers in `styles.h` report; the element is written even when it states nothing.
void append_alignment_element(std::string& out, const CellXf& xf);

/// Appends `xf`'s protection as the `<protection>` element `write_styles` emits for it, stating each attribute
/// whose presence `HasLocked` / `HasHidden` report, `locked` first; the element is written even when it states
/// nothing.
void append_protection_element(std::string& out, const CellXf& xf);

/// The children `write_styles` emits inside `dxf`'s `<dxf>` element, without
/// the element itself; empty for a record that sets nothing.
std::string dxf_body_fragment(const DifferentialFormat& dxf);

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_STYLES_WRITER_H_
