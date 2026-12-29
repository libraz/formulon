//
// Shared derivation of `SheetPrintSettings`' structured views from the
// raw print-settings XML the reader captures verbatim.
//
// The raw fragments (`page_setup_xml`, `page_margins_xml`, `sheet_pr_xml`,
// ...) are the writer's source of truth; `PageSetup` / `PageMargins` /
// `ManualBreak` are additive projections for consumers that need typed
// access — chiefly the paginator, which reads the structured views only.
//
// Both producers of those fragments live behind these functions: the OOXML
// reader on load, and the C-ABI print setters on mutation. Sharing one
// implementation is what makes "set the raw XML, then paginate" observe the
// new settings without either side re-deriving the parse.

#ifndef FORMULON_IO_OOXML_PRINT_SETTINGS_PARSE_H_
#define FORMULON_IO_OOXML_PRINT_SETTINGS_PARSE_H_

#include <cstddef>
#include <string>
#include <string_view>
#include <vector>

#include "pugixml.hpp"
#include "sheet.h"

namespace formulon {
namespace io {
namespace ooxml {

/// Populates the structured `PageSetup` fields from a `<pageSetup>` node.
/// Missing attributes keep whatever `out` already holds, so callers that
/// need "absent means default" must reset the struct first.
/// `fit_to_page` is NOT touched here — it lives in `<sheetPr>`; use
/// `read_fit_to_page`.
void apply_structured_page_setup(const pugi::xml_node& page_setup, PageSetup& out);

/// A `<pageMargins>` attribute and its field, in BrtMargins order.
struct PageMarginSide {
  const char* attr;
  double PageMargins::*member;
};
inline constexpr PageMarginSide kPageMarginSides[] = {
    {"left", &PageMargins::left},     {"right", &PageMargins::right},   {"top", &PageMargins::top},
    {"bottom", &PageMargins::bottom}, {"header", &PageMargins::header}, {"footer", &PageMargins::footer}};

/// Populates the structured `PageMargins` fields from a `<pageMargins>`
/// node. Same "missing attributes keep the current value" contract.
///
/// A margin outside the shared non-negative-double lexical space keeps the
/// current value too. The paginator subtracts the margins from the paper to
/// get the printable body, so an infinite or NaN one collapses that body and
/// breaks a page before every single track; a negative one inflates the body
/// past the paper. Neither is a margin, and the raw XML string is re-emitted
/// verbatim regardless, so nothing the file states is lost.
void apply_structured_page_margins(const pugi::xml_node& page_margins, PageMargins& out);

/// Appends the `<brk>` children of a `<rowBreaks>` / `<colBreaks>` node to
/// `out`. OOXML's `id` is already the 0-based index the break precedes, so
/// it is carried over unchanged. The `count` / `manualBreakCount` wrapper
/// attributes are ignored — only the `<brk>` entries are honoured.
///
/// `out` is left strictly increasing by `id` and no longer than
/// `kMaxManualBreaksPerAxis`, which is the shape every consumer of the
/// break vectors assumes and the shape the mutation API maintains. A
/// document is free to spell its `<brk>` children in any order and to
/// repeat an `id`; the first entry for each `id` wins, and any excess
/// past the axis cap is dropped. Returns the `<brk>` entries dropped: an
/// `id` that is not an unsigned integer, a repeated `id`, or one past the cap.
[[nodiscard]] std::size_t read_manual_breaks(const pugi::xml_node& breaks_node, std::vector<ManualBreak>& out);

/// Leaves `breaks` strictly increasing by `id` and no longer than
/// `kMaxManualBreaksPerAxis`, keeping the first entry stated for a repeated
/// `id`. Both readers apply it, so a file's break order never reaches the
/// mutators.
void normalize_manual_breaks(std::vector<ManualBreak>& breaks);

/// Emits a `<rowBreaks>` or `<colBreaks>` block for the manual breaks in
/// `breaks`. Returns an empty string when none is manual so the caller
/// adds no bytes. The stored index is emitted as-is: OOXML's `id` is the
/// same 0-based index the break precedes, not a 1-based one (Excel 365
/// writes `id="20"` for a break before row 21).
///
/// An automatic break a file stated is held in the model but not written:
/// Excel saves only the breaks the user placed, so `count` and
/// `manualBreakCount` are equal.
std::string build_page_breaks_xml(std::string_view element, const std::vector<ManualBreak>& breaks);

/// Reads `<sheetPr><pageSetUpPr fitToPage>`. Returns false when either
/// element or the attribute is absent, matching ECMA-376's default.
bool read_fit_to_page(const pugi::xml_node& sheet_pr);

/// Reads `<sheetPr><tabColor>`. Returns `kNone` when the element is absent,
/// carries no recognised attribute, or states `auto="0"`.
ColorSpec read_tab_color(const pugi::xml_node& sheet_pr);

/// Sets `orientation` on a chartsheet `<pageSetup>`, adding it after the last of `paperSize`, `paperHeight`,
/// `paperWidth` and `firstPageNumber` that is present (first when none is), the CT_CsPageSetup order.
void set_chartsheet_orientation(pugi::xml_node page_setup, std::string_view value);

/// Reads the print-settings children of a `<worksheet>` or `<chartsheet>`
/// root (`sheetPr`, `pageMargins`, `pageSetup`, `printOptions`,
/// `headerFooter`) into `print`: each raw fragment plus its structured view.
/// The two roots name these children alike.
void read_print_settings(const pugi::xml_node& root, SheetPrintSettings& print);

/// Parses `fragment` as a standalone XML document and re-derives every
/// structured view a print-settings fragment can feed, dispatching on
/// `element_name` (`pageSetup` / `pageMargins` / `sheetPr`). Fragments with
/// no structured projection (`printOptions`, `headerFooter`) are accepted
/// and leave `settings` untouched.
///
/// An empty `fragment` resets that element's structured view to its default
/// instead of parsing, which is what "setting the empty string removes the
/// element" has to mean for the paginator.
///
/// The caller is expected to have validated the fragment already (see
/// `c_api/parts/xml_fragment.h`); a parse failure here is treated as an
/// empty fragment rather than reported, because there is no recovery this
/// layer could offer.
void refresh_structured_views(std::string_view element_name, std::string_view fragment, SheetPrintSettings& settings);

}  // namespace ooxml
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_OOXML_PRINT_SETTINGS_PARSE_H_
