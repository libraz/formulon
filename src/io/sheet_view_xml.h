//
// One `<sheetView>` element to and from `SheetView`, shared by the OOXML
// reader and writer and by the XLSB codec of a sheet's extra windows.

#ifndef FORMULON_IO_SHEET_VIEW_XML_H_
#define FORMULON_IO_SHEET_VIEW_XML_H_

#include <cstdint>
#include <string>

#include "pugixml.hpp"
#include "sheet.h"

namespace formulon {
namespace io {

/// One boolean `<sheetView>` attribute: its member, ECMA-376 §18.3.1.87
/// schema default, and BrtBeginWsView flag bit (set when the member is
/// false for `xlsb_bit_hides`, i.e. fWhitespaceHidden).
struct SheetViewFlag {
  const char* attr;
  bool SheetView::*member;
  bool default_value;
  std::uint16_t xlsb_bit;
  bool xlsb_bit_hides;
};

/// The boolean `<sheetView>` attributes in Excel's emission order, which is
/// also BrtBeginWsView's bit order.
inline constexpr SheetViewFlag kSheetViewFlags[] = {
    {"windowProtection", &SheetView::window_protection, false, 0x0001U, false},
    {"showFormulas", &SheetView::show_formulas, false, 0x0002U, false},
    {"showGridLines", &SheetView::show_grid_lines, true, 0x0004U, false},
    {"showRowColHeaders", &SheetView::show_row_col_headers, true, 0x0008U, false},
    {"showZeros", &SheetView::show_zeros, true, 0x0010U, false},
    {"rightToLeft", &SheetView::right_to_left, false, 0x0020U, false},
    {"tabSelected", &SheetView::tab_selected, false, 0x0040U, false},
    {"showRuler", &SheetView::show_ruler, true, 0x0080U, false},
    {"showOutlineSymbols", &SheetView::show_outline_symbols, true, 0x0100U, false},
    {"defaultGridColor", &SheetView::default_grid_color, true, 0x0200U, false},
    {"showWhiteSpace", &SheetView::show_white_space, true, 0x0400U, true},
};

/// Folds a `<sheetView>` element's attributes, `<pane>`, `<selection>`s and
/// raw `<extLst>` into `view`, an unknown `view` mode read as normal.
/// Elements after it are not read.
void read_sheet_view_element(const pugi::xml_node& sheet_view, SheetView& view);

/// The `<sheetView>` element of `view` for workbook window
/// `workbook_view_id`, attributes at their schema defaults omitted.
/// `view.extra_views_xml` is not part of it.
std::string build_sheet_view_element_xml(const SheetView& view, std::uint32_t workbook_view_id);

/// The `<pane>` and `<selection>` children of `view`'s element, as
/// `build_sheet_view_element_xml` writes them; with `listed_only`, only the
/// selections of panes `view.selections` names, as a custom view holds them.
std::string build_pane_and_selections_xml(const SheetView& view, bool listed_only);

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_SHEET_VIEW_XML_H_
