//
// Internal seam between the chartsheet record codec (`chartsheet_records.cpp`)
// and the `<chartsheet>` part editing (`chartsheet_xml_part.cpp`). Not part of
// the public API.

#ifndef FORMULON_IO_XLSB_CHARTSHEET_RECORDS_INTERNAL_H_
#define FORMULON_IO_XLSB_CHARTSHEET_RECORDS_INTERNAL_H_

#include <cstdint>
#include <string>

#include "pugixml.hpp"
#include "sheet_view.h"
#include "styles.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace detail {

// The `<sheetPr>` attributes a chartsheet stores besides the tab colour: `published` (true when absent) and `codeName`.
struct SheetPrAttrs {
  bool published = true;
  std::string code_name;
  bool operator==(const SheetPrAttrs& other) const {
    return published == other.published && code_name == other.code_name;
  }
  bool operator!=(const SheetPrAttrs& other) const { return !(*this == other); }
};

// A stored zoom, or the default when it is outside the band a view can hold, as a worksheet view reads it.
inline std::uint32_t valid_zoom(std::uint32_t zoom) {
  return zoom >= SheetView::kMinZoomScale && zoom <= SheetView::kMaxZoomScale ? zoom : SheetView::kDefaultZoomScale;
}

/// The attributes `sheet_pr` states.
SheetPrAttrs sheet_pr_attrs(const pugi::xml_node& sheet_pr);

/// The attributes of a `<sheetPr>` fragment; the defaults when it is empty or does not parse.
SheetPrAttrs sheet_pr_attrs_of(const std::string& fragment);

/// True when `a` and `b` state the same tab colour.
bool same_tab_color(const ColorSpec& a, const ColorSpec& b);

}  // namespace detail
}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_CHARTSHEET_RECORDS_INTERNAL_H_
