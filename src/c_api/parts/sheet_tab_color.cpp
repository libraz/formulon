//
// C ABI - sheet tab colour: get and set `<sheetPr><tabColor>`.

#include <cmath>
#include <cstddef>
#include <cstdint>
#include <string>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/print_settings_internal.h"
#include "io/color_spec_xml.h"
#include "io/xml_utils.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "workbook.h"

using formulon::c_api::parts::check_color_kind;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::invalid_argument;
using formulon::c_api::parts::load_or_create_root;
using formulon::c_api::parts::SheetUse;

namespace {

using formulon::SheetPrintSettings;
using formulon::io::raw_xml;

/// Sets or removes `<sheetPr><tabColor>`, leaving the other `<sheetPr>`
/// content alone. `<tabColor>` leads `<sheetPr>`'s content model.
void set_tab_color(SheetPrintSettings& print, const formulon::ColorSpec& color) {
  pugi::xml_document doc;
  pugi::xml_node root = load_or_create_root(doc, print.sheet_pr_xml, "sheetPr");
  root.remove_child("tabColor");
  if (color.kind != formulon::ColorSpec::Kind::kNone) {
    formulon::io::set_color_spec_attrs(root.prepend_child("tabColor"), color);
  }
  print.sheet_pr_xml = (root.first_child() || root.first_attribute()) ? raw_xml(root) : std::string();
  print.tab_color = color;
}

}  // namespace

extern "C" fm_status_t fm_sheet_get_tab_color(const fm_workbook_t* wb, size_t sheet_index, fm_color_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  const formulon::ColorSpec& color = wb->workbook().sheet(sheet_index).print_settings().tab_color;
  *out = formulon::c_api::parts::color_spec_to_c(color);
  return 0;
}

extern "C" fm_status_t fm_sheet_set_tab_color(fm_workbook_t* wb, size_t sheet_index, const fm_color_t* color) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  formulon::ColorSpec spec;
  if (color != nullptr) {
    if (auto rc = check_color_kind(*color, "color.kind"); rc != 0) {
      return rc;
    }
    if (!std::isfinite(color->tint)) {
      return invalid_argument("color.tint must be finite", "field=color.tint");
    }
    spec = formulon::c_api::parts::color_spec_from_c(*color);
  }
  // A chartsheet's part takes the colour on save, as a worksheet's does.
  set_tab_color(wb->workbook().sheet(sheet_index).mutable_print_settings(), spec);
  return 0;
}