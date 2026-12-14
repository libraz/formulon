//
// C ABI - the paint and font a shape is drawn with, resolved against the theme.

#include "drawing/shape_effective_style.h"

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/chart_patch_reader.h"
#include "c_api/parts/common.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "utils/error.h"
#include "workbook.h"

using formulon::c_api::parts::chart_fill_to_c;
using formulon::c_api::parts::chart_line_to_c;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::drawing_color_to_c;
using formulon::c_api::parts::fresh_arena;
using formulon::c_api::parts::fresh_read_scratch;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::reset_record;
using formulon::c_api::parts::set_last_error;
using formulon::c_api::parts::SheetUse;
using formulon::c_api::parts::store_cstr;
using formulon::c_api::parts::TextStore;

namespace {

// Storage behind the colour views of one read: the handle's read scratch and colour-transform arena.
struct ScratchSink {
  TextStore& store;
  formulon::c_api::BorrowedArrayArena<fm_color_transform_t>& transform_arena;

  const char* text(const std::string& s) { return store_cstr(store, s); }
  const fm_color_transform_t* transforms(const formulon::DrawingColor&, std::vector<fm_color_transform_t>&& view) {
    return transform_arena.adopt(std::move(view));
  }
};

// The engine's font-scheme ordinal (0 none, 1 major, 2 minor) as an `fm_font_scheme_t`.
std::int32_t font_scheme_to_c(std::uint8_t scheme) {
  switch (scheme) {
    case 1:
      return FM_FONT_SCHEME_MAJOR;
    case 2:
      return FM_FONT_SCHEME_MINOR;
    default:
      return FM_FONT_SCHEME_NONE;
  }
}

}  // namespace

extern "C" fm_status_t fm_sheet_get_shape_effective_style(const fm_workbook_t* wb, size_t sheet_index,
                                                          uint32_t object_id, int32_t* out_present,
                                                          fm_shape_effective_style_info_t* out) {
  clear_last_error();
  if (out_present == nullptr || out == nullptr) {
    return null_argument("out");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  *out_present = 0;
  reset_record(out);
  auto style = formulon::shape_effective_style(wb->workbook(), sheet_index, object_id);
  if (!style) {
    return set_last_error(style.error());
  }
  if (!style.value()) {
    return 0;
  }
  const formulon::ShapeEffectiveStyle& s = *style.value();
  TextStore& store = fresh_read_scratch(wb);
  ScratchSink sink{store, fresh_arena(wb, &fm_workbook_t::color_transform_scratch)};
  out->fill = chart_fill_to_c(s.fill, sink);
  out->line = chart_line_to_c(s.line, sink);
  out->font_scheme = font_scheme_to_c(s.font_scheme);
  out->font_color = drawing_color_to_c(std::optional<formulon::DrawingColor>(s.font_color), sink);
  out->font_size_pt = s.font_size_pt;
  *out_present = 1;
  return 0;
}
