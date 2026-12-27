//
// C ABI - external links enumeration (`xl/externalLinks/`).

#include <cstdint>
#include <string>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/enum_map.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "styles.h"
#include "utils/error.h"
#include "workbook.h"

using formulon::c_api::parts::c_str_or_null;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::to_c;

extern "C" fm_status_t fm_workbook_get_external_link_count(const fm_workbook_t* wb, size_t* out_count) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_count}); rc != 0) {
    return rc;
  }
  *out_count = wb->workbook().external_links().size();
  return 0;
}

extern "C" fm_status_t fm_workbook_get_external_link_at(const fm_workbook_t* wb, size_t external_link_index,
                                                        fm_external_link_info_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  const auto& links = wb->workbook().external_links();
  if (auto rc = check_index(external_link_index, links.size(), "external_link_index"); rc != 0) {
    return rc;
  }
  const formulon::ExternalLinkRecord& rec = links[external_link_index];
  out->book_number = rec.index;
  out->rel_id = rec.rel_id.c_str();
  out->part_path = rec.part_path.c_str();
  out->target = c_str_or_null(rec.target);
  out->target_external = rec.target_external ? 1 : 0;
  out->kind = to_c(rec.kind);
  return 0;
}
