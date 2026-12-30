//
// Conversion between `fm_cf_rule_t` and the model's `cf::CFRule`, shared by the
// getters, the add and the updates in cf_mutate.cpp.

#ifndef FORMULON_C_API_PARTS_CF_RULE_RECORD_H_
#define FORMULON_C_API_PARTS_CF_RULE_RECORD_H_

#include <cstddef>
#include <string>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "cf/cf_types.h"
#include "workbook.h"

namespace formulon {
namespace c_api {
namespace parts {

/// Materialises a `cf::CFRule` onto the wire-format `fm_cf_rule_t`.
/// All non-engaged variant fields are zero-initialised first so callers
/// observe deterministic defaults.
///
/// Every pointer field points into the handle's CF arenas, never into the
/// model. Pointing at the model would tie the record's lifetime to the
/// block, and the ABI's only edit path removes that block while the caller
/// still holds the record. Copying costs one pass over a rule's strings and
/// ranges; it buys a record that only the next `fm_sheet_get_cf_rule_at`
/// invalidates. Each array is adopted as one finished block whose address
/// does not move as later payloads are adopted, so a rule engaging more
/// than one visual payload cannot invalidate a pointer already written
/// into `*out`.
void fill_rule(const formulon::Workbook& wb, const formulon::cf::ConditionalFormat& block,
               const formulon::cf::CFRule& rule, std::size_t dxf_count, BorrowedStringArena& text_arena,
               BorrowedArrayArena<fm_cell_rect_t>& range_arena, BorrowedArrayArena<fm_cfvo_t>& cfvo_arena,
               BorrowedArrayArena<fm_color_t>& color_arena, BorrowedArrayArena<fm_cf_icon_t>& icon_arena,
               fm_cf_rule_t* out);

/// Rejects a colour of the engaged payloads that `check_color` refuses. The
/// colour-scale array is scanned only in the shape `copy_color_scale_payload` accepts.
fm_status_t check_payload_colors(const fm_cf_rule_t& rule, const std::string& path);

/// The formulas an update keeps: each is carried over from `rule` as stored,
/// unchecked, as a loaded rule's are. An add keeps none.
struct KeptFormulas {
  const formulon::cf::CFRule* rule = nullptr;
  bool formula1 = false;
  bool formula2 = false;
  bool color_scale_thresholds = false;
  bool data_bar_min = false;
  bool data_bar_max = false;
  bool icon_floor = false;
  bool icon_thresholds = false;
};

/// Builds the model rule a validated record states, over `sqref`, except for
/// its id and priority, which the callers assign. The formulas `kept` names
/// come from its rule unchecked; the others are checked, and the callers store
/// them with `ingest_rule_formulas` once nothing else can refuse.
fm_status_t build_rule(fm_workbook_t* wb, const fm_cf_rule_t& rule, const std::string& path,
                       const std::vector<formulon::cf::CFCellRange>& sqref, const KeptFormulas& kept,
                       formulon::cf::CFRule* out_rule);

/// Stores the formulas a checked rule enters the way files carry them (see
/// `ingest_entered_formula`). It binds the books they name, so it runs once
/// nothing can refuse the call.
void ingest_rule_formulas(fm_workbook_t* wb, const fm_cf_rule_t& rule, const KeptFormulas& kept,
                          formulon::cf::CFRule* out_rule);

/// The model ranges of a record's `ranges`.
std::vector<formulon::cf::CFCellRange> sqref_from_c(const fm_cell_rect_t* ranges, std::size_t count);

}  // namespace parts
}  // namespace c_api
}  // namespace formulon

#endif  // FORMULON_C_API_PARTS_CF_RULE_RECORD_H_
