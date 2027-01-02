//
// C ABI - conditional-format mutation surface.
//
// Each rule lives inside a `<conditionalFormatting>` block. The mutation
// API exposes a flattened, per-rule view: `fm_sheet_get_cf_rule_count` totals
// rules across all blocks, `fm_sheet_get_cf_rule_at` reaches into the
// containing block to surface its sqref. Adds always create a fresh
// single-rule block to keep insertion order deterministic and avoid
// merging with semantically distinct sqref unions; removes prune the
// block too when its rule list goes empty.
//
// Removals and clears also reconcile the sheet's raw worksheet-level
// `<extLst>` x14 overlay (see `io/cf_overlay.h`): the save path re-emits
// that overlay verbatim, so any `<x14:cfRule id="{GUID}">` whose legacy
// counterpart was just removed must be pruned here or the deleted rule
// resurfaces on reopen. Adds never remove a model rule and therefore
// cannot orphan an overlay entry.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <iterator>
#include <limits>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_set>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/cf_rule_patch.h"
#include "c_api/parts/cf_rule_record.h"
#include "c_api/parts/common.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "cf/cf_types.h"
#include "cf/cf_x14_id.h"
#include "io/cf_overlay.h"
#include "io/styles_writer.h"
#include "io/xlsb/cf_records.h"
#include "utils/error.h"
#include "utils/strings.h"
#include "workbook.h"

using formulon::c_api::BorrowedArrayArena;
using formulon::c_api::BorrowedStringArena;
using formulon::c_api::parts::build_rule;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_payload_colors;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_update_patch;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::fill_rule;
using formulon::c_api::parts::finish_xml_edit;
using formulon::c_api::parts::fresh_arena;
using formulon::c_api::parts::has_derived_formula;
using formulon::c_api::parts::ingest_rule_formulas;
using formulon::c_api::parts::invalid_argument;
using formulon::c_api::parts::invalid_argument_at;
using formulon::c_api::parts::KeptFormulas;
using formulon::c_api::parts::member_path;
using formulon::c_api::parts::merge_update_patch;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::prepare_dxf;
using formulon::c_api::parts::PreparedNumFmt;
using formulon::c_api::parts::quoted_context;
using formulon::c_api::parts::register_dxf_num_fmt;
using formulon::c_api::parts::reset_record;
using formulon::c_api::parts::SheetUse;
using formulon::c_api::parts::sqref_from_c;
using formulon::c_api::parts::validate;

namespace {

// Walks the sheet's `conditional_formats` vector and resolves the
// `flat_index`-th rule into the (block_index, rule_index) pair. Returns
// 0 on success; the `check_index` error when `flat_index` is past the end.
fm_status_t resolve_flat_index(const std::vector<formulon::cf::ConditionalFormat>& blocks, std::size_t flat_index,
                               std::size_t* out_block, std::size_t* out_rule) {
  std::size_t cursor = 0;
  for (std::size_t b = 0; b < blocks.size(); ++b) {
    const auto& block = blocks[b];
    if (flat_index < cursor + block.rules.size()) {
      *out_block = b;
      *out_rule = flat_index - cursor;
      return 0;
    }
    cursor += block.rules.size();
  }
  return check_index(flat_index, cursor, "cf_rule_index");
}

// The id of every rule, per block: the stored one, or for a rule that stores none (a model-built rule, a file
// without x14 ids) the session id the workbook keeps for it, which no edit of the rule or its neighbours changes.
std::vector<std::vector<std::string>> effective_rule_ids(const formulon::Workbook& workbook, std::size_t sheet_index) {
  const auto& blocks = workbook.sheet(sheet_index).conditional_formats();
  std::unordered_set<std::string> stored;
  for (const auto& block : blocks) {
    for (const auto& rule : block.rules) {
      if (!rule.id.empty()) {
        stored.insert(formulon::strings::to_ascii_upper(rule.id));
      }
    }
  }
  std::vector<std::vector<std::string>> ids;
  ids.reserve(blocks.size());
  for (std::size_t b = 0; b < blocks.size(); ++b) {
    auto& row = ids.emplace_back();
    for (std::size_t r = 0; r < blocks[b].rules.size(); ++r) {
      const formulon::cf::CFRule& rule = blocks[b].rules[r];
      if (!rule.id.empty()) {
        row.push_back(rule.id);
        continue;
      }
      std::string id = formulon::cf::session_rule_id(workbook.cf_rule_runtime_id(sheet_index, b, r));
      // A stored id that matches in any case draws a fresh session id instead; session ids are upper case.
      while (stored.count(id) != 0U) {
        rule.runtime_id.assign(workbook.allocate_runtime_id());
        id = formulon::cf::session_rule_id(rule.runtime_id.value());
      }
      row.push_back(std::move(id));
    }
  }
  return ids;
}

// Resolves the rule whose id is `id` (hex digits in either case) into its
// (block_index, rule_index) pair; `kNotFound` when no rule of the sheet has it
// (an empty id names no rule).
fm_status_t resolve_rule_id(const formulon::Workbook& workbook, std::size_t sheet_index, const char* id,
                            std::size_t* out_block, std::size_t* out_rule) {
  const auto ids = effective_rule_ids(workbook, sheet_index);
  for (std::size_t b = 0; b < ids.size() && id[0] != '\0'; ++b) {
    for (std::size_t r = 0; r < ids[b].size(); ++r) {
      if (formulon::strings::case_insensitive_eq(ids[b][r], id)) {
        *out_block = b;
        *out_rule = r;
        return 0;
      }
    }
  }
  return formulon::c_api::parts::not_found("no conditional-format rule has that id", quoted_context("id", id));
}

// Resolves the rule at flat position `index` (the order `fm_sheet_get_cf_rule_at`
// lists) into its (block_index, rule_index) pair; the `check_index` error past
// the end.
fm_status_t resolve_rule_index(const std::vector<formulon::cf::ConditionalFormat>& blocks, std::size_t index,
                               std::size_t* out_block, std::size_t* out_rule) {
  return resolve_flat_index(blocks, index, out_block, out_rule);
}

}  // namespace

namespace {

// Refills the CF arenas and writes `rule` into `out`.
void read_rule(const fm_workbook_t* wb, const formulon::cf::ConditionalFormat& block, const formulon::cf::CFRule& rule,
               const std::string& id, fm_cf_rule_t* out) {
  // The CF arenas are refreshed here and nowhere else, so the record stays
  // readable across CF mutations and across unrelated reads that recycle
  // `read_scratch`. Only a successful get reaches this point, so a rejected
  // call leaves the previous rule's storage intact.
  auto& text_arena = fresh_arena(wb, &fm_workbook_t::cf_text_scratch);
  auto& range_arena = fresh_arena(wb, &fm_workbook_t::cf_range_scratch);
  auto& cfvo_arena = fresh_arena(wb, &fm_workbook_t::cfvo_scratch);
  auto& color_arena = fresh_arena(wb, &fm_workbook_t::cf_color_scratch);
  auto& icon_arena = fresh_arena(wb, &fm_workbook_t::cf_icon_scratch);
  fill_rule(wb->workbook(), block, rule, wb->workbook().styles().dxfs.size(), text_arena, range_arena, cfvo_arena,
            color_arena, icon_arena, out);
  out->id = text_arena.emplace(id);
}

}  // namespace

extern "C" fm_status_t fm_sheet_get_cf_rule_count(const fm_workbook_t* wb, std::size_t sheet_index,
                                                  std::size_t* out_count) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_count}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  std::size_t total = 0;
  for (const auto& block : wb->workbook().sheet(sheet_index).conditional_formats()) {
    total += block.rules.size();
  }
  *out_count = total;
  return 0;
}

extern "C" fm_status_t fm_sheet_get_cf_rule_at(const fm_workbook_t* wb, std::size_t sheet_index, std::size_t idx,
                                               fm_cf_rule_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  const auto& blocks = wb->workbook().sheet(sheet_index).conditional_formats();
  std::size_t b = 0;
  std::size_t r = 0;
  if (auto rc = resolve_flat_index(blocks, idx, &b, &r); rc != 0) {
    return rc;
  }
  read_rule(wb, blocks[b], blocks[b].rules[r], effective_rule_ids(wb->workbook(), sheet_index)[b][r], out);
  return 0;
}

extern "C" fm_status_t fm_sheet_get_cf_rule(const fm_workbook_t* wb, std::size_t sheet_index, const char* id,
                                            std::int32_t* out_present, fm_cf_rule_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (id == nullptr || out_present == nullptr || out == nullptr) {
    return null_argument(id == nullptr ? "id" : (out_present == nullptr ? "out_present" : "out"));
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  if (auto rc = formulon::c_api::parts::check_utf8({id}); rc != 0) {
    return rc;
  }
  const auto& blocks = wb->workbook().sheet(sheet_index).conditional_formats();
  std::size_t b = 0;
  std::size_t r = 0;
  if (resolve_rule_id(wb->workbook(), sheet_index, id, &b, &r) != 0) {
    clear_last_error();
    reset_record(out);
    *out_present = 0;
    return 0;
  }
  read_rule(wb, blocks[b], blocks[b].rules[r], effective_rule_ids(wb->workbook(), sheet_index)[b][r], out);
  *out_present = 1;
  return 0;
}

namespace {

// The rule's priority: the caller's when positive, else one past the sheet's
// highest.
fm_status_t assign_priority(const fm_cf_rule_t& rule, const std::string& path, const formulon::Workbook& workbook,
                            std::size_t sheet_index, formulon::cf::CFRule* out) {
  const formulon::Sheet& sheet = workbook.sheet(sheet_index);
  if (rule.priority > 0) {
    out->priority = rule.priority;
    return 0;
  }
  std::int32_t max_priority = 0;
  for (const auto& block : sheet.conditional_formats()) {
    for (const auto& existing : block.rules) {
      if (existing.priority > max_priority) {
        max_priority = existing.priority;
      }
    }
  }
  // Rules kept outside the model hold priorities of the same space.
  max_priority = std::max(max_priority, formulon::io::retained_cf_priority(workbook, sheet_index));
  if (max_priority == std::numeric_limits<std::int32_t>::max()) {
    return invalid_argument_at(member_path(path, "priority"), " cannot be auto-assigned past the maximum",
                               "max_existing_priority=" + std::to_string(max_priority));
  }
  out->priority = max_priority + 1;
  return 0;
}

// The rule's id: the caller's (stored upper case) when given, else one derived
// from the priority so add-then-list is deterministic. A caller's id that the
// sheet already holds, stored or synthesised, is refused.
fm_status_t assign_id(const fm_cf_rule_t& rule, const formulon::Workbook& workbook, std::size_t sheet_index,
                      formulon::cf::CFRule* out) {
  std::unordered_set<std::string> used_ids;
  for (const auto& row : effective_rule_ids(workbook, sheet_index)) {
    used_ids.insert(row.begin(), row.end());
  }
  if (rule.id != nullptr) {
    // Already checked against the `ST_Guid` shape by `validate`; a GUID's hex digits match in either case.
    for (const auto& used : used_ids) {
      if (formulon::strings::case_insensitive_eq(used, rule.id)) {
        return formulon::c_api::parts::set_binding_error(formulon::FormulonErrorCode::kAlreadyExists,
                                                         "rule id already in use on the sheet",
                                                         quoted_context("id", rule.id));
      }
    }
    out->id = formulon::strings::to_ascii_upper(rule.id);
    return 0;
  }
  out->id = formulon::cf::x14_rule_id(sheet_index, static_cast<std::uint32_t>(out->priority), used_ids);
  return 0;
}

}  // namespace

extern "C" fm_status_t fm_sheet_add_cf_rule(fm_workbook_t* wb, std::size_t sheet_index, const fm_cf_rule_t* rule,
                                            const char** out_cf_rule_id) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (rule == nullptr) {
    return null_argument("rule");
  }
  if (out_cf_rule_id == nullptr) {
    return null_argument("out_cf_rule_id");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*rule); rc != 0) {
    return rc;
  }
  if (auto rc = validate(*rule, "rule"); rc != 0) {
    return rc;
  }
  if (auto rc = check_payload_colors(*rule, "rule"); rc != 0) {
    return rc;
  }
  if (rule->format != nullptr && rule->has_dxf_index != 0) {
    return invalid_argument("rule.format must not be given with rule.dxf_index");
  }
  formulon::DifferentialFormat format;
  std::optional<PreparedNumFmt> format_num_fmt;
  if (rule->format != nullptr) {
    if (auto rc = prepare_dxf(wb->workbook(), rule->format, "rule.format", &format, &format_num_fmt); rc != 0) {
      return rc;
    }
  }

  formulon::cf::ConditionalFormat new_block;
  new_block.sqref = sqref_from_c(rule->ranges, rule->range_count);

  formulon::cf::CFRule out_rule;
  if (auto rc = assign_priority(*rule, "rule", wb->workbook(), sheet_index, &out_rule); rc != 0) {
    return rc;
  }
  if (auto rc = build_rule(wb, *rule, "rule", new_block.sqref, KeptFormulas{}, &out_rule); rc != 0) {
    return rc;
  }
  if (auto rc = assign_id(*rule, wb->workbook(), sheet_index, &out_rule); rc != 0) {
    return rc;
  }
  if (auto rc = finish_xml_edit(); rc != 0) {
    return rc;
  }
  if (rule->format != nullptr) {
    // Registered last, once every check has passed; a passed prepare leaves nothing for it to refuse.
    if (auto rc = register_dxf_num_fmt(wb->workbook(), format_num_fmt, &format); rc != 0) {
      return rc;
    }
    out_rule.dxf_id = formulon::io::intern_dxf(wb->workbook().mutable_styles(), std::move(format));
  }
  ingest_rule_formulas(wb, *rule, KeptFormulas{}, &out_rule);

  const std::string stored_id = out_rule.id;
  new_block.rules.push_back(std::move(out_rule));
  wb->workbook().sheet(sheet_index).mutable_conditional_formats().push_back(std::move(new_block));
  *out_cf_rule_id = formulon::c_api::parts::publish_scratch(wb, stored_id);
  return 0;
}

namespace {

// The stored formulas an update carries over: those the patch does not set.
KeptFormulas kept_formulas(const fm_cf_rule_patch_t& patch, const formulon::cf::CFRule& current) {
  const fm_cf_color_scale_patch_t& cs = patch.color_scale;
  const fm_cf_data_bar_patch_t& db = patch.data_bar;
  const fm_cf_icon_set_patch_t& is = patch.icon_set;
  KeptFormulas kept;
  kept.rule = &current;
  kept.formula1 = patch.formula1_op == FM_PATCH_OP_KEEP && !has_derived_formula(current.type);
  kept.formula2 = patch.formula2_op == FM_PATCH_OP_KEEP;
  kept.color_scale_thresholds = current.color_scale.has_value() && cs.thresholds_op == FM_PATCH_OP_KEEP;
  kept.data_bar_min = current.data_bar.has_value() && db.min_op == FM_PATCH_OP_KEEP;
  kept.data_bar_max = current.data_bar.has_value() && db.max_op == FM_PATCH_OP_KEEP;
  kept.icon_floor = current.icon_set.has_value() && is.floor_op == FM_PATCH_OP_KEEP;
  kept.icon_thresholds = current.icon_set.has_value() && is.thresholds_op == FM_PATCH_OP_KEEP;
  return kept;
}

// Puts `updated` at (block_index, rule_pos). Ranges other than its block's also go into
// its x14 payload, and the rule moves into a block of its own unless it is the block's only rule.
void place_updated_rule(formulon::Sheet& sheet, std::size_t block_index, std::size_t rule_pos,
                        const std::vector<formulon::cf::CFCellRange>& sqref, formulon::cf::CFRule updated) {
  auto& blocks = sheet.mutable_conditional_formats();
  formulon::cf::ConditionalFormat& block = blocks[block_index];
  if (sqref == block.sqref) {
    block.rules[rule_pos] = std::move(updated);
    return;
  }
  // The rule's x14 payload names its ranges too; the writer re-emits a captured payload as it stands.
  sheet.set_ext_lst_xml(formulon::io::place_x14_cf_rule(sheet.ext_lst_xml(), updated.id, sqref));
  if (block.rules.size() == 1U) {
    block.sqref = sqref;
    block.rules[0] = std::move(updated);
    return;
  }
  // The block's other rules keep its ranges: the rule moves into a block of
  // its own between the rules before it and the rules after it, so the
  // flattened order does not change.
  // Moved, not copied: a copied rule has no session id (utils/runtime_id.h).
  formulon::cf::ConditionalFormat original = std::move(block);
  std::vector<formulon::cf::ConditionalFormat> pieces;
  const auto rule_it = original.rules.begin() + static_cast<std::ptrdiff_t>(rule_pos);
  if (rule_pos > 0U) {
    formulon::cf::ConditionalFormat head = original;
    head.rules.assign(std::make_move_iterator(original.rules.begin()), std::make_move_iterator(rule_it));
    pieces.push_back(std::move(head));
  }
  formulon::cf::ConditionalFormat middle;
  middle.sqref = sqref;
  middle.pivot_scope = original.pivot_scope;
  if (rule_pos == 0U) {
    middle.ext_lst_raw = original.ext_lst_raw;
  }
  middle.rules.push_back(std::move(updated));
  pieces.push_back(std::move(middle));
  if (rule_it + 1 != original.rules.end()) {
    formulon::cf::ConditionalFormat tail = original;
    tail.ext_lst_raw.reset();
    tail.rules.assign(std::make_move_iterator(rule_it + 1), std::make_move_iterator(original.rules.end()));
    pieces.push_back(std::move(tail));
  }
  blocks.erase(blocks.begin() + static_cast<std::ptrdiff_t>(block_index));
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(block_index), std::make_move_iterator(pieces.begin()),
                std::make_move_iterator(pieces.end()));
}

}  // namespace

namespace {

// Applies `patch` to the rule at (block_index, rule_pos) of the sheet.
fm_status_t update_resolved(fm_workbook_t* wb, std::size_t sheet_index, std::size_t block_index, std::size_t rule_pos,
                            const fm_cf_rule_patch_t* patch) {
  formulon::Workbook& workbook = wb->workbook();
  formulon::Sheet& sheet = workbook.sheet(sheet_index);
  const formulon::cf::ConditionalFormat& current_block = sheet.conditional_formats()[block_index];
  const formulon::cf::CFRule& current = current_block.rules[rule_pos];
  if (auto rc = check_update_patch(*patch, current); rc != 0) {
    return rc;
  }
  // The merged record: the rule as it reads today, with every SET / CLEAR
  // applied. It goes through the checks and the builder `fm_sheet_add_cf_rule`
  // uses, over local storage so the caller's read record stays valid.
  BorrowedStringArena text_arena;
  BorrowedArrayArena<fm_cell_rect_t> range_arena;
  BorrowedArrayArena<fm_cfvo_t> cfvo_arena;
  BorrowedArrayArena<fm_color_t> color_arena;
  BorrowedArrayArena<fm_cf_icon_t> icon_arena;
  fm_cf_rule_t merged{};
  merged.struct_size = sizeof(fm_cf_rule_t);
  fill_rule(workbook, current_block, current, workbook.styles().dxfs.size(), text_arena, range_arena, cfvo_arena,
            color_arena, icon_arena, &merged);
  merged.id = nullptr;
  merge_update_patch(*patch, current.type, &merged);

  if (auto rc = validate(merged, ""); rc != 0) {
    return rc;
  }
  if (auto rc = check_payload_colors(merged, ""); rc != 0) {
    return rc;
  }
  formulon::cf::CFRule updated;
  const std::vector<formulon::cf::CFCellRange> sqref = sqref_from_c(merged.ranges, merged.range_count);
  if (patch->priority_op == FM_PATCH_OP_SET) {
    if (auto rc = assign_priority(merged, "", wb->workbook(), sheet_index, &updated); rc != 0) {
      return rc;
    }
  } else {
    updated.priority = current.priority;
  }
  // A formula the patch does not set is carried over as stored: an update
  // checks only what it writes, as the validation update does.
  const KeptFormulas kept = kept_formulas(*patch, current);
  if (auto rc = build_rule(wb, merged, "", sqref, kept, &updated); rc != 0) {
    return rc;
  }
  ingest_rule_formulas(wb, merged, kept, &updated);
  updated.id = current.id;
  updated.runtime_id.assign(current.runtime_id.value());
  updated.ext_lst_raw = current.ext_lst_raw;
  // A stored index the styles table cannot resolve reads as absent; an
  // untouched one stays as stored.
  if (patch->dxf_index_op == FM_PATCH_OP_KEEP) {
    updated.dxf_id = current.dxf_id;
  }
  // The record has no member for this request; it stays until the negative border itself is patched.
  if (updated.data_bar.has_value() && current.data_bar.has_value() &&
      patch->data_bar.negative_border_op == FM_PATCH_OP_KEEP) {
    updated.data_bar->borderless_negative_border = current.data_bar->borderless_negative_border;
  }

  // Every check passed; below only the x14 payload can fail, for lack of memory, and then stays as it was.
  place_updated_rule(sheet, block_index, rule_pos, sqref, std::move(updated));
  return finish_xml_edit();
}

// Removes the rule at (b, r) of the sheet and prunes what it leaves behind.
fm_status_t remove_resolved(fm_workbook_t* wb, std::size_t sheet_index, std::size_t b, std::size_t r) {
  auto& sheet = wb->workbook().sheet(sheet_index);
  const auto without_rule = [b, r](std::vector<formulon::cf::ConditionalFormat>& blocks) {
    auto& rules = blocks[b].rules;
    rules.erase(rules.begin() + static_cast<std::ptrdiff_t>(r));
    if (rules.empty()) {
      blocks.erase(blocks.begin() + static_cast<std::ptrdiff_t>(b));
    }
  };
  // Keep the raw x14 overlay in step with the model so the writer's
  // verbatim re-emission cannot resurrect the removed rule.
  auto kept = sheet.conditional_formats();
  without_rule(kept);
  std::string overlay = formulon::io::reconcile_x14_cf_overlay(sheet.ext_lst_xml(), kept);
  if (auto rc = finish_xml_edit(); rc != 0) {
    return rc;
  }
  // A copied rule has lost its session id, so the sheet's own list is edited.
  without_rule(sheet.mutable_conditional_formats());
  sheet.set_ext_lst_xml(std::move(overlay));
  return 0;
}

}  // namespace

extern "C" fm_status_t fm_sheet_update_cf_rule(fm_workbook_t* wb, std::size_t sheet_index, const char* id,
                                               const fm_cf_rule_patch_t* patch) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (id == nullptr || patch == nullptr) {
    return null_argument(id == nullptr ? "id" : "patch");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*patch); rc != 0) {
    return rc;
  }
  if (auto rc = formulon::c_api::parts::check_utf8({id}); rc != 0) {
    return rc;
  }
  std::size_t block_index = 0;
  std::size_t rule_pos = 0;
  if (auto rc = resolve_rule_id(wb->workbook(), sheet_index, id, &block_index, &rule_pos); rc != 0) {
    return rc;
  }
  return update_resolved(wb, sheet_index, block_index, rule_pos, patch);
}

extern "C" fm_status_t fm_sheet_update_cf_rule_at(fm_workbook_t* wb, std::size_t sheet_index, std::size_t cf_rule_index,
                                                  const fm_cf_rule_patch_t* patch) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (patch == nullptr) {
    return null_argument("patch");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*patch); rc != 0) {
    return rc;
  }
  std::size_t block_index = 0;
  std::size_t rule_pos = 0;
  if (auto rc = resolve_rule_index(wb->workbook().sheet(sheet_index).conditional_formats(), cf_rule_index, &block_index,
                                   &rule_pos);
      rc != 0) {
    return rc;
  }
  return update_resolved(wb, sheet_index, block_index, rule_pos, patch);
}

extern "C" fm_status_t fm_sheet_remove_cf_rule(fm_workbook_t* wb, std::size_t sheet_index, const char* id) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (id == nullptr) {
    return null_argument("id");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = formulon::c_api::parts::check_utf8({id}); rc != 0) {
    return rc;
  }
  std::size_t b = 0;
  std::size_t r = 0;
  if (auto rc = resolve_rule_id(wb->workbook(), sheet_index, id, &b, &r); rc != 0) {
    return rc;
  }
  return remove_resolved(wb, sheet_index, b, r);
}

extern "C" fm_status_t fm_sheet_remove_cf_rule_at(fm_workbook_t* wb, std::size_t sheet_index,
                                                  std::size_t cf_rule_index) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  std::size_t b = 0;
  std::size_t r = 0;
  if (auto rc = resolve_rule_index(wb->workbook().sheet(sheet_index).conditional_formats(), cf_rule_index, &b, &r);
      rc != 0) {
    return rc;
  }
  return remove_resolved(wb, sheet_index, b, r);
}

extern "C" fm_status_t fm_sheet_set_cf_rule_priority_at(fm_workbook_t* wb, std::size_t sheet_index,
                                                        std::size_t cf_rule_index, std::int32_t priority) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  formulon::Sheet& sheet = wb->workbook().sheet(sheet_index);
  std::size_t block_index = 0;
  std::size_t rule_pos = 0;
  if (auto rc = resolve_rule_index(sheet.conditional_formats(), cf_rule_index, &block_index, &rule_pos); rc != 0) {
    return rc;
  }
  if (priority < 1) {
    return invalid_argument("priority must be at least 1", "priority=" + std::to_string(priority));
  }
  const formulon::cf::CFRule* target = &sheet.conditional_formats()[block_index].rules[rule_pos];
  // Every check runs before the first write.
  constexpr std::int32_t kMaxPriority = std::numeric_limits<std::int32_t>::max();
  for (const auto& block : sheet.conditional_formats()) {
    for (const auto& rule : block.rules) {
      if (&rule != target && rule.priority == kMaxPriority) {
        return invalid_argument("priority cannot shift past the maximum", "priority=" + std::to_string(priority));
      }
    }
  }
  const auto x14_max = formulon::io::max_x14_cf_priority(sheet.ext_lst_xml());
  if (!x14_max.has_value()) {
    return formulon::c_api::parts::precondition_failed("retained conditional-format rules cannot be read");
  }
  if (*x14_max == kMaxPriority) {
    return invalid_argument("priority cannot shift past the maximum", "priority=" + std::to_string(priority));
  }
  auto shifted_ext = formulon::io::shift_x14_cf_priorities(sheet.ext_lst_xml(), priority);
  if (!shifted_ext.has_value()) {
    return formulon::c_api::parts::precondition_failed("retained conditional-format rules cannot be read");
  }
  std::int64_t tail_max = 0;
  if (!formulon::io::xlsb::retained_cf_priority_max(wb->workbook(), sheet_index, &tail_max) || tail_max >= priority) {
    return formulon::c_api::parts::precondition_failed(
        "a retained conditional-format record would keep its priority",
        "priority=" + std::to_string(priority) + " retained_max=" + std::to_string(tail_max));
  }

  if (auto rc = finish_xml_edit(); rc != 0) {
    return rc;
  }

  auto& blocks = sheet.mutable_conditional_formats();
  for (auto& block : blocks) {
    for (auto& rule : block.rules) {
      if (&rule != target && rule.priority >= priority) {
        ++rule.priority;
      }
    }
  }
  blocks[block_index].rules[rule_pos].priority = priority;
  sheet.set_ext_lst_xml(std::move(*shifted_ext));
  return 0;
}

extern "C" fm_status_t fm_sheet_clear_cf_rules(fm_workbook_t* wb, std::size_t sheet_index) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  auto& sheet = wb->workbook().sheet(sheet_index);
  // With no model rules left, every id-bearing x14 overlay entry is a
  // dangling reference; reconciliation prunes them all.
  sheet.set_ext_lst_xml(formulon::io::reconcile_x14_cf_overlay(sheet.ext_lst_xml(), {}));
  if (auto rc = finish_xml_edit(); rc != 0) {
    return rc;
  }
  sheet.mutable_conditional_formats().clear();
  return 0;
}
