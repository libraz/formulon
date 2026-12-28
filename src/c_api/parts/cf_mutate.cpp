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
#include "c_api/parts/common.h"
#include "c_api/parts/enum_map.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "cf/cf_authoring.h"
#include "cf/cf_rule_traits.h"
#include "cf/cf_types.h"
#include "cf/cf_x14_id.h"
#include "io/cf_overlay.h"
#include "io/styles_writer.h"
#include "io/xlsb/cf_records.h"
#include "parser/formula_prefix.h"
#include "utils/error.h"
#include "utils/strings.h"
#include "workbook.h"

using formulon::c_api::BorrowedArrayArena;
using formulon::c_api::BorrowedStringArena;
using formulon::c_api::parts::cf_operator_from_c;
using formulon::c_api::parts::cf_rule_member;
using formulon::c_api::parts::check_color;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_patch_op;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_stored_formula;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::color_spec_from_c;
using formulon::c_api::parts::color_spec_to_c;
using formulon::c_api::parts::data_bar_axis_position_from_c;
using formulon::c_api::parts::data_bar_direction_from_c;
using formulon::c_api::parts::date_period_from_c;
using formulon::c_api::parts::element_path;
using formulon::c_api::parts::fresh_arena;
using formulon::c_api::parts::ingest_entered_formula;
using formulon::c_api::parts::invalid_argument;
using formulon::c_api::parts::kIconSetNameTokens;
using formulon::c_api::parts::member_path;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::null_field;
using formulon::c_api::parts::ordinal_of;
using formulon::c_api::parts::prepare_dxf;
using formulon::c_api::parts::PreparedNumFmt;
using formulon::c_api::parts::quoted_context;
using formulon::c_api::parts::register_dxf_num_fmt;
using formulon::c_api::parts::reset_record;
using formulon::c_api::parts::SheetUse;
using formulon::c_api::parts::text_or_empty;
using formulon::c_api::parts::to_c;
using formulon::c_api::parts::token_of;
using formulon::c_api::parts::tristate_of;
using formulon::c_api::parts::validate;
using formulon::c_api::parts::with_formula_prefix;

// `fm_cell_rect_t` mirrors `cf::CFCellRange`, so the model's range
// vector copies into the getter's arena as one memcpy and the wire type
// needs no per-field repacking.
static_assert(sizeof(fm_cell_rect_t) == sizeof(formulon::cf::CFCellRange),
              "fm_cell_rect_t / cf::CFCellRange size mismatch");
static_assert(alignof(fm_cell_rect_t) == alignof(formulon::cf::CFCellRange),
              "fm_cell_rect_t / cf::CFCellRange align mismatch");
static_assert(offsetof(fm_cell_rect_t, first_row) == offsetof(formulon::cf::CFCellRange, first),
              "cell rect field first_row layout mismatch");
static_assert(offsetof(fm_cell_rect_t, last_row) == offsetof(formulon::cf::CFCellRange, last),
              "cell rect field last_row layout mismatch");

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

// A theme / indexed / auto colour keeps its kind; a literal one reads as
// `FM_COLOR_KIND_RGB`, or `FM_COLOR_KIND_NONE` when all four channels are zero.
fm_color_t cf_color_to_c(const formulon::cf::Color& color) {
  if (color.is_symbolic()) {
    return color_spec_to_c(color.spec);
  }
  const std::uint32_t argb = (static_cast<std::uint32_t>(color.a) << 24U) |
                             (static_cast<std::uint32_t>(color.r) << 16U) |
                             (static_cast<std::uint32_t>(color.g) << 8U) | static_cast<std::uint32_t>(color.b);
  return color_spec_to_c(formulon::ColorSpec{}, argb);
}

fm_cfvo_t from_cfvo(const formulon::Workbook& wb, const formulon::cf::CfValueObject& src,
                    BorrowedStringArena& text_arena) {
  fm_cfvo_t out{};
  out.type = static_cast<std::int32_t>(src.type);
  out.gte = tristate_of(src.gte);
  if (!src.value.empty()) {
    out.value = text_arena.emplace(
        formulon::cf::cfvo_holds_formula(src)
            ? with_formula_prefix(formulon::parser::spell_names_for_display(wb.spell_book_qualifiers(src.value)))
            : src.value);
  }
  return out;
}

// Materialises a `cf::CFRule` onto the wire-format `fm_cf_rule_t`.
// All non-engaged variant fields are zero-initialised first so callers
// observe deterministic defaults.
//
// Every pointer field points into the handle's CF arenas, never into the
// model. Pointing at the model would tie the record's lifetime to the
// block, and the ABI's only edit path removes that block while the caller
// still holds the record. Copying costs one pass over a rule's strings and
// ranges; it buys a record that only the next `fm_sheet_get_cf_rule_at`
// invalidates. Each array is adopted as one finished block whose address
// does not move as later payloads are adopted, so a rule engaging more
// than one visual payload cannot invalidate a pointer already written
// into `*out`.
void fill_rule(const formulon::Workbook& wb, const formulon::cf::ConditionalFormat& block,
               const formulon::cf::CFRule& rule, std::size_t dxf_count, BorrowedStringArena& text_arena,
               BorrowedArrayArena<fm_cell_rect_t>& range_arena, BorrowedArrayArena<fm_cfvo_t>& cfvo_arena,
               BorrowedArrayArena<fm_color_t>& color_arena, BorrowedArrayArena<fm_cf_icon_t>& icon_arena,
               fm_cf_rule_t* out) {
  reset_record(out);
  out->id = text_arena.emplace(rule.id);
  out->type = static_cast<std::int32_t>(rule.type);
  out->priority = rule.priority;
  out->stop_if_true = rule.stop_if_true ? 1 : 0;
  // A `dxf_id` the styles table cannot resolve is reported as absent
  // rather than handed out. The header calls this field an index into
  // `styles.dxfs[]`, so surfacing an unresolvable one would give the
  // caller a value `fm_workbook_get_dxf_at` rejects and break the only edit
  // path the ABI offers - get a rule, remove it, add the amended record
  // back - since `fm_sheet_add_cf_rule` refuses the same index.
  if (rule.dxf_id.has_value() && static_cast<std::size_t>(*rule.dxf_id) < dxf_count) {
    out->has_dxf_index = 1;
    out->dxf_index = *rule.dxf_id;
  }
  // `cf::CFCellRange` and `fm_cell_rect_t` are layout-identical (see the
  // static_asserts above), so the block's ranges copy across as one memcpy.
  if (!block.sqref.empty()) {
    const auto* first = reinterpret_cast<const fm_cell_rect_t*>(block.sqref.data());
    out->ranges = range_arena.adopt(std::vector<fm_cell_rect_t>(first, first + block.sqref.size()));
  }
  out->range_count = static_cast<std::uint32_t>(block.sqref.size());
  out->formula1 = rule.formula1.has_value()
                      ? text_arena.emplace(with_formula_prefix(
                            formulon::parser::spell_names_for_display(wb.spell_book_qualifiers(*rule.formula1))))
                      : nullptr;
  out->formula2 = rule.formula2.has_value()
                      ? text_arena.emplace(with_formula_prefix(
                            formulon::parser::spell_names_for_display(wb.spell_book_qualifiers(*rule.formula2))))
                      : nullptr;
  if (rule.op.has_value()) {
    out->has_op = 1;
    out->op = static_cast<std::int32_t>(to_c(*rule.op));
  }
  if (rule.rank.has_value()) {
    out->has_rank = 1;
    out->rank = *rule.rank;
  }
  out->percent = rule.percent ? 1 : 0;
  out->bottom = rule.bottom ? 1 : 0;
  out->above_average = tristate_of(rule.above_average);
  out->equal_average = rule.equal_average ? 1 : 0;
  if (rule.std_dev.has_value()) {
    out->has_std_dev = 1;
    out->std_dev = *rule.std_dev;
  }
  out->text = rule.text.has_value() ? text_arena.emplace(*rule.text) : nullptr;
  if (rule.time_period.has_value()) {
    out->has_time_period = 1;
    out->time_period = static_cast<std::int32_t>(to_c(*rule.time_period));
  }
  if (rule.color_scale.has_value()) {
    const auto& spec = *rule.color_scale;
    const std::size_t count = std::min(spec.thresholds.size(), spec.colors.size());
    std::vector<fm_cfvo_t> thresholds;
    std::vector<fm_color_t> colors;
    thresholds.reserve(count);
    colors.reserve(count);
    for (std::size_t i = 0; i < count; ++i) {
      thresholds.push_back(from_cfvo(wb, spec.thresholds[i], text_arena));
      colors.push_back(cf_color_to_c(spec.colors[i]));
    }
    out->color_scale_thresholds = cfvo_arena.adopt(std::move(thresholds));
    out->color_scale_colors = color_arena.adopt(std::move(colors));
    out->color_scale_count = static_cast<std::uint32_t>(count);
  }
  if (rule.data_bar.has_value()) {
    const auto& spec = *rule.data_bar;
    out->has_data_bar = 1;
    out->data_bar_min = from_cfvo(wb, spec.min, text_arena);
    out->data_bar_max = from_cfvo(wb, spec.max, text_arena);
    out->data_bar_fill = cf_color_to_c(spec.fill);
    out->data_bar_show_value = tristate_of(spec.show_value);
    // Engage every flag so the record re-adds to the same spec.
    out->has_data_bar_min_length_pct = 1;
    out->data_bar_min_length_pct = spec.min_length_pct;
    out->has_data_bar_max_length_pct = 1;
    out->data_bar_max_length_pct = spec.max_length_pct;
    out->data_bar_gradient = tristate_of(spec.gradient);
    out->data_bar_axis_position = to_c(spec.axis_position);
    out->data_bar_negative_fill = cf_color_to_c(spec.negative_fill);
    if (spec.border.has_value()) {
      out->data_bar_border = cf_color_to_c(*spec.border);
    }
    if (spec.negative_border.has_value()) {
      out->data_bar_negative_border = cf_color_to_c(*spec.negative_border);
    }
    out->data_bar_axis_color = cf_color_to_c(spec.axis_color);
    out->data_bar_direction = to_c(spec.direction);
  }
  if (rule.icon_set.has_value()) {
    const auto& spec = *rule.icon_set;
    std::vector<fm_cfvo_t> thresholds;
    thresholds.reserve(spec.thresholds.size());
    for (const auto& threshold : spec.thresholds) {
      thresholds.push_back(from_cfvo(wb, threshold, text_arena));
    }
    out->has_icon_set = 1;
    out->icon_set = static_cast<std::int32_t>(spec.name);
    out->icon_set_thresholds = cfvo_arena.adopt(std::move(thresholds));
    out->icon_set_threshold_count = static_cast<std::uint32_t>(spec.thresholds.size());
    out->icon_set_reverse = spec.reverse ? 1 : 0;
    out->icon_set_show_value = tristate_of(spec.show_value);
    out->icon_set_percent = tristate_of(spec.percent);
    out->has_icon_set_floor = 1;
    out->icon_set_floor = from_cfvo(wb, spec.floor, text_arena);
    std::vector<fm_cf_icon_t> icons;
    icons.reserve(spec.custom_icons.size());
    for (const auto& icon : spec.custom_icons) {
      // A level naming no icon of its set reads as ABSENT, so every read is valid setter input.
      const bool names_icon = icon.icon_id >= 0 && static_cast<std::size_t>(icon.icon_id) <
                                                       formulon::cf::cf_icon_set_icon_count(icon.icon_set);
      icons.push_back(names_icon ? fm_cf_icon_t{ordinal_of(kIconSetNameTokens, icon.icon_set, -1), icon.icon_id}
                                 : fm_cf_icon_t{FM_ICON_SET_NAME_ABSENT, 0});
    }
    out->icon_set_icon_count = static_cast<std::uint32_t>(icons.size());
    out->icon_set_icons = icon_arena.adopt(std::move(icons));
  }
}

// Inverse of `cf_color_to_c`: `FM_COLOR_KIND_NONE` is the literal colour with all
// four channels zero. The colour is checked by `check_payload_colors`.
formulon::cf::Color cf_color_from_c(const fm_color_t& src) {
  std::uint32_t argb = 0;
  const formulon::ColorSpec spec = color_spec_from_c(src, &argb);
  formulon::cf::Color out;
  out.spec = spec;
  if (out.is_symbolic()) {
    return out;
  }
  out.spec = formulon::ColorSpec{};
  out.a = static_cast<std::uint8_t>((argb >> 24U) & 0xFFU);
  out.r = static_cast<std::uint8_t>((argb >> 16U) & 0xFFU);
  out.g = static_cast<std::uint8_t>((argb >> 8U) & 0xFFU);
  out.b = static_cast<std::uint8_t>(argb & 0xFFU);
  return out;
}

// Rejects a colour of the engaged payloads that `check_color` refuses. The
// colour-scale array is scanned only in the shape `copy_color_scale_payload` accepts.
fm_status_t check_payload_colors(const fm_cf_rule_t& rule, const std::string& path) {
  if (rule.color_scale_colors != nullptr && rule.color_scale_count >= 2U && rule.color_scale_count <= 3U) {
    for (std::uint32_t i = 0; i < rule.color_scale_count; ++i) {
      const std::string color = element_path(cf_rule_member(path, "color_scale_colors"), i);
      if (auto rc = check_color(rule.color_scale_colors[i], color); rc != 0) {
        return rc;
      }
    }
  }
  if (rule.has_data_bar == 0) {
    return 0;
  }
  const std::pair<const fm_color_t*, const char*> colors[] = {
      {&rule.data_bar_fill, "data_bar_fill"},
      {&rule.data_bar_negative_fill, "data_bar_negative_fill"},
      {&rule.data_bar_border, "data_bar_border"},
      {&rule.data_bar_negative_border, "data_bar_negative_border"},
      {&rule.data_bar_axis_color, "data_bar_axis_color"}};
  for (const auto& [color, member] : colors) {
    if (auto rc = check_color(*color, cf_rule_member(path, member)); rc != 0) {
      return rc;
    }
  }
  return 0;
}

formulon::cf::CfValueObject to_cfvo(const fm_cfvo_t& src) {
  formulon::cf::CfValueObject out;
  out.type = static_cast<formulon::cf::CfvoType>(src.type);
  out.value = text_or_empty(src.value);
  out.gte = src.gte != FM_TRISTATE_FALSE;
  return out;
}

// The three payload copiers below check payload *shape* only - counts,
// pointers, and the length ordering the bar geometry needs. Every enum
// domain a payload carries (`fm_cfvo_t::type`, `icon_set`, the tristates,
// `data_bar_axis_position`, `data_bar_direction`) is checked by
// `validate(rule, ...)`, which
// `fm_sheet_add_cf_rule` runs before it reaches here.
bool copy_color_scale_payload(const fm_cf_rule_t& rule, formulon::cf::CFRule* out_rule) {
  if (rule.color_scale_count < 2 || rule.color_scale_count > 3 || rule.color_scale_thresholds == nullptr ||
      rule.color_scale_colors == nullptr) {
    return false;
  }
  formulon::cf::ColorScaleSpec spec;
  spec.thresholds.reserve(rule.color_scale_count);
  spec.colors.reserve(rule.color_scale_count);
  for (std::uint32_t i = 0; i < rule.color_scale_count; ++i) {
    spec.thresholds.push_back(to_cfvo(rule.color_scale_thresholds[i]));
    spec.colors.push_back(cf_color_from_c(rule.color_scale_colors[i]));
  }
  out_rule->color_scale = std::move(spec);
  return true;
}

bool copy_data_bar_payload(const fm_cf_rule_t& rule, formulon::cf::CFRule* out_rule) {
  if (rule.has_data_bar == 0) {
    return false;
  }
  const std::uint32_t min_length = rule.has_data_bar_min_length_pct != 0
                                       ? rule.data_bar_min_length_pct
                                       : static_cast<std::uint32_t>(formulon::cf::kDefaultDataBarMinLengthPct);
  const std::uint32_t max_length = rule.has_data_bar_max_length_pct != 0
                                       ? rule.data_bar_max_length_pct
                                       : static_cast<std::uint32_t>(formulon::cf::kDefaultDataBarMaxLengthPct);
  if (min_length > 100U || max_length > 100U || min_length > max_length) {
    return false;
  }
  // A zero record produces Excel's default bar.
  formulon::cf::DataBarSpec spec;
  spec.min = to_cfvo(rule.data_bar_min);
  spec.max = to_cfvo(rule.data_bar_max);
  spec.fill = cf_color_from_c(rule.data_bar_fill);
  spec.negative_fill =
      rule.data_bar_negative_fill.kind != FM_COLOR_KIND_NONE ? cf_color_from_c(rule.data_bar_negative_fill) : spec.fill;
  if (rule.data_bar_border.kind != FM_COLOR_KIND_NONE) {
    spec.border = cf_color_from_c(rule.data_bar_border);
  }
  if (rule.data_bar_negative_border.kind != FM_COLOR_KIND_NONE) {
    spec.negative_border = cf_color_from_c(rule.data_bar_negative_border);
  }
  spec.axis_position = data_bar_axis_position_from_c(rule.data_bar_axis_position);
  if (rule.data_bar_axis_color.kind != FM_COLOR_KIND_NONE) {
    spec.axis_color = cf_color_from_c(rule.data_bar_axis_color);
  }
  spec.gradient = rule.data_bar_gradient != FM_TRISTATE_FALSE;
  spec.direction = data_bar_direction_from_c(rule.data_bar_direction);
  spec.show_value = rule.data_bar_show_value != FM_TRISTATE_FALSE;
  spec.min_length_pct = static_cast<std::uint8_t>(min_length);
  spec.max_length_pct = static_cast<std::uint8_t>(max_length);
  out_rule->data_bar = spec;
  return true;
}

bool copy_icon_set_payload(const fm_cf_rule_t& rule, formulon::cf::CFRule* out_rule) {
  // An N-icon set carries exactly its N-1 boundaries; the floor is separate.
  if (rule.has_icon_set == 0 || rule.icon_set_thresholds == nullptr ||
      rule.icon_set_threshold_count + 1U !=
          formulon::cf::icon_count(static_cast<formulon::cf::IconSetName>(rule.icon_set))) {
    return false;
  }
  formulon::cf::IconSetSpec spec;
  spec.name = static_cast<formulon::cf::IconSetName>(rule.icon_set);
  spec.thresholds.reserve(rule.icon_set_threshold_count);
  for (std::uint32_t i = 0; i < rule.icon_set_threshold_count; ++i) {
    spec.thresholds.push_back(to_cfvo(rule.icon_set_thresholds[i]));
  }
  spec.reverse = rule.icon_set_reverse != 0;
  spec.show_value = rule.icon_set_show_value != FM_TRISTATE_FALSE;
  spec.percent = rule.icon_set_percent != FM_TRISTATE_FALSE;
  if (rule.has_icon_set_floor != 0) {
    spec.floor = to_cfvo(rule.icon_set_floor);
  }
  // Shape and domain of the icons are checked by `validate(rule, ...)`.
  if (rule.icon_set_icons != nullptr) {
    spec.custom_icons.reserve(rule.icon_set_icon_count);
    for (std::uint32_t i = 0; i < rule.icon_set_icon_count; ++i) {
      // ABSENT is stored as the no-icons level, which draws nothing either.
      const fm_cf_icon_t& icon = rule.icon_set_icons[i];
      const std::int32_t set = icon.icon_set == FM_ICON_SET_NAME_ABSENT
                                   ? static_cast<std::int32_t>(FM_ICON_SET_NAME_NO_ICONS)
                                   : icon.icon_set;
      spec.custom_icons.push_back(
          formulon::cf::CfIcon{std::string(token_of(kIconSetNameTokens, set)), icon.icon_index});
    }
  }
  out_rule->icon_set = std::move(spec);
  return true;
}

// The formulas an update keeps: each is carried over from `rule` as stored,
// unchecked, as a loaded rule's are. An add keeps none.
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

// A threshold of a rule's visual payload, and the stored one an update keeps in its place.
struct Threshold {
  formulon::cf::CfValueObject* value;
  const char* member;  // the rule member it comes from
  std::optional<std::size_t> index;
  const formulon::cf::CfValueObject* kept;
};

std::vector<Threshold> thresholds_of(const KeptFormulas& kept, formulon::cf::CFRule* out_rule) {
  std::vector<Threshold> cfvos;
  if (out_rule->color_scale.has_value()) {
    auto& thresholds = out_rule->color_scale->thresholds;
    for (std::size_t i = 0; i < thresholds.size(); ++i) {
      cfvos.push_back({&thresholds[i], "color_scale_thresholds", i,
                       kept.color_scale_thresholds ? &kept.rule->color_scale->thresholds[i] : nullptr});
    }
  }
  if (out_rule->data_bar.has_value()) {
    cfvos.push_back({&out_rule->data_bar->min, "data_bar_min", std::nullopt,
                     kept.data_bar_min ? &kept.rule->data_bar->min : nullptr});
    cfvos.push_back({&out_rule->data_bar->max, "data_bar_max", std::nullopt,
                     kept.data_bar_max ? &kept.rule->data_bar->max : nullptr});
  }
  if (out_rule->icon_set.has_value()) {
    cfvos.push_back({&out_rule->icon_set->floor, "icon_set_floor", std::nullopt,
                     kept.icon_floor ? &kept.rule->icon_set->floor : nullptr});
    auto& thresholds = out_rule->icon_set->thresholds;
    for (std::size_t i = 0; i < thresholds.size(); ++i) {
      cfvos.push_back({&thresholds[i], "icon_set_thresholds", i,
                       kept.icon_thresholds ? &kept.rule->icon_set->thresholds[i] : nullptr});
    }
  }
  return cfvos;
}

// Checks every threshold of `out_rule`'s visual payload that holds a formula. A
// kept threshold takes its stored formula instead.
fm_status_t check_cfvo_formulas(fm_workbook_t* wb, const std::string& path, const KeptFormulas& kept,
                                formulon::cf::CFRule* out_rule) {
  for (const Threshold& t : thresholds_of(kept, out_rule)) {
    if (!formulon::cf::cfvo_holds_formula(*t.value)) {
      continue;
    }
    if (t.kept != nullptr) {
      t.value->value = t.kept->value;
      continue;
    }
    std::string at = cf_rule_member(path, t.member);
    if (t.index.has_value()) {
      at = element_path(at, *t.index);
    }
    std::string stored;
    if (auto rc = check_stored_formula(wb, t.value->value, "field=" + member_path(at, "value"), &stored); rc != 0) {
      return rc;
    }
    t.value->value = std::move(stored);
  }
  return 0;
}

// Stores the formulas a checked rule enters the way files carry them (see
// `ingest_entered_formula`). It binds the books they name, so it runs once
// nothing can refuse the call.
void ingest_rule_formulas(fm_workbook_t* wb, const fm_cf_rule_t& rule, const KeptFormulas& kept,
                          formulon::cf::CFRule* out_rule) {
  // Thresholds first: the order books are bound in numbers their external links.
  for (const Threshold& t : thresholds_of(kept, out_rule)) {
    if (t.kept == nullptr && formulon::cf::cfvo_holds_formula(*t.value)) {
      t.value->value = ingest_entered_formula(wb, t.value->value);
    }
  }
  if (!kept.formula1 && rule.formula1 != nullptr && rule.formula1[0] != '\0') {
    out_rule->formula1 = ingest_entered_formula(wb, *out_rule->formula1);
  }
  if (!kept.formula2 && rule.formula2 != nullptr && rule.formula2[0] != '\0') {
    out_rule->formula2 = ingest_entered_formula(wb, *out_rule->formula2);
  }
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
    return invalid_argument((member_path(path, "priority") + " cannot be auto-assigned past the maximum").c_str(),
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

// The colour-scale, data-bar or icon-set payload the rule's type carries.
fm_status_t copy_payloads(const fm_cf_rule_t& rule, formulon::cf::CFRule* out) {
  if (out->type == formulon::cf::RuleType::ColorScale && !copy_color_scale_payload(rule, out)) {
    return invalid_argument("rule colour scale thresholds or colours are invalid");
  }
  if (out->type == formulon::cf::RuleType::DataBar && !copy_data_bar_payload(rule, out)) {
    return invalid_argument("data bar fields are invalid");
  }
  if (out->type == formulon::cf::RuleType::IconSet && !copy_icon_set_payload(rule, out)) {
    return invalid_argument("rule icon set fields are invalid");
  }
  return 0;
}

// Builds the model rule a validated record states, over `sqref`, except for
// its id and priority, which the callers assign. The formulas `kept` names
// come from its rule unchecked; the others are checked, and the callers store
// them with `ingest_rule_formulas` once nothing else can refuse.
fm_status_t build_rule(fm_workbook_t* wb, const fm_cf_rule_t& rule, const std::string& path,
                       const std::vector<formulon::cf::CFCellRange>& sqref, const KeptFormulas& kept,
                       formulon::cf::CFRule* out_rule) {
  out_rule->type = static_cast<formulon::cf::RuleType>(rule.type);
  out_rule->stop_if_true = rule.stop_if_true != 0;
  if (rule.has_dxf_index != 0) {
    // A `dxfId` past the end of `<dxfs>` makes Excel treat the whole
    // `xl/styles.xml` reference as broken and strip every conditional format
    // from the workbook on open. The writer already refuses to emit an
    // unresolvable `dxfId`, but rejecting it here tells the caller at set
    // time which index was wrong instead of silently losing the format.
    const std::size_t dxf_count = wb->workbook().styles().dxfs.size();
    if (auto rc = check_index(rule.dxf_index, dxf_count, member_path(path, "dxf_index").c_str()); rc != 0) {
      return rc;
    }
    out_rule->dxf_id = rule.dxf_index;
  }
  if (kept.formula1) {
    out_rule->formula1 = kept.rule->formula1;
  } else if (rule.formula1 != nullptr) {
    const std::string context = "field=" + member_path(path, "formula1");
    if (auto rc = check_stored_formula(wb, rule.formula1, context, &out_rule->formula1.emplace()); rc != 0) {
      return rc;
    }
  }
  if (kept.formula2) {
    out_rule->formula2 = kept.rule->formula2;
  } else if (rule.formula2 != nullptr) {
    const std::string context = "field=" + member_path(path, "formula2");
    if (auto rc = check_stored_formula(wb, rule.formula2, context, &out_rule->formula2.emplace()); rc != 0) {
      return rc;
    }
  }
  if (rule.has_op != 0) {
    out_rule->op = cf_operator_from_c(rule.op);
  }
  if (rule.has_rank != 0) {
    out_rule->rank = rule.rank;
  }
  out_rule->percent = (rule.percent != 0);
  out_rule->bottom = (rule.bottom != 0);
  out_rule->above_average = rule.above_average != FM_TRISTATE_FALSE;
  out_rule->equal_average = (rule.equal_average != 0);
  if (rule.has_std_dev != 0) {
    out_rule->std_dev = rule.std_dev;
  }
  if (rule.text != nullptr) {
    out_rule->text = std::string(rule.text);
  }
  if (rule.has_time_period != 0) {
    out_rule->time_period = date_period_from_c(rule.time_period);
  }
  if (!out_rule->formula1.has_value() || out_rule->formula1->empty()) {
    // Excel stores a derived formula for these types and readers surface it.
    if (auto derived = formulon::cf::derived_rule_formula(*out_rule, formulon::cf::sqref_anchor(sqref))) {
      out_rule->formula1 = std::move(*derived);
    }
  }
  if (auto rc = copy_payloads(rule, out_rule); rc != 0) {
    return rc;
  }
  if (auto rc = check_cfvo_formulas(wb, path, kept, out_rule); rc != 0) {
    return rc;
  }
  if (const auto missing = formulon::cf::missing_required_part(*out_rule)) {
    const std::string field = member_path(path, *missing);
    return invalid_argument((field + " is required by the rule type").c_str(), "field=" + field);
  }
  return 0;
}

std::vector<formulon::cf::CFCellRange> sqref_from_c(const fm_cell_rect_t* ranges, std::size_t count) {
  std::vector<formulon::cf::CFCellRange> out;
  out.reserve(count);
  for (std::size_t i = 0; i < count; ++i) {
    formulon::cf::CFCellRange r;
    r.first = formulon::CellAddress{ranges[i].first_row, ranges[i].first_col};
    r.last = formulon::CellAddress{ranges[i].last_row, ranges[i].last_col};
    out.push_back(r);
  }
  return out;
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

// One scalar or string field of `fm_cf_rule_patch_t`: its op, name, whether
// the rule's type uses it, and whether it can be cleared.
struct PatchField {
  fm_patch_op_t op;
  const char* name;
  bool used;
  bool clearable;
};

bool is_text_type(formulon::cf::RuleType type) {
  return type >= formulon::cf::RuleType::ContainsText && type <= formulon::cf::RuleType::EndsWith;
}

// Types whose first formula Excel derives from the rule's other settings.
bool has_derived_formula(formulon::cf::RuleType type) {
  return type >= formulon::cf::RuleType::ContainsText && type <= formulon::cf::RuleType::TimePeriod;
}

// A SET array must be present when its count is non-zero.
fm_status_t check_set_array(fm_patch_op_t op, const void* data, std::size_t count, const char* path) {
  if (op == FM_PATCH_OP_SET && count != 0U && data == nullptr) {
    return null_field(path);
  }
  return 0;
}

// A SET string must be present.
fm_status_t check_set_string(fm_patch_op_t op, const char* value, const char* path) {
  if (op == FM_PATCH_OP_SET && value == nullptr) {
    return null_field(path);
  }
  return 0;
}

}  // namespace

namespace {

// Refuses a patch field the rule's type does not use, a malformed op, a SET
// value that is missing, and counts or percentages out of range.
fm_status_t check_update_patch(const fm_cf_rule_patch_t& patch, const formulon::cf::CFRule& current) {
  using formulon::cf::RuleType;
  const RuleType type = current.type;
  const bool top10 = type == RuleType::Top10;
  const bool average = type == RuleType::AboveAverage;
  const bool color_scale = type == RuleType::ColorScale;
  const bool data_bar = type == RuleType::DataBar;
  const bool icon_set = type == RuleType::IconSet;
  const bool cell_is = type == RuleType::CellIs;
  const fm_cf_color_scale_patch_t& cs = patch.color_scale;
  const fm_cf_data_bar_patch_t& db = patch.data_bar;
  const fm_cf_icon_set_patch_t& is = patch.icon_set;

  const PatchField fields[] = {
      {patch.priority_op, "priority", true, false},
      {patch.stop_if_true_op, "stop_if_true", true, false},
      {patch.dxf_index_op, "dxf_index", true, true},
      {patch.ranges_op, "ranges", true, false},
      {patch.formula1_op, "formula1", cell_is || type == RuleType::Expression, true},
      {patch.formula2_op, "formula2", cell_is, true},
      {patch.op_op, "op", cell_is, false},
      {patch.rank_op, "rank", top10, false},
      {patch.percent_op, "percent", top10, false},
      {patch.bottom_op, "bottom", top10, false},
      {patch.above_average_op, "above_average", average, false},
      {patch.equal_average_op, "equal_average", average, false},
      {patch.std_dev_op, "std_dev", average, false},
      {patch.text_op, "text", is_text_type(type), false},
      {patch.time_period_op, "time_period", type == RuleType::TimePeriod, false},
      {cs.thresholds_op, "color_scale.thresholds", color_scale, false},
      {cs.colors_op, "color_scale.colors", color_scale, false},
      {db.min_op, "data_bar.min", data_bar, false},
      {db.max_op, "data_bar.max", data_bar, false},
      {db.fill_op, "data_bar.fill", data_bar, false},
      {db.show_value_op, "data_bar.show_value", data_bar, true},
      {db.min_length_pct_op, "data_bar.min_length_pct", data_bar, true},
      {db.max_length_pct_op, "data_bar.max_length_pct", data_bar, true},
      {db.gradient_op, "data_bar.gradient", data_bar, true},
      {db.axis_position_op, "data_bar.axis_position", data_bar, true},
      {db.negative_fill_op, "data_bar.negative_fill", data_bar, true},
      {db.border_op, "data_bar.border", data_bar, true},
      {db.negative_border_op, "data_bar.negative_border", data_bar, true},
      {db.axis_color_op, "data_bar.axis_color", data_bar, true},
      {db.direction_op, "data_bar.direction", data_bar, true},
      {is.name_op, "icon_set.name", icon_set, false},
      {is.thresholds_op, "icon_set.thresholds", icon_set, false},
      {is.reverse_op, "icon_set.reverse", icon_set, false},
      {is.show_value_op, "icon_set.show_value", icon_set, true},
      {is.percent_op, "icon_set.percent", icon_set, true},
      {is.floor_op, "icon_set.floor", icon_set, true},
      {is.icons_op, "icon_set.icons", icon_set, true},
  };
  for (const PatchField& f : fields) {
    if (auto rc = check_patch_op(f.op, f.name, f.clearable); rc != 0) {
      return rc;
    }
    if (f.op != FM_PATCH_OP_KEEP && !f.used) {
      return invalid_argument((std::string(f.name) + " is not used by the rule type").c_str(),
                              std::string("field=") + f.name);
    }
  }
  if (auto rc = check_set_string(patch.formula1_op, patch.formula1, "formula1"); rc != 0) {
    return rc;
  }
  if (auto rc = check_set_string(patch.formula2_op, patch.formula2, "formula2"); rc != 0) {
    return rc;
  }
  if (auto rc = check_set_string(patch.text_op, patch.text, "text"); rc != 0) {
    return rc;
  }
  if (auto rc = check_set_array(patch.ranges_op, patch.ranges, patch.range_count, "ranges"); rc != 0) {
    return rc;
  }
  if (auto rc = check_set_array(cs.thresholds_op, cs.thresholds, cs.thresholds_count, "color_scale.thresholds");
      rc != 0) {
    return rc;
  }
  if (auto rc = check_set_array(cs.colors_op, cs.colors, cs.colors_count, "color_scale.colors"); rc != 0) {
    return rc;
  }
  if (auto rc = check_set_array(is.thresholds_op, is.thresholds, is.thresholds_count, "icon_set.thresholds"); rc != 0) {
    return rc;
  }
  if (auto rc = check_set_array(is.icons_op, is.icons, is.icons_count, "icon_set.icons"); rc != 0) {
    return rc;
  }
  if (cs.thresholds_op == FM_PATCH_OP_SET || cs.colors_op == FM_PATCH_OP_SET) {
    const std::size_t stored_thresholds = current.color_scale.has_value() ? current.color_scale->thresholds.size() : 0U;
    const std::size_t stored_colors = current.color_scale.has_value() ? current.color_scale->colors.size() : 0U;
    const std::size_t thresholds = cs.thresholds_op == FM_PATCH_OP_SET ? cs.thresholds_count : stored_thresholds;
    const std::size_t colors = cs.colors_op == FM_PATCH_OP_SET ? cs.colors_count : stored_colors;
    if (thresholds != colors) {
      return invalid_argument(
          "color_scale must hold as many thresholds as colors",
          "color_scale.thresholds=[] count=" + std::to_string(thresholds) + " colors=" + std::to_string(colors));
    }
  }
  if (data_bar) {
    if (db.min_length_pct_op == FM_PATCH_OP_SET && db.min_length_pct > 100U) {
      return invalid_argument("data_bar.min_length_pct must be in 0..100",
                              "data_bar.min_length_pct=" + std::to_string(db.min_length_pct) + " max=100");
    }
    if (db.max_length_pct_op == FM_PATCH_OP_SET && db.max_length_pct > 100U) {
      return invalid_argument("data_bar.max_length_pct must be in 0..100",
                              "data_bar.max_length_pct=" + std::to_string(db.max_length_pct) + " max=100");
    }
  }
  return 0;
}

// Writes a data-bar patch's SET and CLEAR fields over `merged`.
void merge_data_bar_patch(const fm_cf_data_bar_patch_t& db, fm_cf_rule_t* merged) {
  merged->has_data_bar = 1;
  if (db.min_op == FM_PATCH_OP_SET) {
    merged->data_bar_min = db.min;
  }
  if (db.max_op == FM_PATCH_OP_SET) {
    merged->data_bar_max = db.max;
  }
  if (db.fill_op == FM_PATCH_OP_SET) {
    merged->data_bar_fill = db.fill;
  }
  if (db.show_value_op == FM_PATCH_OP_SET) {
    merged->data_bar_show_value = tristate_of(db.show_value != 0);
  } else if (db.show_value_op == FM_PATCH_OP_CLEAR) {
    merged->data_bar_show_value = FM_TRISTATE_TRUE;
  }
  if (db.min_length_pct_op == FM_PATCH_OP_SET) {
    merged->has_data_bar_min_length_pct = 1;
    merged->data_bar_min_length_pct = db.min_length_pct;
  } else if (db.min_length_pct_op == FM_PATCH_OP_CLEAR) {
    merged->has_data_bar_min_length_pct = 0;
    merged->data_bar_min_length_pct = 0;
  }
  if (db.max_length_pct_op == FM_PATCH_OP_SET) {
    merged->has_data_bar_max_length_pct = 1;
    merged->data_bar_max_length_pct = db.max_length_pct;
  } else if (db.max_length_pct_op == FM_PATCH_OP_CLEAR) {
    merged->has_data_bar_max_length_pct = 0;
    merged->data_bar_max_length_pct = 0;
  }
  if (db.gradient_op == FM_PATCH_OP_SET) {
    merged->data_bar_gradient = tristate_of(db.gradient != 0);
  } else if (db.gradient_op == FM_PATCH_OP_CLEAR) {
    merged->data_bar_gradient = FM_TRISTATE_TRUE;
  }
  if (db.axis_position_op == FM_PATCH_OP_SET) {
    merged->data_bar_axis_position = db.axis_position;
  } else if (db.axis_position_op == FM_PATCH_OP_CLEAR) {
    merged->data_bar_axis_position = FM_CF_DATA_BAR_AXIS_POSITION_AUTOMATIC;
  }
  if (db.negative_fill_op == FM_PATCH_OP_SET) {
    merged->data_bar_negative_fill = db.negative_fill;
  } else if (db.negative_fill_op == FM_PATCH_OP_CLEAR) {
    merged->data_bar_negative_fill = fm_color_t{};
  }
  if (db.border_op == FM_PATCH_OP_SET) {
    merged->data_bar_border = db.border;
  } else if (db.border_op == FM_PATCH_OP_CLEAR) {
    merged->data_bar_border = fm_color_t{};
  }
  if (db.negative_border_op == FM_PATCH_OP_SET) {
    merged->data_bar_negative_border = db.negative_border;
  } else if (db.negative_border_op == FM_PATCH_OP_CLEAR) {
    merged->data_bar_negative_border = fm_color_t{};
  }
  if (db.axis_color_op == FM_PATCH_OP_SET) {
    merged->data_bar_axis_color = db.axis_color;
  } else if (db.axis_color_op == FM_PATCH_OP_CLEAR) {
    merged->data_bar_axis_color = fm_color_t{};
  }
  if (db.direction_op == FM_PATCH_OP_SET) {
    merged->data_bar_direction = db.direction;
  } else if (db.direction_op == FM_PATCH_OP_CLEAR) {
    merged->data_bar_direction = FM_CF_DATA_BAR_DIRECTION_CONTEXT;
  }
}

// Writes an icon-set patch's SET and CLEAR fields over `merged`.
void merge_icon_set_patch(const fm_cf_icon_set_patch_t& is, fm_cf_rule_t* merged) {
  merged->has_icon_set = 1;
  if (is.name_op == FM_PATCH_OP_SET) {
    merged->icon_set = is.name;
  }
  if (is.thresholds_op == FM_PATCH_OP_SET) {
    merged->icon_set_thresholds = is.thresholds;
    merged->icon_set_threshold_count = is.thresholds_count;
  }
  if (is.reverse_op == FM_PATCH_OP_SET) {
    merged->icon_set_reverse = is.reverse;
  }
  if (is.show_value_op == FM_PATCH_OP_SET) {
    merged->icon_set_show_value = tristate_of(is.show_value != 0);
  } else if (is.show_value_op == FM_PATCH_OP_CLEAR) {
    merged->icon_set_show_value = FM_TRISTATE_TRUE;
  }
  if (is.percent_op == FM_PATCH_OP_SET) {
    merged->icon_set_percent = tristate_of(is.percent != 0);
  } else if (is.percent_op == FM_PATCH_OP_CLEAR) {
    merged->icon_set_percent = FM_TRISTATE_TRUE;
  }
  if (is.floor_op == FM_PATCH_OP_SET) {
    merged->has_icon_set_floor = 1;
    merged->icon_set_floor = is.floor;
  } else if (is.floor_op == FM_PATCH_OP_CLEAR) {
    merged->has_icon_set_floor = 0;
    merged->icon_set_floor = fm_cfvo_t{};
  }
  if (is.icons_op == FM_PATCH_OP_SET) {
    merged->icon_set_icons = is.icons;
    merged->icon_set_icon_count = is.icons_count;
  } else if (is.icons_op == FM_PATCH_OP_CLEAR) {
    merged->icon_set_icons = nullptr;
    merged->icon_set_icon_count = 0;
  }
}

// Writes every SET and CLEAR field of `patch` over `merged`, the rule as it reads today.
void merge_update_patch(const fm_cf_rule_patch_t& patch, formulon::cf::RuleType type, fm_cf_rule_t* merged) {
  const fm_cf_color_scale_patch_t& cs = patch.color_scale;
  if (patch.priority_op == FM_PATCH_OP_SET) {
    merged->priority = patch.priority;
  }
  if (patch.stop_if_true_op == FM_PATCH_OP_SET) {
    merged->stop_if_true = patch.stop_if_true;
  }
  if (patch.dxf_index_op == FM_PATCH_OP_SET) {
    merged->has_dxf_index = 1;
    merged->dxf_index = patch.dxf_index;
  } else if (patch.dxf_index_op == FM_PATCH_OP_CLEAR) {
    merged->has_dxf_index = 0;
    merged->dxf_index = 0;
  }
  if (patch.ranges_op == FM_PATCH_OP_SET) {
    merged->ranges = patch.ranges;
    merged->range_count = patch.range_count;
  }
  // A derived formula follows the rule's settings and ranges, so it is
  // derived again; the other types take the formula as input.
  if (has_derived_formula(type)) {
    merged->formula1 = nullptr;
  }
  if (patch.formula1_op == FM_PATCH_OP_SET) {
    merged->formula1 = patch.formula1;
  } else if (patch.formula1_op == FM_PATCH_OP_CLEAR) {
    merged->formula1 = nullptr;
  }
  if (patch.formula2_op == FM_PATCH_OP_SET) {
    merged->formula2 = patch.formula2;
  } else if (patch.formula2_op == FM_PATCH_OP_CLEAR) {
    merged->formula2 = nullptr;
  }
  if (patch.op_op == FM_PATCH_OP_SET) {
    merged->has_op = 1;
    merged->op = patch.op;
  }
  if (patch.rank_op == FM_PATCH_OP_SET) {
    merged->has_rank = 1;
    merged->rank = patch.rank;
  }
  if (patch.percent_op == FM_PATCH_OP_SET) {
    merged->percent = patch.percent;
  }
  if (patch.bottom_op == FM_PATCH_OP_SET) {
    merged->bottom = patch.bottom;
  }
  if (patch.above_average_op == FM_PATCH_OP_SET) {
    merged->above_average = tristate_of(patch.above_average != 0);
  }
  if (patch.equal_average_op == FM_PATCH_OP_SET) {
    merged->equal_average = patch.equal_average;
  }
  if (patch.std_dev_op == FM_PATCH_OP_SET) {
    merged->has_std_dev = 1;
    merged->std_dev = patch.std_dev;
  }
  if (patch.text_op == FM_PATCH_OP_SET) {
    merged->text = patch.text;
  }
  if (patch.time_period_op == FM_PATCH_OP_SET) {
    merged->has_time_period = 1;
    merged->time_period = patch.time_period;
  }
  if (cs.thresholds_op == FM_PATCH_OP_SET) {
    merged->color_scale_thresholds = cs.thresholds;
    merged->color_scale_count = cs.thresholds_count;
  }
  if (cs.colors_op == FM_PATCH_OP_SET) {
    merged->color_scale_colors = cs.colors;
    merged->color_scale_count = cs.colors_count;
  }
  if (type == formulon::cf::RuleType::DataBar) {
    merge_data_bar_patch(patch.data_bar, merged);
  }
  if (type == formulon::cf::RuleType::IconSet) {
    merge_icon_set_patch(patch.icon_set, merged);
  }
}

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

namespace formulon::c_api::parts {

std::string cf_rule_member(std::string_view path, std::string_view member) {
  if (!path.empty()) {
    return member_path(path, member);
  }
  // The members `fm_cf_rule_patch_t` nests; the others are spelled as in the record.
  static constexpr std::pair<std::string_view, std::string_view> kPatchMembers[] = {
      {"color_scale_thresholds", "color_scale.thresholds"},
      {"color_scale_colors", "color_scale.colors"},
      {"data_bar_min", "data_bar.min"},
      {"data_bar_max", "data_bar.max"},
      {"data_bar_fill", "data_bar.fill"},
      {"data_bar_show_value", "data_bar.show_value"},
      {"data_bar_gradient", "data_bar.gradient"},
      {"data_bar_axis_position", "data_bar.axis_position"},
      {"data_bar_negative_fill", "data_bar.negative_fill"},
      {"data_bar_border", "data_bar.border"},
      {"data_bar_negative_border", "data_bar.negative_border"},
      {"data_bar_axis_color", "data_bar.axis_color"},
      {"data_bar_direction", "data_bar.direction"},
      {"icon_set", "icon_set.name"},
      {"icon_set_thresholds", "icon_set.thresholds"},
      {"icon_set_show_value", "icon_set.show_value"},
      {"icon_set_percent", "icon_set.percent"},
      {"icon_set_floor", "icon_set.floor"},
      {"icon_set_icons", "icon_set.icons"}};
  for (const auto& [record, patch] : kPatchMembers) {
    if (member == record) {
      return std::string(patch);
    }
  }
  return std::string(member);
}

}  // namespace formulon::c_api::parts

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

  // Every check passed; nothing below can fail.
  place_updated_rule(sheet, block_index, rule_pos, sqref, std::move(updated));
  return 0;
}

// Removes the rule at (b, r) of the sheet and prunes what it leaves behind.
fm_status_t remove_resolved(fm_workbook_t* wb, std::size_t sheet_index, std::size_t b, std::size_t r) {
  auto& sheet = wb->workbook().sheet(sheet_index);
  auto& blocks = sheet.mutable_conditional_formats();
  blocks[b].rules.erase(blocks[b].rules.begin() + static_cast<std::ptrdiff_t>(r));
  if (blocks[b].rules.empty()) {
    blocks.erase(blocks.begin() + static_cast<std::ptrdiff_t>(b));
  }
  // Keep the raw x14 overlay in step with the model so the writer's
  // verbatim re-emission cannot resurrect the removed rule.
  sheet.set_ext_lst_xml(formulon::io::reconcile_x14_cf_overlay(sheet.ext_lst_xml(), sheet.conditional_formats()));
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
  sheet.mutable_conditional_formats().clear();
  // With no model rules left, every id-bearing x14 overlay entry is a
  // dangling reference; reconciliation prunes them all.
  sheet.set_ext_lst_xml(formulon::io::reconcile_x14_cf_overlay(sheet.ext_lst_xml(), sheet.conditional_formats()));
  return 0;
}
