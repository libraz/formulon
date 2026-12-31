//
// See `c_api/parts/cf_rule_record.h`.

#include "c_api/parts/cf_rule_record.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/enum_map.h"
#include "cf/cf_authoring.h"
#include "cf/cf_rule_traits.h"
#include "cf/cf_types.h"
#include "parser/formula_prefix.h"
#include "workbook.h"

namespace formulon {
namespace c_api {
namespace parts {

namespace {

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
  if (rule.data_bar_negative_fill.kind != FM_COLOR_KIND_NONE) {
    spec.negative_fill = cf_color_from_c(rule.data_bar_negative_fill);
  }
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

// Checks the rule formula `text` at `field` into `*out`; NULL leaves `*out` as it is.
fm_status_t check_rule_formula(const fm_workbook_t* wb, const char* text, const std::string& field,
                               std::optional<std::string>* out) {
  if (text == nullptr) {
    return 0;
  }
  return check_stored_formula(wb, text, "field=" + field, &out->emplace());
}

}  // namespace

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
    if (spec.negative_fill.has_value()) {
      out->data_bar_negative_fill = cf_color_to_c(*spec.negative_fill);
    }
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
    if (auto rc = check_color(*color, path, member, cf_rule_member); rc != 0) {
      return rc;
    }
  }
  return 0;
}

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
    if (auto rc = check_index(rule.dxf_index, dxf_count, path, "dxf_index"); rc != 0) {
      return rc;
    }
    out_rule->dxf_id = rule.dxf_index;
  }
  if (kept.formula1) {
    out_rule->formula1 = kept.rule->formula1;
  } else if (auto rc = check_rule_formula(wb, rule.formula1, member_path(path, "formula1"), &out_rule->formula1);
             rc != 0) {
    return rc;
  }
  if (kept.formula2) {
    out_rule->formula2 = kept.rule->formula2;
  } else if (auto rc = check_rule_formula(wb, rule.formula2, member_path(path, "formula2"), &out_rule->formula2);
             rc != 0) {
    return rc;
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
    return invalid_argument_at(field, " is required by the rule type", "field=" + field);
  }
  return 0;
}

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

}  // namespace parts
}  // namespace c_api
}  // namespace formulon
