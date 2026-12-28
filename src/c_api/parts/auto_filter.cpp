//
// C ABI - typed sheet and table AutoFilter: read, replace, remove, and the
// apply / clear / evaluate operations over the filtered rows.

#include "auto_filter.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <limits>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/enum_map.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "c_api/parts/xml_fragment.h"
#include "cf/auto_filter_eval.h"
#include "io/auto_filter_xml.h"
#include "pivot/pivot_source.h"
#include "sheet.h"
#include "utils/error.h"
#include "utils/status_macros.h"
#include "workbook.h"

using formulon::c_api::parts::begin_counted_edit;
using formulon::c_api::parts::check_enum_domain;
using formulon::c_api::parts::check_finite;
using formulon::c_api::parts::check_flag;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_top_amount;
using formulon::c_api::parts::check_utf8;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::element_path;
using formulon::c_api::parts::ensure_calculated;
using formulon::c_api::parts::filter_operator_from_c;
using formulon::c_api::parts::finish_counted_edit;
using formulon::c_api::parts::finish_status;
using formulon::c_api::parts::FragmentValidation;
using formulon::c_api::parts::fresh_arena;
using formulon::c_api::parts::fresh_read_scratch;
using formulon::c_api::parts::invalid_argument;
using formulon::c_api::parts::is_held_setting;
using formulon::c_api::parts::member_path;
using formulon::c_api::parts::not_found;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::null_field;
using formulon::c_api::parts::publish_scratch;
using formulon::c_api::parts::reset_record;
using formulon::c_api::parts::resolve_sheet_table;
using formulon::c_api::parts::saturate_int32;
using formulon::c_api::parts::set_binding_error;
using formulon::c_api::parts::set_last_error;
using formulon::c_api::parts::SheetUse;
using formulon::c_api::parts::store_cstr;
using formulon::c_api::parts::store_cstr_or_null;
using formulon::c_api::parts::text_or_empty;
using formulon::c_api::parts::to_c;
using formulon::c_api::parts::to_cell_rect;
using formulon::c_api::parts::to_merge_range;
using formulon::c_api::parts::TopAmountBounds;
using formulon::c_api::parts::validate_single_element_fragment;

namespace {

static_assert(sizeof(fm_cell_rect_t) == sizeof(formulon::MergeRange), "fm_cell_rect_t / MergeRange size mismatch");

// The AutoFilter an entry point operates on: the sheet's own, or a table's.
struct Target {
  std::size_t sheet = 0;
  std::optional<std::size_t> table;
  const formulon::AutoFilter* filter = nullptr;
};

fm_status_t resolve_sheet(const fm_workbook_t* wb, std::size_t sheet_index, Target* out) {
  out->sheet = sheet_index;
  out->filter = wb->workbook().sheet(sheet_index).auto_filter();
  return 0;
}

fm_status_t resolve_table(const fm_workbook_t* wb, std::size_t sheet_index, std::size_t table_index, Target* out) {
  std::size_t global = 0;
  if (auto rc = resolve_sheet_table(wb, sheet_index, table_index, &global); rc != 0) {
    return rc;
  }
  out->sheet = sheet_index;
  out->table = global;
  out->filter = wb->workbook().tables()[global].auto_filter_xml.get();
  return 0;
}

fm_status_t resolve_target(const fm_workbook_t* wb, std::size_t sheet_index, std::optional<std::size_t> table_index,
                           Target* out) {
  return table_index.has_value() ? resolve_table(wb, sheet_index, *table_index, out)
                                 : resolve_sheet(wb, sheet_index, out);
}

// Rejects an AutoFilter the typed surface cannot operate on: absent, or kept
// opaque because it did not parse into the model.
fm_status_t require_typed(const Target& target) {
  if (target.filter == nullptr) {
    return not_found("no AutoFilter");
  }
  if (target.filter->is_opaque()) {
    return set_binding_error(formulon::FormulonErrorCode::kAutoFilterInvalid,
                             "AutoFilter did not parse into the typed model");
  }
  return 0;
}

// --- model -> record --------------------------------------------------------

// Publishes `filter` into `out`, with every string in the handle's read
// scratch and every array in the handle's AutoFilter arenas.
void publish(const fm_workbook_t* wb, const formulon::AutoFilter& filter, fm_auto_filter_t* out) {
  fm_workbook_t* scratch = const_cast<fm_workbook_t*>(wb);
  fresh_read_scratch(wb);
  fresh_arena(wb, &fm_workbook_t::filter_column_scratch);
  fresh_arena(wb, &fm_workbook_t::filter_value_scratch);
  fresh_arena(wb, &fm_workbook_t::date_group_scratch);
  fresh_arena(wb, &fm_workbook_t::filter_condition_scratch);
  fresh_arena(wb, &fm_workbook_t::sort_condition_scratch);
  auto keep = [scratch](const std::string& text) { return store_cstr(scratch->read_scratch, text); };
  // A dxf id the styles table cannot resolve is published as absent, so a
  // loaded filter still round-trips through the setter.
  const std::size_t dxf_count = wb->workbook().styles().dxfs.size();

  std::vector<fm_filter_column_t> columns;
  columns.reserve(filter.columns.size());
  for (const formulon::FilterColumn& in : filter.columns) {
    fm_filter_column_t c{};
    c.column_offset = in.col_id;
    c.hidden_button = in.hidden_button ? 1 : 0;
    c.show_button = in.show_button ? 1 : 0;
    c.kind = static_cast<int32_t>(in.kind);
    switch (in.kind) {
      case formulon::FilterKind::kValues: {
        c.filter_blank = in.values.blank ? 1 : 0;
        std::vector<const char*> values;
        values.reserve(in.values.values.size());
        for (const std::string& v : in.values.values) {
          values.push_back(keep(v));
        }
        c.value_count = static_cast<uint32_t>(values.size());
        c.values = scratch->filter_value_scratch.adopt(std::move(values));
        std::vector<fm_date_group_item_t> groups;
        groups.reserve(in.values.date_groups.size());
        for (const formulon::DateGroupItem& g : in.values.date_groups) {
          groups.push_back(fm_date_group_item_t{g.year, g.month, g.day, g.hour, g.minute, g.second,
                                                static_cast<int32_t>(g.grouping)});
        }
        c.date_group_count = static_cast<uint32_t>(groups.size());
        c.date_groups = scratch->date_group_scratch.adopt(std::move(groups));
        break;
      }
      case formulon::FilterKind::kCustom:
        c.custom_and = in.custom.and_join ? 1 : 0;
        {
          std::vector<fm_filter_condition_t> conditions;
          conditions.reserve(in.custom.filters.size());
          for (const formulon::CustomFilter& f : in.custom.filters) {
            conditions.push_back(fm_filter_condition_t{to_c(f.op), keep(f.val)});
          }
          c.condition_count = static_cast<uint32_t>(conditions.size());
          c.conditions = scratch->filter_condition_scratch.adopt(std::move(conditions));
        }
        break;
      case formulon::FilterKind::kTop10:
        c.top = in.top10.top ? 1 : 0;
        c.percent = in.top10.percent ? 1 : 0;
        c.top_val = in.top10.val;
        c.has_filter_val = in.top10.filter_val.has_value() ? 1 : 0;
        c.filter_val = in.top10.filter_val.value_or(0.0);
        break;
      case formulon::FilterKind::kDynamic:
        c.dynamic_type = static_cast<int32_t>(in.dynamic.type);
        c.has_dyn_val = in.dynamic.val.has_value() ? 1 : 0;
        c.dyn_val = in.dynamic.val.value_or(0.0);
        c.has_dyn_max_val = in.dynamic.max_val.has_value() ? 1 : 0;
        c.dyn_max_val = in.dynamic.max_val.value_or(0.0);
        c.val_iso = store_cstr_or_null(scratch->read_scratch, in.dynamic.val_iso);
        c.max_val_iso = store_cstr_or_null(scratch->read_scratch, in.dynamic.max_val_iso);
        break;
      case formulon::FilterKind::kColor:
        if (in.color.dxf_id.has_value() && static_cast<std::size_t>(*in.color.dxf_id) < dxf_count) {
          c.has_dxf_index = 1;
          c.dxf_index = *in.color.dxf_id;
        }
        c.cell_color = in.color.cell_color ? 1 : 0;
        break;
      case formulon::FilterKind::kIcon:
        c.icon_set = static_cast<int32_t>(in.icon.icon_set);
        c.has_icon_index = in.icon.icon_id.has_value() ? 1 : 0;
        c.icon_index = saturate_int32(in.icon.icon_id.value_or(0U));
        break;
      case formulon::FilterKind::kNone:
        break;
    }
    columns.push_back(c);
  }

  reset_record(out);
  out->range = to_cell_rect(filter.range);
  out->column_count = static_cast<uint32_t>(columns.size());
  out->columns = scratch->filter_column_scratch.adopt(std::move(columns));
  if (filter.sort.has_value()) {
    const formulon::SortState& sort = *filter.sort;
    out->has_sort = 1;
    out->sort_ref = to_cell_rect(sort.ref);
    out->column_sort = sort.column_sort ? 1 : 0;
    out->case_sensitive = sort.case_sensitive ? 1 : 0;
    out->sort_method = static_cast<int32_t>(sort.sort_method);
    std::vector<fm_sort_condition_t> conditions;
    conditions.reserve(sort.conditions.size());
    for (const formulon::SortCondition& in : sort.conditions) {
      fm_sort_condition_t c{};
      c.ref = to_cell_rect(in.ref);
      c.descending = in.descending ? 1 : 0;
      c.sort_by = static_cast<int32_t>(in.sort_by);
      c.custom_list = store_cstr_or_null(scratch->read_scratch, in.custom_list);
      if (in.dxf_id.has_value() && static_cast<std::size_t>(*in.dxf_id) < dxf_count) {
        c.has_dxf_index = 1;
        c.dxf_index = *in.dxf_id;
      }
      c.icon_set = static_cast<int32_t>(in.icon_set);
      c.has_icon_index = in.icon_id.has_value() ? 1 : 0;
      c.icon_index = saturate_int32(in.icon_id.value_or(0U));
      conditions.push_back(c);
    }
    out->condition_count = static_cast<uint32_t>(conditions.size());
    out->conditions = scratch->sort_condition_scratch.adopt(std::move(conditions));
  }
}

// --- record -> model --------------------------------------------------------

fm_status_t check_array(const void* data, uint32_t count, const std::string& path) {
  if (data == nullptr && count != 0U) {
    return null_field(path);
  }
  return 0;
}

// `check_utf8` of a caller string the setter stores; NULL is left to the field's own rule.
fm_status_t check_text(const char* text, const std::string& field) {
  return text == nullptr ? 0 : check_utf8(text, "field", field);
}

// `was` is the stored column of the same `column_offset`, if any.
fm_status_t column_from_fm(const fm_filter_column_t& in, const std::string& path, std::size_t dxf_count,
                           const formulon::FilterColumn* was, formulon::FilterColumn* out) {
  const auto at = [&path](const char* member) { return member_path(path, member); };
  if (auto rc = check_enum_domain(in.kind, 0, static_cast<int64_t>(formulon::FilterKind::kIcon), at("kind").c_str());
      rc != 0) {
    return rc;
  }
  if (auto rc = check_flag(in.hidden_button, at("hidden_button").c_str()); rc != 0) {
    return rc;
  }
  if (auto rc = check_flag(in.show_button, at("show_button").c_str()); rc != 0) {
    return rc;
  }
  out->col_id = in.column_offset;
  out->hidden_button = in.hidden_button != 0;
  out->show_button = in.show_button != 0;
  out->kind = static_cast<formulon::FilterKind>(in.kind);
  switch (out->kind) {
    case formulon::FilterKind::kValues: {
      if (auto rc = check_array(in.values, in.value_count, at("values")); rc != 0) {
        return rc;
      }
      if (auto rc = check_array(in.date_groups, in.date_group_count, at("date_groups")); rc != 0) {
        return rc;
      }
      if (auto rc = check_flag(in.filter_blank, at("filter_blank").c_str()); rc != 0) {
        return rc;
      }
      out->values.blank = in.filter_blank != 0;
      for (uint32_t i = 0; i < in.value_count; ++i) {
        if (auto rc = check_text(in.values[i], element_path(at("values"), i)); rc != 0) {
          return rc;
        }
        out->values.values.push_back(text_or_empty(in.values[i]));
      }
      for (uint32_t i = 0; i < in.date_group_count; ++i) {
        const fm_date_group_item_t& g = in.date_groups[i];
        formulon::DateGroupItem item;
        if (const char* field =
                formulon::make_date_group_item(g.grouping, {g.year, g.month, g.day, g.hour, g.minute, g.second}, &item);
            field != nullptr) {
          const std::string group = element_path(at("date_groups"), i);
          return invalid_argument((member_path(group, field) + " is out of range").c_str(), member_path(group, field));
        }
        out->values.date_groups.push_back(item);
      }
      return 0;
    }
    case formulon::FilterKind::kCustom: {
      if (auto rc = check_array(in.conditions, in.condition_count, at("conditions")); rc != 0) {
        return rc;
      }
      if (in.condition_count < 1U || in.condition_count > 2U) {
        return invalid_argument((at("condition_count") + " must be 1 or 2 for a custom filter").c_str(),
                                "condition_count=" + std::to_string(in.condition_count));
      }
      // A condition always states a relational operator; the range members are not one.
      constexpr int64_t kFirstOp = FM_COMPARISON_OPERATOR_EQUAL;
      constexpr int64_t kLastOp = FM_COMPARISON_OPERATOR_GREATER_THAN_OR_EQUAL;
      if (auto rc = check_flag(in.custom_and, at("custom_and").c_str()); rc != 0) {
        return rc;
      }
      out->custom.and_join = in.custom_and != 0;
      for (uint32_t i = 0; i < in.condition_count; ++i) {
        const std::string op = member_path(element_path(at("conditions"), i), "op");
        if (auto rc = check_enum_domain(in.conditions[i].op, kFirstOp, kLastOp, op.c_str()); rc != 0) {
          return rc;
        }
        if (auto rc = check_text(in.conditions[i].value, member_path(element_path(at("conditions"), i), "value"));
            rc != 0) {
          return rc;
        }
        formulon::CustomFilter& filter = out->custom.filters.emplace_back();
        filter.op = filter_operator_from_c(in.conditions[i].op);
        filter.val = text_or_empty(in.conditions[i].value);
        // An entered criterion compares as Excel's dialog does; an xlsx reopen re-applies it as a pattern.
        filter.literal = formulon::custom_filter_entry_literal(filter.op, filter.val);
      }
      return 0;
    }
    case formulon::FilterKind::kTop10: {
      if (auto rc = check_flag(in.top, at("top").c_str()); rc != 0) {
        return rc;
      }
      if (auto rc = check_flag(in.percent, at("percent").c_str()); rc != 0) {
        return rc;
      }
      if (auto rc = check_flag(in.has_filter_val, at("has_filter_val").c_str()); rc != 0) {
        return rc;
      }
      if (auto rc = check_finite(in.top_val, at("top_val").c_str()); rc != 0) {
        return rc;
      }
      // Excel's top 10 entry keeps 1..500 items or at least 1 percent, truncating the amount it stores.
      double amount = in.top_val;
      const bool same_criterion = was != nullptr && was->kind == formulon::FilterKind::kTop10 &&
                                  was->top10.top == (in.top != 0) && was->top10.percent == (in.percent != 0);
      const std::optional<double> held = same_criterion ? std::optional<double>(was->top10.val) : std::nullopt;
      if (auto rc = check_top_amount(
              &amount, in.percent != 0 ? TopAmountBounds{1.0, std::nullopt, true} : TopAmountBounds{1.0, 500.0, true},
              held, at("top_val"), in.percent != 0 ? "percent=1" : "percent=0");
          rc != 0) {
        return rc;
      }
      if (in.has_filter_val != 0) {
        if (auto rc = check_finite(in.filter_val, at("filter_val").c_str()); rc != 0) {
          return rc;
        }
      }
      out->top10.top = in.top != 0;
      out->top10.percent = in.percent != 0;
      out->top10.val = amount;
      if (in.has_filter_val != 0) {
        out->top10.filter_val = in.filter_val;
      }
      return 0;
    }
    case formulon::FilterKind::kDynamic:
      if (auto rc = check_enum_domain(in.dynamic_type, 0, static_cast<int64_t>(formulon::DynamicFilterType::kM12),
                                      at("dynamic_type").c_str());
          rc != 0) {
        return rc;
      }
      if (auto rc = check_flag(in.has_dyn_val, at("has_dyn_val").c_str()); rc != 0) {
        return rc;
      }
      if (auto rc = check_flag(in.has_dyn_max_val, at("has_dyn_max_val").c_str()); rc != 0) {
        return rc;
      }
      if (in.has_dyn_val != 0) {
        if (auto rc = check_finite(in.dyn_val, at("dyn_val").c_str()); rc != 0) {
          return rc;
        }
      }
      if (in.has_dyn_max_val != 0) {
        if (auto rc = check_finite(in.dyn_max_val, at("dyn_max_val").c_str()); rc != 0) {
          return rc;
        }
      }
      if (auto rc = check_text(in.val_iso, at("val_iso")); rc != 0) {
        return rc;
      }
      if (auto rc = check_text(in.max_val_iso, at("max_val_iso")); rc != 0) {
        return rc;
      }
      out->dynamic.type = static_cast<formulon::DynamicFilterType>(in.dynamic_type);
      if (in.has_dyn_val != 0) {
        out->dynamic.val = in.dyn_val;
      }
      if (in.has_dyn_max_val != 0) {
        out->dynamic.max_val = in.dyn_max_val;
      }
      out->dynamic.val_iso = text_or_empty(in.val_iso);
      out->dynamic.max_val_iso = text_or_empty(in.max_val_iso);
      return 0;
    case formulon::FilterKind::kColor:
      if (auto rc = check_flag(in.has_dxf_index, at("has_dxf_index").c_str()); rc != 0) {
        return rc;
      }
      if (auto rc = check_flag(in.cell_color, at("cell_color").c_str()); rc != 0) {
        return rc;
      }
      if (in.has_dxf_index != 0) {
        if (auto rc = check_index(in.dxf_index, dxf_count, at("dxf_index").c_str()); rc != 0) {
          return rc;
        }
        out->color.dxf_id = in.dxf_index;
      }
      out->color.cell_color = in.cell_color != 0;
      return 0;
    case formulon::FilterKind::kIcon:
      if (auto rc = check_enum_domain(in.icon_set, 0, static_cast<int64_t>(formulon::cf::IconSetName::Five_Quarters),
                                      at("icon_set").c_str());
          rc != 0) {
        return rc;
      }
      if (auto rc = check_flag(in.has_icon_index, at("has_icon_index").c_str()); rc != 0) {
        return rc;
      }
      out->icon.icon_set = static_cast<formulon::cf::IconSetName>(in.icon_set);
      if (in.has_icon_index != 0) {
        if (auto rc =
                check_enum_domain(in.icon_index, 0, std::numeric_limits<int32_t>::max(), at("icon_index").c_str());
            rc != 0) {
          return rc;
        }
        out->icon.icon_id = static_cast<uint32_t>(in.icon_index);
      }
      return 0;
    case formulon::FilterKind::kNone:
      return 0;
  }
  return 0;
}

fm_status_t sort_condition_from_fm(const fm_sort_condition_t& in, const std::string& path, std::size_t dxf_count,
                                   formulon::SortCondition* out) {
  const auto at = [&path](const char* member) { return member_path(path, member); };
  if (auto rc = check_enum_domain(in.sort_by, 0, static_cast<int64_t>(formulon::SortBy::kIcon), at("sort_by").c_str());
      rc != 0) {
    return rc;
  }
  if (auto rc = check_enum_domain(in.icon_set, 0, static_cast<int64_t>(formulon::cf::IconSetName::Five_Quarters),
                                  at("icon_set").c_str());
      rc != 0) {
    return rc;
  }
  if (auto rc = check_flag(in.descending, at("descending").c_str()); rc != 0) {
    return rc;
  }
  if (auto rc = check_flag(in.has_dxf_index, at("has_dxf_index").c_str()); rc != 0) {
    return rc;
  }
  if (auto rc = check_flag(in.has_icon_index, at("has_icon_index").c_str()); rc != 0) {
    return rc;
  }
  if (in.has_dxf_index != 0) {
    if (auto rc = check_index(in.dxf_index, dxf_count, at("dxf_index").c_str()); rc != 0) {
      return rc;
    }
  }
  if (auto rc = check_text(in.custom_list, at("custom_list")); rc != 0) {
    return rc;
  }
  out->ref = to_merge_range(in.ref);
  out->descending = in.descending != 0;
  out->sort_by = static_cast<formulon::SortBy>(in.sort_by);
  out->custom_list = text_or_empty(in.custom_list);
  if (in.has_dxf_index != 0) {
    out->dxf_id = in.dxf_index;
  }
  out->icon_set = static_cast<formulon::cf::IconSetName>(in.icon_set);
  if (in.has_icon_index != 0) {
    if (auto rc = check_enum_domain(in.icon_index, 0, std::numeric_limits<int32_t>::max(), at("icon_index").c_str());
        rc != 0) {
      return rc;
    }
    out->icon_id = static_cast<uint32_t>(in.icon_index);
  }
  return 0;
}

// `stored` is the filter the setter replaces, if any; its top 10 amounts are taken back as stored.
fm_status_t filter_from_fm(const fm_auto_filter_t& in, const std::string& path, std::size_t dxf_count,
                           const formulon::AutoFilter* stored, formulon::AutoFilter* out) {
  const auto at = [&path](const char* member) { return member_path(path, member); };
  if (auto rc = check_array(in.columns, in.column_count, at("columns")); rc != 0) {
    return rc;
  }
  out->range = to_merge_range(in.range);
  for (uint32_t i = 0; i < in.column_count; ++i) {
    formulon::FilterColumn column;
    const formulon::FilterColumn* was = nullptr;
    if (stored != nullptr) {
      for (const formulon::FilterColumn& old : stored->columns) {
        if (old.col_id == in.columns[i].column_offset) {
          was = &old;
          break;
        }
      }
    }
    if (auto rc = column_from_fm(in.columns[i], element_path(at("columns"), i), dxf_count, was, &column); rc != 0) {
      return rc;
    }
    out->columns.push_back(std::move(column));
  }
  if (auto rc = check_flag(in.has_sort, at("has_sort").c_str()); rc != 0) {
    return rc;
  }
  if (in.has_sort == 0) {
    return 0;
  }
  if (auto rc = check_array(in.conditions, in.condition_count, at("conditions")); rc != 0) {
    return rc;
  }
  if (auto rc = check_enum_domain(in.sort_method, 0, static_cast<int64_t>(formulon::SortMethod::kStroke),
                                  at("sort_method").c_str());
      rc != 0) {
    return rc;
  }
  if (auto rc = check_flag(in.column_sort, at("column_sort").c_str()); rc != 0) {
    return rc;
  }
  if (auto rc = check_flag(in.case_sensitive, at("case_sensitive").c_str()); rc != 0) {
    return rc;
  }
  formulon::SortState sort;
  sort.ref = to_merge_range(in.sort_ref);
  sort.column_sort = in.column_sort != 0;
  sort.case_sensitive = in.case_sensitive != 0;
  sort.sort_method = static_cast<formulon::SortMethod>(in.sort_method);
  for (uint32_t i = 0; i < in.condition_count; ++i) {
    formulon::SortCondition condition;
    if (auto rc = sort_condition_from_fm(in.conditions[i], element_path(at("conditions"), i), dxf_count, &condition);
        rc != 0) {
      return rc;
    }
    sort.conditions.push_back(std::move(condition));
  }
  out->sort = std::move(sort);
  return 0;
}

// Keeps a stored icon index past int32 when the record restates its saturated report.
void keep_held_icon(std::optional<uint32_t>& now, const std::optional<uint32_t>& was) {
  if (now.has_value() && was.has_value() && is_held_setting(static_cast<int32_t>(*now), *was)) {
    now = was;
  }
}

// Copies from `existing` what the C records have no slot for: unmodelled
// attributes and extensions of the filter, its sort state and each column
// (matched by `col_id`), a values filter's `calendarType` and date-group form, and the literal
// bit of a custom column set back unchanged: only a re-entered criterion
// takes the entry rule. A held icon index past int32 is kept for a column
// and for a sort condition at the same position and ref.
void carry_unmodelled(const formulon::AutoFilter& existing, formulon::AutoFilter* model) {
  model->extra_attrs = existing.extra_attrs;
  model->ext_lst_xml = existing.ext_lst_xml;
  if (model->sort.has_value() && existing.sort.has_value()) {
    model->sort->extra_attrs = existing.sort->extra_attrs;
    model->sort->ext_lst_xml = existing.sort->ext_lst_xml;
    const std::size_t shared = std::min(model->sort->conditions.size(), existing.sort->conditions.size());
    for (std::size_t i = 0; i < shared; ++i) {
      formulon::SortCondition& now = model->sort->conditions[i];
      const formulon::SortCondition& was = existing.sort->conditions[i];
      if (now.ref == was.ref) {
        keep_held_icon(now.icon_id, was.icon_id);
      }
    }
  }
  for (formulon::FilterColumn& column : model->columns) {
    for (const formulon::FilterColumn& old : existing.columns) {
      if (old.col_id != column.col_id) {
        continue;
      }
      column.extra_attrs = old.extra_attrs;
      column.extra_xml = old.extra_xml;
      column.ext_xml = old.ext_xml;
      column.values.calendar_type = old.values.calendar_type;
      if (column.kind == formulon::FilterKind::kValues && old.kind == formulon::FilterKind::kValues &&
          !column.values.date_groups.empty()) {
        column.values.plain_date_groups = old.values.plain_date_groups;
      }
      if (column.kind == formulon::FilterKind::kIcon && old.kind == formulon::FilterKind::kIcon) {
        keep_held_icon(column.icon.icon_id, old.icon.icon_id);
      }
      if (column.kind == formulon::FilterKind::kCustom && old.kind == formulon::FilterKind::kCustom &&
          column.custom.and_join == old.custom.and_join && column.custom.filters.size() == old.custom.filters.size()) {
        for (std::size_t i = 0; i < column.custom.filters.size(); ++i) {
          formulon::CustomFilter& now = column.custom.filters[i];
          const formulon::CustomFilter& was = old.custom.filters[i];
          if (now.op == was.op && now.val == was.val) {
            now.literal = was.literal;
          }
        }
      }
      break;
    }
  }
}

// Drops every column criterion. A column that still carries a button
// setting or retained markup stays, without a criterion.
void drop_criteria(formulon::AutoFilter& filter) {
  std::vector<formulon::FilterColumn> kept;
  for (formulon::FilterColumn& column : filter.columns) {
    formulon::FilterColumn bare;
    bare.col_id = column.col_id;
    bare.hidden_button = column.hidden_button;
    bare.show_button = column.show_button;
    bare.extra_attrs = std::move(column.extra_attrs);
    bare.extra_xml = std::move(column.extra_xml);
    bare.ext_xml = std::move(column.ext_xml);
    if (bare.hidden_button || !bare.show_button || !bare.extra_attrs.empty() || !bare.extra_xml.empty() ||
        !bare.ext_xml.empty()) {
      kept.push_back(std::move(bare));
    }
  }
  filter.columns = std::move(kept);
}

// --- shared bodies ----------------------------------------------------------

fm_status_t get_body(const fm_workbook_t* wb, const Target& target, int32_t* out_present, fm_auto_filter_t* out) {
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  if (target.filter == nullptr) {
    reset_record(out);
    *out_present = 0;
    return 0;
  }
  if (auto rc = require_typed(target); rc != 0) {
    return rc;
  }
  publish(wb, *target.filter, out);
  *out_present = 1;
  return 0;
}

fm_status_t store(fm_workbook_t* wb, const Target& target, formulon::AutoFilter filter) {
  formulon::Workbook& book = wb->workbook();
  auto result = target.table.has_value() ? book.set_table_auto_filter(*target.table, std::move(filter))
                                         : book.set_sheet_auto_filter(target.sheet, std::move(filter));
  return finish_status(result);
}

// An AutoFilter set on a sheet edits a PivotTable source it overlaps. The readers write through the Workbook
// setter and leave the flag alone.
fm_status_t prepare_filter(fm_workbook_t* wb, const Target& target, const fm_auto_filter_t* filter,
                           formulon::AutoFilter* model) {
  if (auto rc = check_record_size(*filter); rc != 0) {
    return rc;
  }
  const formulon::AutoFilter* stored =
      target.filter != nullptr && !target.filter->is_opaque() ? target.filter : nullptr;
  if (auto rc = filter_from_fm(*filter, "filter", wb->workbook().styles().dxfs.size(), stored, model); rc != 0) {
    return rc;
  }
  // Checked before the edit gate, so a refused filter leaves the workbook and its pending recalc alone.
  if (auto valid = formulon::validate_auto_filter_entry(*model); !valid) {
    return invalid_argument(valid.error().message.c_str());
  }
  return 0;
}

fm_status_t apply_set_filter(fm_workbook_t* wb, const Target& target, formulon::AutoFilter model) {
  if (target.filter != nullptr && !target.filter->is_opaque()) {
    carry_unmodelled(*target.filter, &model);
  }
  const formulon::MergeRange range = model.range;
  if (auto rc = store(wb, target, std::move(model)); rc != 0) {
    return rc;
  }
  if (!target.table.has_value()) {
    formulon::pivot::mark_sources_edited(wb->workbook(), target.sheet, range);
  }
  return 0;
}

fm_status_t remove_body(fm_workbook_t* wb, const Target& target) {
  if (target.filter == nullptr) {
    return 0;
  }
  formulon::Workbook& book = wb->workbook();
  auto result = target.table.has_value() ? book.remove_table_auto_filter(*target.table)
                                         : book.remove_sheet_auto_filter(target.sheet);
  return finish_status(result);
}

fm_status_t apply_body(fm_workbook_t* wb, const Target& target) {
  // Copied: the row edits must not read through storage the workbook owns.
  formulon::AutoFilter filter = *target.filter;
  // A loaded filter the entry rule refuses is kept as read, so the store below cannot refuse after rows are hidden.
  const bool record = static_cast<bool>(formulon::validate_auto_filter_entry(filter));
  std::vector<std::optional<double>> top10_values;
  auto result = formulon::apply_auto_filter(wb->workbook(), target.sheet, filter, {}, &top10_values);
  if (!result || !record) {
    return finish_status(result);
  }
  // Each applied top 10 column keeps the value it compared against, as Excel saves it.
  bool changed = false;
  for (std::size_t i = 0; i < filter.columns.size(); ++i) {
    formulon::Top10Filter& top10 = filter.columns[i].top10;
    if (filter.columns[i].kind == formulon::FilterKind::kTop10 && top10_values[i].has_value() &&
        top10.filter_val != top10_values[i]) {
      top10.filter_val = top10_values[i];
      changed = true;
    }
  }
  return changed ? store(wb, target, std::move(filter)) : 0;
}

fm_status_t clear_body(fm_workbook_t* wb, const Target& target) {
  formulon::AutoFilter filter = *target.filter;
  drop_criteria(filter);
  if (auto rc = store(wb, target, filter); rc != 0) {
    return rc;
  }
  auto result = formulon::apply_auto_filter(wb->workbook(), target.sheet, filter);
  return finish_status(result);
}

fm_status_t evaluate_body(const fm_workbook_t* wb, const Target& target, uint8_t* out, size_t capacity,
                          size_t* out_count, uint32_t* out_first_row) {
  if (auto rc = require_typed(target); rc != 0) {
    return rc;
  }
  const formulon::Workbook& book = wb->workbook();
  ASSIGN_OR_RETURN_WITH(const std::vector<bool> flags,
                        formulon::evaluate_auto_filter(book, book.sheet(target.sheet), *target.filter), set_last_error);
  const std::size_t written = std::min(capacity, flags.size());
  for (std::size_t i = 0; i < written; ++i) {
    out[i] = flags[i] ? 1U : 0U;
  }
  *out_count = flags.size();
  *out_first_row = target.filter->range.first_row + 1U;
  return 0;
}

bool evaluate_args_missing(const uint8_t* out, size_t capacity, const size_t* out_count,
                           const uint32_t* out_first_row) {
  return out_count == nullptr || out_first_row == nullptr || (out == nullptr && capacity > 0U);
}

// The whole of apply and clear, on the sheet's filter or on its table `table_index`.
fm_status_t auto_filter_body_edit(fm_workbook_t* wb, std::size_t sheet_index, std::optional<std::size_t> table_index,
                                  fm_status_t (*body)(fm_workbook_t*, const Target&)) {
  Target target;
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = resolve_target(wb, sheet_index, table_index, &target); rc != 0) {
    return rc;
  }
  if (auto rc = require_typed(target); rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = body(wb, target);
  return finish_counted_edit(wb, applied, {1U, false});
}

// The whole of set, on the sheet's filter or on its table `table_index`; a NULL `filter` removes it.
fm_status_t auto_filter_set_edit(fm_workbook_t* wb, std::size_t sheet_index, std::optional<std::size_t> table_index,
                                 const fm_auto_filter_t* filter) {
  Target target;
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = resolve_target(wb, sheet_index, table_index, &target); rc != 0) {
    return rc;
  }
  formulon::AutoFilter model;
  if (filter != nullptr) {
    if (auto rc = prepare_filter(wb, target, filter, &model); rc != 0) {
      return rc;
    }
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied =
      filter == nullptr ? remove_body(wb, target) : apply_set_filter(wb, target, std::move(model));
  return finish_counted_edit(wb, applied, {1U, false});
}

}  // namespace

// --- sheet ------------------------------------------------------------------

extern "C" fm_status_t fm_sheet_get_auto_filter(const fm_workbook_t* wb, size_t sheet_index, int32_t* out_present,
                                                fm_auto_filter_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (out_present == nullptr || out == nullptr) {
    return null_argument(out_present == nullptr ? "out_present" : "out");
  }
  Target target;
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = resolve_sheet(wb, sheet_index, &target); rc != 0) {
    return rc;
  }
  return get_body(wb, target, out_present, out);
}

extern "C" fm_status_t fm_sheet_set_auto_filter(fm_workbook_t* wb, size_t sheet_index, const fm_auto_filter_t* filter) {
  clear_last_error();
  return auto_filter_set_edit(wb, sheet_index, std::nullopt, filter);
}

extern "C" fm_status_t fm_sheet_apply_auto_filter(fm_workbook_t* wb, size_t sheet_index) {
  clear_last_error();
  return auto_filter_body_edit(wb, sheet_index, std::nullopt, apply_body);
}

extern "C" fm_status_t fm_sheet_clear_auto_filter_criteria(fm_workbook_t* wb, size_t sheet_index) {
  clear_last_error();
  return auto_filter_body_edit(wb, sheet_index, std::nullopt, clear_body);
}

extern "C" fm_status_t fm_sheet_evaluate_auto_filter(const fm_workbook_t* wb, size_t sheet_index, uint8_t* out,
                                                     size_t capacity, size_t* out_count, uint32_t* out_first_row) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (evaluate_args_missing(out, capacity, out_count, out_first_row)) {
    return null_argument();
  }
  Target target;
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = resolve_sheet(wb, sheet_index, &target); rc != 0) {
    return rc;
  }
  if (auto rc = ensure_calculated(wb); rc != 0) {
    return rc;
  }
  return evaluate_body(wb, target, out, capacity, out_count, out_first_row);
}

// --- table ------------------------------------------------------------------

extern "C" fm_status_t fm_sheet_get_table_auto_filter(const fm_workbook_t* wb, size_t sheet_index, size_t table_index,
                                                      int32_t* out_present, fm_auto_filter_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (out_present == nullptr || out == nullptr) {
    return null_argument(out_present == nullptr ? "out_present" : "out");
  }
  Target target;
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = resolve_table(wb, sheet_index, table_index, &target); rc != 0) {
    return rc;
  }
  return get_body(wb, target, out_present, out);
}

extern "C" fm_status_t fm_sheet_set_table_auto_filter(fm_workbook_t* wb, size_t sheet_index, size_t table_index,
                                                      const fm_auto_filter_t* filter) {
  clear_last_error();
  return auto_filter_set_edit(wb, sheet_index, table_index, filter);
}

extern "C" fm_status_t fm_sheet_apply_table_auto_filter(fm_workbook_t* wb, size_t sheet_index, size_t table_index) {
  clear_last_error();
  return auto_filter_body_edit(wb, sheet_index, table_index, apply_body);
}

extern "C" fm_status_t fm_sheet_clear_table_auto_filter_criteria(fm_workbook_t* wb, size_t sheet_index,
                                                                 size_t table_index) {
  clear_last_error();
  return auto_filter_body_edit(wb, sheet_index, table_index, clear_body);
}

extern "C" fm_status_t fm_sheet_evaluate_table_auto_filter(const fm_workbook_t* wb, size_t sheet_index,
                                                           size_t table_index, uint8_t* out, size_t capacity,
                                                           size_t* out_count, uint32_t* out_first_row) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (evaluate_args_missing(out, capacity, out_count, out_first_row)) {
    return null_argument();
  }
  Target target;
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = resolve_table(wb, sheet_index, table_index, &target); rc != 0) {
    return rc;
  }
  if (auto rc = ensure_calculated(wb); rc != 0) {
    return rc;
  }
  return evaluate_body(wb, target, out, capacity, out_count, out_first_row);
}

extern "C" fm_status_t fm_sheet_get_auto_filter_xml(const fm_workbook_t* wb, size_t sheet_index, const char** out_xml) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (out_xml == nullptr) {
    return null_argument("out_xml");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  *out_xml = publish_scratch(wb, formulon::io::auto_filter_xml(wb->workbook().sheet(sheet_index).auto_filter()));
  return 0;
}

static fm_status_t apply_set_auto_filter_xml(fm_workbook_t* wb, size_t sheet_index, const std::string& fragment) {
  // Routed through the workbook so `_FilterDatabase` and SUBTOTAL/AGGREGATE
  // dirty state follow the change.
  RETURN_IF_ERROR_WITH(wb->workbook().set_sheet_auto_filter_xml(sheet_index, fragment), set_last_error);
  if (const formulon::AutoFilter* filter = wb->workbook().sheet(sheet_index).auto_filter(); filter != nullptr) {
    formulon::pivot::mark_sources_edited(wb->workbook(), sheet_index, filter->range);
  }
  return 0;
}

extern "C" fm_status_t fm_sheet_set_auto_filter_xml(fm_workbook_t* wb, size_t sheet_index, const char* xml) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  // NULL removes the AutoFilter; an empty string is not one element.
  std::string fragment = text_or_empty(xml);
  if (xml != nullptr) {
    if (auto rc = check_utf8(fragment, "element=autoFilter"); rc != 0) {
      return rc;
    }
    FragmentValidation validation = validate_single_element_fragment(fragment, "autoFilter");
    if (!validation.valid) {
      return invalid_argument("xml is not a valid autoFilter element", validation.context);
    }
    fragment = std::move(validation.canonical);
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_set_auto_filter_xml(wb, sheet_index, fragment);
  return finish_counted_edit(wb, applied, {1U, false});
}
