//
// C ABI - custom table / PivotTable styles (`<tableStyles>` in styles.xml).

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <tuple>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/enum_map.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "c_api/parts/table_style_defaults.h"
#include "sheet_name.h"
#include "styles.h"
#include "utils/error.h"
#include "workbook.h"

using formulon::c_api::parts::begin_record;
using formulon::c_api::parts::c_str_or_null;
using formulon::c_api::parts::check_enum_domain;
using formulon::c_api::parts::check_flag;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_patch_op;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_tristate;
using formulon::c_api::parts::check_utf8;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::element_path;
using formulon::c_api::parts::finish_status;
using formulon::c_api::parts::fresh_arena;
using formulon::c_api::parts::fresh_read_scratch;
using formulon::c_api::parts::invalid_argument;
using formulon::c_api::parts::kTableStyleElementTypeTokens;
using formulon::c_api::parts::member_path;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::null_field;
using formulon::c_api::parts::ordinal_of;
using formulon::c_api::parts::quoted_context;
using formulon::c_api::parts::reset_record;
using formulon::c_api::parts::set_binding_error;
using formulon::c_api::parts::token_of;
using formulon::c_api::parts::tristate_of;

namespace {

/// True for a built-in style name such as `TableStyleMedium2`, `PivotStyleDark28` or
/// `SlicerStyleLight1`, which a custom style may not take.
bool is_builtin_style_name(std::string_view name) {
  return formulon::builtin_style_family(name) != formulon::BuiltinStyleFamily::kNone;
}

// The custom style `name` resolves to (`sheet_names::resolve_named`), or `section.styles.size()` when none.
std::size_t find_style(const formulon::TableStylesSection& section, std::string_view name) {
  const std::size_t found = formulon::sheet_names::resolve_named(section.styles, name);
  return found == formulon::sheet_names::kNotFound ? section.styles.size() : found;
}

// A replacement whose flags exclude a kind must not strand a table, a PivotTable or a default of that kind.
fm_status_t check_replacement_keeps_users(const formulon::Workbook& book, std::size_t index,
                                          const formulon::CustomTableStyle& next) {
  const formulon::TableStylesSection& section = book.styles().table_styles;
  for (const formulon::StyleKind kind : {formulon::StyleKind::kTable, formulon::StyleKind::kPivot}) {
    const bool table = kind == formulon::StyleKind::kTable;
    if (table ? next.table : next.pivot) {
      continue;
    }
    const std::size_t users = book.style_users(index, kind);
    if (users == 0U) {
      continue;
    }
    const std::string_view default_name = table ? section.effective_table_default() : section.effective_pivot_default();
    const bool default_uses = formulon::sheet_names::resolve_named(section.styles, default_name) == index;
    const char* const needs =
        table ? "; the new style must apply to tables" : "; the new style must apply to PivotTables";
    const std::string context =
        quoted_context("name", next.name) + (table ? " kind=table" : " kind=pivot") + " users=" + std::to_string(users);
    const bool listed_user = users > (default_uses ? 1U : 0U);
    const std::string message =
        listed_user
            ? std::string(table ? "table style is in use by a table" : "table style is in use by a PivotTable") + needs
            : std::string(table ? "table style is the default table style"
                                : "table style is the default PivotTable style") +
                  needs;
    return formulon::c_api::parts::precondition_failed(message.c_str(), context);
  }
  return 0;
}

}  // namespace

namespace formulon::c_api::parts {

std::string_view default_table_style_name(const formulon::Workbook& book) {
  return book.styles().table_styles.effective_table_default();
}

std::string_view default_pivot_style_name(const formulon::Workbook& book) {
  return book.styles().table_styles.effective_pivot_default();
}

fm_status_t check_default_style_kind(const formulon::Workbook& book, formulon::StyleKind kind) {
  const bool table = kind == formulon::StyleKind::kTable;
  const std::string_view name = table ? default_table_style_name(book) : default_pivot_style_name(book);
  if (book.check_style_kind(name, kind).has_value()) {
    return 0;
  }
  return precondition_failed(table ? "the workbook's default table style does not apply to tables"
                                   : "the workbook's default PivotTable style does not apply to PivotTables",
                             "default=\"" + std::string(name) + "\"" + (table ? " kind=table" : " kind=pivot"));
}

}  // namespace formulon::c_api::parts

extern "C" fm_status_t fm_workbook_get_table_style_count(const fm_workbook_t* wb, size_t* out_count) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_count}); rc != 0) {
    return rc;
  }
  *out_count = wb->workbook().styles().table_styles.styles.size();
  return 0;
}

extern "C" fm_status_t fm_workbook_get_table_style_at(const fm_workbook_t* wb, size_t index, fm_table_style_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  const auto& styles = wb->workbook().styles().table_styles.styles;
  if (auto rc = check_index(index, styles.size(), "index"); rc != 0) {
    return rc;
  }
  const formulon::CustomTableStyle& style = styles[index];
  std::vector<fm_table_style_element_t> elements;
  elements.reserve(style.elements.size());
  for (const formulon::TableStyleElement& element : style.elements) {
    fm_table_style_element_t c{};
    c.type = ordinal_of(kTableStyleElementTypeTokens, element.type, -1);
    c.size = element.size;
    if (element.dxf_id.has_value() && static_cast<std::size_t>(*element.dxf_id) < wb->workbook().styles().dxfs.size()) {
      c.has_dxf_index = 1;
      c.dxf_index = *element.dxf_id;
    }
    elements.push_back(c);
  }
  fresh_read_scratch(wb);
  auto& element_arena = fresh_arena(wb, &fm_workbook_t::table_style_element_scratch);
  reset_record(out);
  out->name = style.name.c_str();
  out->pivot = tristate_of(style.pivot);
  out->table = tristate_of(style.table);
  out->element_count = static_cast<uint32_t>(elements.size());
  out->elements = element_arena.adopt(std::move(elements));
  return 0;
}

extern "C" fm_status_t fm_workbook_get_table_style(const fm_workbook_t* wb, const char* name, int32_t* out_present,
                                                   fm_table_style_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {name, out_present, out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({name}); rc != 0) {
    return rc;
  }
  if (auto rc = begin_record(out); rc != 0) {
    return rc;
  }
  *out_present = 0;
  const formulon::TableStylesSection& section = wb->workbook().styles().table_styles;
  const std::size_t index = find_style(section, name);
  if (index >= section.styles.size()) {
    return 0;
  }
  *out_present = 1;
  return fm_workbook_get_table_style_at(wb, index, out);
}

extern "C" fm_status_t fm_workbook_set_table_style(fm_workbook_t* wb, const fm_table_style_t* style) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {style}); rc != 0) {
    return rc;
  }
  if (style->name == nullptr || (style->element_count != 0U && style->elements == nullptr)) {
    return null_argument();
  }
  if (auto rc = check_record_size(*style); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({style->name}); rc != 0) {
    return rc;
  }
  const std::string_view name = style->name;
  if (name.empty()) {
    return invalid_argument("style.name must not be empty", "style.name=");
  }
  if (is_builtin_style_name(name)) {
    return invalid_argument("style.name must not be a built-in style name", quoted_context("name", name));
  }
  if (auto rc = check_tristate(style->pivot, "style.pivot"); rc != 0) {
    return rc;
  }
  if (auto rc = check_tristate(style->table, "style.table"); rc != 0) {
    return rc;
  }
  formulon::StylesTable& styles = wb->workbook().mutable_styles();
  formulon::CustomTableStyle next;
  next.name = std::string(name);
  next.pivot = style->pivot != FM_TRISTATE_FALSE;
  next.table = style->table != FM_TRISTATE_FALSE;
  next.elements.reserve(style->element_count);
  for (uint32_t i = 0; i < style->element_count; ++i) {
    const fm_table_style_element_t& in = style->elements[i];
    const std::string at = element_path("style.elements", i);
    if (auto rc = check_enum_domain(in.type, FM_TABLE_STYLE_ELEMENT_TYPE_WHOLE_TABLE,
                                    FM_TABLE_STYLE_ELEMENT_TYPE_PAGE_FIELD_VALUES, member_path(at, "type").c_str());
        rc != 0) {
      return rc;
    }
    const std::string_view type = token_of(kTableStyleElementTypeTokens, in.type);
    const std::string context = "element=" + std::to_string(i) + " type=" + std::string(type);
    for (const formulon::TableStyleElement& earlier : next.elements) {
      if (earlier.type == type) {
        return invalid_argument((member_path(at, "type") + " must not repeat an earlier element").c_str(), context);
      }
    }
    if (in.size == 0U) {
      return invalid_argument((member_path(at, "size") + " must be at least 1").c_str(), context);
    }
    if (auto rc = check_flag(in.has_dxf_index, member_path(at, "has_dxf_index").c_str()); rc != 0) {
      return rc;
    }
    if (in.has_dxf_index != 0) {
      const std::string field = member_path(at, "dxf_index");
      if (auto rc = check_index(in.dxf_index, styles.dxfs.size(), field.c_str()); rc != 0) {
        return rc;
      }
    }
    formulon::TableStyleElement element;
    element.type = std::string(type);
    element.size = in.size;
    if (in.has_dxf_index != 0) {
      element.dxf_id = in.dxf_index;
    }
    next.elements.push_back(std::move(element));
  }

  formulon::TableStylesSection& section = styles.table_styles;
  if (!section.present) {
    section.present = true;
    section.default_table_style = std::string(formulon::kBuiltinDefaultTableStyle);
    section.default_pivot_style = std::string(formulon::kBuiltinDefaultPivotStyle);
  }
  const std::size_t existing = find_style(section, name);
  if (existing < section.styles.size()) {
    if (auto rc = check_replacement_keeps_users(wb->workbook(), existing, next); rc != 0) {
      return rc;
    }
    // Attributes the record does not carry (`xr9:uid`) stay with the style.
    next.extra_attrs = std::move(section.styles[existing].extra_attrs);
    section.styles[existing] = std::move(next);
  } else if (std::any_of(section.styles.begin(), section.styles.end(), [&](const auto& other) {
               return formulon::sheet_names::write_collides(other.name, next.name);
             })) {
    return set_binding_error(formulon::FormulonErrorCode::kAlreadyExists, "name already in use",
                             quoted_context("name", next.name));
  } else {
    section.styles.push_back(std::move(next));
  }
  return 0;
}

extern "C" fm_status_t fm_workbook_remove_table_style(fm_workbook_t* wb, const char* name) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {name}); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({name}); rc != 0) {
    return rc;
  }
  return finish_status(wb->workbook().remove_table_style(name));
}

extern "C" fm_status_t fm_workbook_get_table_style_defaults(const fm_workbook_t* wb, fm_table_style_defaults_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  if (auto rc = begin_record(out); rc != 0) {
    return rc;
  }
  const formulon::TableStylesSection& section = wb->workbook().styles().table_styles;
  out->table_style_name = c_str_or_null(section.default_table_style);
  out->pivot_style_name = c_str_or_null(section.default_pivot_style);
  return 0;
}

extern "C" fm_status_t fm_workbook_update_table_style_defaults(fm_workbook_t* wb,
                                                               const fm_table_style_defaults_patch_t* patch) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {patch}); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*patch); rc != 0) {
    return rc;
  }
  // The whole patch is checked before anything changes.
  for (const auto& [op, name, field] : {std::tuple<fm_patch_op_t, const char*, const char*>{
                                            patch->table_style_name_op, patch->table_style_name, "table_style_name"},
                                        {patch->pivot_style_name_op, patch->pivot_style_name, "pivot_style_name"}}) {
    if (auto rc = check_patch_op(op, field, true); rc != 0) {
      return rc;
    }
    if (op == FM_PATCH_OP_SET) {
      if (name == nullptr) {
        return null_field(field);
      }
      if (name[0] == '\0') {
        return invalid_argument((std::string(field) + " must not be empty").c_str(), std::string(field) + "=");
      }
      if (auto rc = check_utf8(name, "field", field); rc != 0) {
        return rc;
      }
      const bool table = field == std::string_view("table_style_name");
      if (auto rc = finish_status(wb->workbook().check_style_kind(
              name, table ? formulon::StyleKind::kTable : formulon::StyleKind::kPivot, field));
          rc != 0) {
        return rc;
      }
    }
  }
  if (patch->table_style_name_op == FM_PATCH_OP_KEEP && patch->pivot_style_name_op == FM_PATCH_OP_KEEP) {
    return 0;
  }
  formulon::TableStylesSection& section = wb->workbook().mutable_styles().table_styles;
  if (patch->table_style_name_op != FM_PATCH_OP_KEEP) {
    section.default_table_style = patch->table_style_name_op == FM_PATCH_OP_SET ? patch->table_style_name : "";
  }
  if (patch->pivot_style_name_op != FM_PATCH_OP_KEEP) {
    section.default_pivot_style = patch->pivot_style_name_op == FM_PATCH_OP_SET ? patch->pivot_style_name : "";
  }
  section.present = true;
  return 0;
}
