//
// C ABI - sheet data validations: reading, adding, updating and removing them.

#include <array>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <utility>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/enum_map.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "sheet.h"
#include "utils/status_macros.h"
#include "workbook.h"

using formulon::c_api::parts::c_str_or_null;
using formulon::c_api::parts::check_flag;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_stored_formula;
using formulon::c_api::parts::check_utf8;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::display_formula_text;
using formulon::c_api::parts::finish_status;
using formulon::c_api::parts::fresh_read_scratch;
using formulon::c_api::parts::ingest_entered_formula;
using formulon::c_api::parts::invalid_argument;
using formulon::c_api::parts::merge_ranges_from_c;
using formulon::c_api::parts::not_found;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::publish_scratch;
using formulon::c_api::parts::quoted_context;
using formulon::c_api::parts::reset_record;
using formulon::c_api::parts::set_last_error;
using formulon::c_api::parts::SheetUse;
using formulon::c_api::parts::store_cstr;
using formulon::c_api::parts::text_or_empty;
using formulon::c_api::parts::tristate_of;
using formulon::c_api::parts::validate;
using formulon::c_api::parts::validation_operator_from_c;
using formulon::c_api::parts::validation_operator_to_c;
using formulon::c_api::parts::with_formula_prefix;

namespace {

/// DEFAULT resolves to true, Excel's default for every tristate in this file's records.
bool tristate_to_bool(std::int32_t value) {
  return value != FM_TRISTATE_FALSE;
}

}  // namespace

// `fm_cell_rect_t` and `formulon::MergeRange` must remain layout-compatible
// so `fm_sheet_get_validation_at` can hand out the engine-side
// `std::vector<MergeRange>::data()` directly via `reinterpret_cast`. Both
// types are POD with four `uint32_t` fields in identical order; the static
// asserts below pin that contract so any future change to either struct
// trips a compile-time error.
static_assert(sizeof(fm_cell_rect_t) == sizeof(formulon::MergeRange),
              "fm_cell_rect_t / MergeRange size mismatch breaks validation getter");
static_assert(alignof(fm_cell_rect_t) == alignof(formulon::MergeRange),
              "fm_cell_rect_t / MergeRange alignment mismatch breaks validation getter");
static_assert(offsetof(fm_cell_rect_t, first_row) == offsetof(formulon::MergeRange, first_row),
              "cell rect field first_row layout mismatch");
static_assert(offsetof(fm_cell_rect_t, first_col) == offsetof(formulon::MergeRange, first_col),
              "cell rect field first_col layout mismatch");
static_assert(offsetof(fm_cell_rect_t, last_row) == offsetof(formulon::MergeRange, last_row),
              "cell rect field last_row layout mismatch");
static_assert(offsetof(fm_cell_rect_t, last_col) == offsetof(formulon::MergeRange, last_col),
              "cell rect field last_col layout mismatch");

extern "C" fm_status_t fm_sheet_get_validation_count(const fm_workbook_t* wb, std::size_t sheet_index,
                                                     std::size_t* out_count) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_count}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  *out_count = wb->workbook().sheet(sheet_index).validations().size();
  return 0;
}

namespace {

/// Writes validation `index` of `sheet_index` into `out`; its strings live in the read scratch.
void fill_validation(const fm_workbook_t* wb, std::size_t sheet_index, std::size_t index, fm_data_validation_t* out) {
  const formulon::Workbook& book = wb->workbook();
  const formulon::DataValidation& v = book.sheet(sheet_index).validations()[index];
  // Ranges are layout-compatible (see static_asserts above), so we hand
  // out the engine-side vector buffer directly. The lifetime contract
  // documented in the header (valid until the next mutation that
  // touches the validation list) follows naturally from
  // `std::vector::data()` invalidation rules.
  out->ranges = v.ranges.empty() ? nullptr : reinterpret_cast<const fm_cell_rect_t*>(v.ranges.data());
  out->range_count = static_cast<std::uint32_t>(v.ranges.size());
  out->type = v.type;
  out->op = validation_operator_to_c(v.op);
  out->error_style = v.error_style;
  out->allow_blank = tristate_of(v.allow_blank);
  out->show_input_message = tristate_of(v.show_input_message);
  out->show_error_message = tristate_of(v.show_error_message);
  out->show_in_cell_dropdown = tristate_of(v.show_dropdown);
  formulon::c_api::parts::TextStore& store = fresh_read_scratch(wb);
  out->id =
      store_cstr(store, formulon::c_api::parts::format_runtime_id(book.validation_runtime_id(sheet_index, index)));
  out->formula1 = nullptr;
  out->formula2 = nullptr;
  if (!v.formula1.empty()) {
    out->formula1 = store_cstr(store, with_formula_prefix(display_formula_text(book, v.formula1, {})));
  }
  if (!v.formula2.empty()) {
    out->formula2 = store_cstr(store, with_formula_prefix(display_formula_text(book, v.formula2, {})));
  }
  out->error_title = c_str_or_null(v.error_title);
  out->error_message = c_str_or_null(v.error_message);
  out->prompt_title = c_str_or_null(v.prompt_title);
  out->prompt_message = c_str_or_null(v.prompt_message);
}

/// Position of the validation with id text `id` on `sheet_index`; nullopt when the text names none.
std::optional<std::size_t> locate_validation(const fm_workbook_t* wb, std::size_t sheet_index, const char* id) {
  std::uint32_t runtime_id = 0;
  if (!formulon::c_api::parts::parse_runtime_id(id, &runtime_id)) {
    return std::nullopt;
  }
  return wb->workbook().find_validation(sheet_index, runtime_id);
}

fm_status_t validation_not_found(const char* id) {
  return not_found("no data validation has that id", quoted_context("id", id));
}

}  // namespace

extern "C" fm_status_t fm_sheet_get_validation_at(const fm_workbook_t* wb, std::size_t sheet_index,
                                                  std::size_t validation_index, fm_data_validation_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (out == nullptr) {
    return null_argument("out");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  const auto& list = wb->workbook().sheet(sheet_index).validations();
  if (auto rc = check_index(validation_index, list.size(), "validation_index"); rc != 0) {
    return rc;
  }
  fill_validation(wb, sheet_index, validation_index, out);
  return 0;
}

extern "C" fm_status_t fm_sheet_get_validation(const fm_workbook_t* wb, std::size_t sheet_index, const char* id,
                                               std::int32_t* out_present, fm_data_validation_t* out) {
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
  if (auto rc = check_utf8({id}); rc != 0) {
    return rc;
  }
  const std::optional<std::size_t> index = locate_validation(wb, sheet_index, id);
  if (!index.has_value()) {
    reset_record(out);
    *out_present = 0;
    return 0;
  }
  fill_validation(wb, sheet_index, *index, out);
  *out_present = 1;
  return 0;
}

extern "C" fm_status_t fm_sheet_add_validation(fm_workbook_t* wb, std::size_t sheet_index,
                                               const fm_data_validation_t* v, const char** out_validation_id) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (v == nullptr || out_validation_id == nullptr) {
    return null_argument(v == nullptr ? "v" : "out_validation_id");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*v); rc != 0) {
    return rc;
  }
  if (auto rc = validate(*v, "v"); rc != 0) {
    return rc;
  }
  const char* const formula_fields[] = {v->formula1, v->formula2};
  formulon::DataValidation out;
  std::string* const formula_slots[] = {&out.formula1, &out.formula2};
  for (std::size_t i = 0; i < 2; ++i) {
    if (formula_fields[i] != nullptr) {
      if (formula_fields[i][0] == '\0') {
        return invalid_argument(i == 0 ? "v.formula1 must not be empty" : "v.formula2 must not be empty",
                                i == 0 ? "field=v.formula1" : "field=v.formula2");
      }
      if (auto rc = check_stored_formula(wb, formula_fields[i], i == 0 ? "field=v.formula1" : "field=v.formula2",
                                         formula_slots[i]);
          rc != 0) {
        return rc;
      }
    }
  }
  out.ranges = merge_ranges_from_c(v->ranges, v->range_count);
  // `validate` bounded both enumerations to their uint8_t model domains.
  out.type = static_cast<std::uint8_t>(v->type);
  out.op = validation_operator_from_c(v->op);
  out.error_style = static_cast<std::uint8_t>(v->error_style);
  out.allow_blank = tristate_to_bool(v->allow_blank);
  out.show_input_message = tristate_to_bool(v->show_input_message);
  out.show_error_message = tristate_to_bool(v->show_error_message);
  out.show_dropdown = tristate_to_bool(v->show_in_cell_dropdown);
  out.error_title = text_or_empty(v->error_title);
  out.error_message = text_or_empty(v->error_message);
  out.prompt_title = text_or_empty(v->prompt_title);
  out.prompt_message = text_or_empty(v->prompt_message);
  for (std::size_t i = 0; i < 2; ++i) {
    if (formula_fields[i] != nullptr) {
      *formula_slots[i] = ingest_entered_formula(wb, *formula_slots[i]);
    }
  }
  ASSIGN_OR_RETURN_WITH(auto added, wb->workbook().add_validation(sheet_index, std::move(out)), set_last_error);
  *out_validation_id = publish_scratch(wb, formulon::c_api::parts::format_runtime_id(added));
  return 0;
}

namespace {

/// A patch string field: checked text and, for a formula, its stored spelling.
struct PatchedText {
  fm_patch_op_t op;
  const char* text;
  const char* field;
  bool is_formula;
  std::string stored;
};

fm_status_t check_validation_patch(const fm_workbook_t* wb, const fm_data_validation_patch_t& p,
                                   std::array<PatchedText, 6>* texts) {
  if (auto rc = formulon::c_api::parts::check_patch_ops({{p.ranges_op, "ranges", false},
                                                         {p.type_op, "type", false},
                                                         {p.op_op, "op", false},
                                                         {p.error_style_op, "error_style", false},
                                                         {p.allow_blank_op, "allow_blank", false},
                                                         {p.show_input_message_op, "show_input_message", false},
                                                         {p.show_error_message_op, "show_error_message", false},
                                                         {p.show_in_cell_dropdown_op, "show_in_cell_dropdown", false}});
      rc != 0) {
    return rc;
  }
  if (p.ranges_op == FM_PATCH_OP_SET) {
    if (auto rc = formulon::c_api::parts::check_rect_list(p.ranges, p.range_count, ""); rc != 0) {
      return rc;
    }
  }
  struct Domain {
    fm_patch_op_t op;
    std::int32_t value;
    std::int64_t max;
    const char* field;
    std::int64_t min;
  };
  const Domain domains[] = {
      {p.type_op, p.type, 7, "type", 0},
      {p.op_op, p.op, FM_COMPARISON_OPERATOR_GREATER_THAN_OR_EQUAL, "op", 0},
      {p.error_style_op, p.error_style, 2, "error_style", 0},
  };
  for (const Domain& d : domains) {
    if (d.op == FM_PATCH_OP_SET) {
      if (auto rc = formulon::c_api::parts::check_enum_domain(d.value, d.min, d.max, d.field); rc != 0) {
        return rc;
      }
    }
  }
  struct Flag {
    fm_patch_op_t op;
    std::int32_t value;
    const char* field;
  };
  const Flag flags[] = {
      {p.allow_blank_op, p.allow_blank, "allow_blank"},
      {p.show_input_message_op, p.show_input_message, "show_input_message"},
      {p.show_error_message_op, p.show_error_message, "show_error_message"},
      {p.show_in_cell_dropdown_op, p.show_in_cell_dropdown, "show_in_cell_dropdown"},
  };
  for (const Flag& f : flags) {
    if (f.op == FM_PATCH_OP_SET) {
      if (auto rc = check_flag(f.value, f.field); rc != 0) {
        return rc;
      }
    }
  }
  *texts = {{{p.formula1_op, p.formula1, "field=formula1", true, {}},
             {p.formula2_op, p.formula2, "field=formula2", true, {}},
             {p.error_title_op, p.error_title, "field=error_title", false, {}},
             {p.error_message_op, p.error_message, "field=error_message", false, {}},
             {p.prompt_title_op, p.prompt_title, "field=prompt_title", false, {}},
             {p.prompt_message_op, p.prompt_message, "field=prompt_message", false, {}}}};
  for (PatchedText& t : *texts) {
    if (auto rc = formulon::c_api::parts::check_patch_op(t.op, t.field + 6, true); rc != 0) {
      return rc;
    }
    if (t.op != FM_PATCH_OP_SET) {
      continue;
    }
    if (t.text == nullptr) {
      return formulon::c_api::parts::null_field(t.field + 6);
    }
    if (auto rc = check_utf8({t.text}); rc != 0) {
      return rc;
    }
    if (t.is_formula) {
      if (t.text[0] == '\0') {
        const std::string what = std::string(t.field + 6) + " must not be empty";
        return formulon::c_api::parts::invalid_argument(what.c_str(), t.field);
      }
      if (auto rc = check_stored_formula(wb, t.text, t.field, &t.stored); rc != 0) {
        return rc;
      }
    }
  }
  return 0;
}

}  // namespace

extern "C" fm_status_t fm_sheet_update_validation(fm_workbook_t* wb, std::size_t sheet_index, const char* id,
                                                  const fm_data_validation_patch_t* patch) {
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
  if (auto rc = check_utf8({id}); rc != 0) {
    return rc;
  }
  const std::optional<std::size_t> index = locate_validation(wb, sheet_index, id);
  if (!index.has_value()) {
    return validation_not_found(id);
  }
  std::array<PatchedText, 6> texts{};
  if (auto rc = check_validation_patch(wb, *patch, &texts); rc != 0) {
    return rc;
  }
  formulon::DataValidation& v = wb->workbook().sheet(sheet_index).mutable_validations()[*index];
  if (patch->ranges_op == FM_PATCH_OP_SET) {
    v.ranges = merge_ranges_from_c(patch->ranges, patch->range_count);
  }
  if (patch->type_op == FM_PATCH_OP_SET) {
    v.type = static_cast<std::uint8_t>(patch->type);
  }
  if (patch->op_op == FM_PATCH_OP_SET) {
    v.op = validation_operator_from_c(patch->op);
  }
  if (patch->error_style_op == FM_PATCH_OP_SET) {
    v.error_style = static_cast<std::uint8_t>(patch->error_style);
  }
  if (patch->allow_blank_op == FM_PATCH_OP_SET) {
    v.allow_blank = patch->allow_blank == 1;
  }
  if (patch->show_input_message_op == FM_PATCH_OP_SET) {
    v.show_input_message = patch->show_input_message == 1;
  }
  if (patch->show_error_message_op == FM_PATCH_OP_SET) {
    v.show_error_message = patch->show_error_message == 1;
  }
  if (patch->show_in_cell_dropdown_op == FM_PATCH_OP_SET) {
    v.show_dropdown = patch->show_in_cell_dropdown == 1;
  }
  std::string* const slots[] = {&v.formula1,      &v.formula2,     &v.error_title,
                                &v.error_message, &v.prompt_title, &v.prompt_message};
  for (std::size_t i = 0; i < texts.size(); ++i) {
    const PatchedText& t = texts[i];
    if (t.op == FM_PATCH_OP_CLEAR) {
      slots[i]->clear();
    } else if (t.op == FM_PATCH_OP_SET) {
      *slots[i] = t.is_formula ? ingest_entered_formula(wb, t.stored) : std::string(t.text);
    }
    // A formula entered through the API is saved as one added through the object model.
    if (i < 2U && t.op != FM_PATCH_OP_KEEP) {
      v.loaded = false;
      v.read_classes.clear();
    }
  }
  return 0;
}

extern "C" fm_status_t fm_sheet_remove_validation(fm_workbook_t* wb, std::size_t sheet_index, const char* id) {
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
  if (auto rc = check_utf8({id}); rc != 0) {
    return rc;
  }
  const std::optional<std::size_t> index = locate_validation(wb, sheet_index, id);
  if (!index.has_value()) {
    return validation_not_found(id);
  }
  std::uint32_t runtime_id = 0;
  formulon::c_api::parts::parse_runtime_id(id, &runtime_id);
  return finish_status(wb->workbook().remove_validation(sheet_index, runtime_id));
}

extern "C" fm_status_t fm_sheet_clear_validations(fm_workbook_t* wb, std::size_t sheet_index) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  wb->workbook().sheet(sheet_index).mutable_validations().clear();
  return 0;
}
