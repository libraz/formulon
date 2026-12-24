//
// C ABI - updating a workbook table: range, header and totals rows, and per-column settings.

#include <cassert>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <tuple>
#include <utility>
#include <vector>

#include "auto_filter.h"
#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/enum_map.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "c_api/parts/tables_internal.h"
#include "io/auto_filter_xml.h"
#include "io/xml_escape.h"
#include "io/xml_utils.h"
#include "table.h"
#include "utils/error.h"
#include "utils/formula_text.h"
#include "utils/status_macros.h"

using formulon::c_api::parts::begin_counted_edit;
using formulon::c_api::parts::check_entered_cell_formula;
using formulon::c_api::parts::check_enum_domain;
using formulon::c_api::parts::check_flag;
using formulon::c_api::parts::check_patch_op;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_utf8;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::finish_counted_edit;
using formulon::c_api::parts::finish_status;
using formulon::c_api::parts::invalid_argument;
using formulon::c_api::parts::kTotalsRowFunctionTokens;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::null_field;
using formulon::c_api::parts::resolve_sheet_table;
using formulon::c_api::parts::set_binding_error;
using formulon::c_api::parts::set_last_error;
using formulon::c_api::parts::SheetUse;
using formulon::c_api::parts::table_ref_text;
using formulon::c_api::parts::to_merge_range;
using formulon::c_api::parts::token_of;

namespace {

std::string xml_attr_escape(std::string_view value) {
  std::string out;
  out.reserve(value.size());
  formulon::io::AppendXmlAttrEscaped(out, value);
  return out;
}

// Changes only the opening element's ref attribute of an AutoFilter the
// model could not parse, which is retained verbatim.
std::string table_auto_filter_xml(std::string_view raw_xml, std::string_view ref) {
  const std::string escaped_ref = xml_attr_escape(ref);
  if (raw_xml.empty()) {
    return "<autoFilter ref=\"" + escaped_ref + "\"/>";
  }

  const std::size_t name_start = raw_xml.find("<autoFilter");
  if (name_start == std::string_view::npos) {
    return std::string(raw_xml);
  }
  const std::size_t name_end = name_start + std::string_view("<autoFilter").size();
  if (name_end < raw_xml.size() && raw_xml[name_end] != ' ' && raw_xml[name_end] != '\t' && raw_xml[name_end] != '\r' &&
      raw_xml[name_end] != '\n' && raw_xml[name_end] != '/' && raw_xml[name_end] != '>') {
    return std::string(raw_xml);
  }

  bool in_quote = false;
  char quote = '\0';
  std::size_t opening_end = std::string_view::npos;
  for (std::size_t i = name_end; i < raw_xml.size(); ++i) {
    const char ch = raw_xml[i];
    if (in_quote) {
      if (ch == quote) {
        in_quote = false;
      }
    } else if (ch == '\'' || ch == '"') {
      in_quote = true;
      quote = ch;
    } else if (ch == '>') {
      opening_end = i;
      break;
    }
  }
  if (opening_end == std::string_view::npos || in_quote) {
    return std::string(raw_xml);
  }

  // Locate a ref attribute in the opening element. This intentionally edits
  // only the attribute value, retaining its original quoting and whitespace.
  char attribute_quote = '\0';
  for (std::size_t i = name_end; i + 3U <= opening_end; ++i) {
    const char ch = raw_xml[i];
    if (attribute_quote != '\0') {
      if (ch == attribute_quote) {
        attribute_quote = '\0';
      }
      continue;
    }
    if (ch == '\'' || ch == '"') {
      attribute_quote = ch;
      continue;
    }
    if (raw_xml.substr(i, 3U) != "ref") {
      continue;
    }
    const char before = i == name_end ? ' ' : raw_xml[i - 1U];
    const char after = i + 3U < opening_end ? raw_xml[i + 3U] : ' ';
    const bool before_is_space = formulon::io::is_xml_space(before);
    const bool after_is_space = formulon::io::is_xml_space(after) || after == '=';
    if (!before_is_space || !after_is_space) {
      continue;
    }
    std::size_t equal = i + 3U;
    while (equal < opening_end &&
           (raw_xml[equal] == ' ' || raw_xml[equal] == '\t' || raw_xml[equal] == '\r' || raw_xml[equal] == '\n')) {
      ++equal;
    }
    if (equal >= opening_end || raw_xml[equal] != '=') {
      continue;
    }
    ++equal;
    while (equal < opening_end &&
           (raw_xml[equal] == ' ' || raw_xml[equal] == '\t' || raw_xml[equal] == '\r' || raw_xml[equal] == '\n')) {
      ++equal;
    }
    if (equal >= opening_end) {
      continue;
    }
    const char value_quote = raw_xml[equal];
    const bool quoted = value_quote == '\'' || value_quote == '"';
    const std::size_t value_start = quoted ? equal + 1U : equal;
    std::size_t value_end = value_start;
    if (quoted) {
      value_end = raw_xml.find(value_quote, value_start);
      if (value_end == std::string_view::npos || value_end > opening_end) {
        continue;
      }
    } else {
      while (value_end < opening_end && raw_xml[value_end] != ' ' && raw_xml[value_end] != '\t' &&
             raw_xml[value_end] != '\r' && raw_xml[value_end] != '\n' && raw_xml[value_end] != '/') {
        ++value_end;
      }
    }
    std::string out(raw_xml);
    out.replace(value_start, value_end - value_start, escaped_ref);
    return out;
  }

  // No ref attribute: insert it immediately before the closing `>` (or the
  // self-closing slash) without touching any existing attributes.
  std::size_t insert_at = opening_end;
  while (insert_at > name_end && (raw_xml[insert_at - 1U] == ' ' || raw_xml[insert_at - 1U] == '\t' ||
                                  raw_xml[insert_at - 1U] == '\r' || raw_xml[insert_at - 1U] == '\n')) {
    --insert_at;
  }
  if (insert_at > name_end && raw_xml[insert_at - 1U] == '/') {
    --insert_at;
  }
  std::string out(raw_xml);
  out.insert(insert_at, " ref=\"" + escaped_ref + "\"");
  return out;
}

/// One column patch after its checks: what `fm_sheet_update_table` merges into the column's settings once the table's
/// shape is settled and any totals defaults are written.
struct ColumnPlan {
  std::size_t column = 0;
  /// Each totals field's op and the value a `FM_PATCH_OP_SET` gives it (an empty function is `none`); a set formula is
  /// bound where it is stored.
  fm_patch_op_t function_op = FM_PATCH_OP_KEEP;
  std::string totals_function;
  fm_patch_op_t label_op = FM_PATCH_OP_KEEP;
  std::string totals_label;
  fm_patch_op_t formula_op = FM_PATCH_OP_KEEP;
  std::string totals_formula;
  fm_patch_op_t calculated_formula_op = FM_PATCH_OP_KEEP;
  std::string calculated_formula;
  /// The mark `calculated_formula` gives the column, as the engine stores it.
  std::string calculated_mark;
};

/// The table's range and header / totals rows once the rest of the patch is applied.
struct NextShape {
  formulon::MergeRange rect;
  bool header_row = false;
  bool totals_row = false;
  /// Whether showing the totals row replaces every column's totals settings with the defaults first.
  bool totals_defaults = false;
  /// The table's column count after the patch, and the current index of its first column (a narrowing range drops
  /// the columns before it).
  std::size_t column_count = 0;
  std::size_t first_kept = 0;
};

/// Checks `patch->columns` against the table at global index `index` and its shape after the patch, with each entry
/// taken as merged into its column's settings (the defaults' when `next.totals_defaults`), and fills `plans`; nothing
/// changes. A formula is parsed at the next totals cell (or the next last data row without a totals row); it is bound
/// where it is stored, once the table has its final shape.
fm_status_t plan_column_patches(const fm_workbook_t* wb, std::size_t index, const fm_table_patch_t* patch,
                                const NextShape& next, std::vector<ColumnPlan>* plans) {
  if (patch->columns_op != FM_PATCH_OP_SET || patch->columns_count == 0U) {
    return 0;
  }
  if (patch->columns == nullptr) {
    return null_field("columns");
  }
  const formulon::Workbook& book = wb->workbook();
  const formulon::TableMetadata& table = book.tables()[index];
  if (patch->columns_count > next.column_count) {
    return set_binding_error(
        formulon::FormulonErrorCode::kIndexOutOfRange,
        ("columns has " + std::to_string(patch->columns_count) + " entries; the table has " +
         std::to_string(next.column_count) + " columns")
            .c_str(),
        "columns=" + std::to_string(patch->columns_count) + " count=" + std::to_string(next.column_count));
  }
  // A column the range adds starts from a new column's settings.
  const formulon::TableColumn added;
  const std::uint32_t first_data_row = next.rect.first_row + (next.header_row ? 1U : 0U);
  const std::uint32_t data_end = next.rect.last_row + 1U - (next.totals_row ? 1U : 0U);
  // A table with no data row passes the empty span 1..0.
  const std::uint32_t span_first = data_end > first_data_row ? first_data_row : 1U;
  const std::uint32_t span_last = data_end > first_data_row ? data_end - 1U : 0U;
  plans->reserve(patch->columns_count);
  for (std::size_t i = 0; i < patch->columns_count; ++i) {
    const fm_table_column_patch_t& entry = patch->columns[i];
    const std::size_t source = i + next.first_kept;
    const bool is_added = source >= table.columns.size();
    const formulon::TableColumn& current = is_added ? added : table.columns[source];
    const std::string at = "columns[" + std::to_string(i) + "].";
    for (const auto& [op, field] :
         {std::pair<fm_patch_op_t, const char*>{entry.totals_row_function_op, "totals_row_function"},
          {entry.totals_row_label_op, "totals_row_label"},
          {entry.totals_row_formula_op, "totals_row_formula"},
          {entry.calculated_formula_op, "calculated_formula"}}) {
      if (auto rc = check_patch_op(op, (at + field).c_str(), true); rc != 0) {
        return rc;
      }
    }
    ColumnPlan plan;
    plan.column = i;
    plan.function_op = entry.totals_row_function_op;
    plan.label_op = entry.totals_row_label_op;
    plan.formula_op = entry.totals_row_formula_op;
    if (entry.totals_row_function_op == FM_PATCH_OP_SET) {
      if (auto rc = check_enum_domain(entry.totals_row_function, FM_TABLE_TOTALS_ROW_FUNCTION_NONE,
                                      FM_TABLE_TOTALS_ROW_FUNCTION_CUSTOM, (at + "totals_row_function").c_str());
          rc != 0) {
        return rc;
      }
      const std::string_view token = token_of(kTotalsRowFunctionTokens, entry.totals_row_function);
      plan.totals_function = token == "none" ? std::string() : std::string(token);
    }
    // A text to set is not `NULL` and not empty; clearing is the op, not an empty string.
    const auto text_to_set = [&](fm_patch_op_t op, const char* text, const char* field,
                                 std::string* out) -> fm_status_t {
      if (op == FM_PATCH_OP_CLEAR) {
        out->clear();
        return 0;
      }
      if (op != FM_PATCH_OP_SET) {
        return 0;
      }
      if (text == nullptr) {
        return null_field(at + field);
      }
      if (auto rc = check_utf8({text}); rc != 0) {
        return rc;
      }
      if (text[0] == '\0') {
        return invalid_argument((at + field + " must not be empty").c_str(), std::string(field) + "=");
      }
      *out = text;
      return 0;
    };
    if (auto rc =
            text_to_set(entry.totals_row_label_op, entry.totals_row_label, "totals_row_label", &plan.totals_label);
        rc != 0) {
      return rc;
    }
    if (auto rc = text_to_set(entry.totals_row_formula_op, entry.totals_row_formula, "totals_row_formula",
                              &plan.totals_formula);
        rc != 0) {
      return rc;
    }
    // The defaults set no custom function and no formula, so under them the settings read as empty.
    bool custom = !next.totals_defaults && current.totals_function == "custom";
    bool has_formula = !next.totals_defaults && !current.totals_row_formula.empty();
    if (plan.function_op != FM_PATCH_OP_KEEP) {
      custom = plan.function_op == FM_PATCH_OP_SET && plan.totals_function == "custom";
    }
    if (plan.formula_op != FM_PATCH_OP_KEEP) {
      has_formula = plan.formula_op == FM_PATCH_OP_SET;
    }
    if (custom) {
      if (!has_formula) {
        return invalid_argument((at + "totals_row_formula is required for a custom function").c_str(),
                                "totals_row_formula=");
      }
      if (plan.formula_op == FM_PATCH_OP_SET) {
        std::string checked;
        if (auto rc = check_entered_cell_formula(wb, table.sheet_index, next.rect.last_row,
                                                 next.rect.first_col + static_cast<std::uint32_t>(i),
                                                 plan.totals_formula, "field=" + at + "totals_row_formula", &checked);
            rc != 0) {
          return rc;
        }
      }
    }
    plan.calculated_formula_op = entry.calculated_formula_op;
    std::string calculated;
    if (auto rc = text_to_set(entry.calculated_formula_op, entry.calculated_formula, "calculated_formula", &calculated);
        rc != 0) {
      return rc;
    }
    if (entry.calculated_formula_op == FM_PATCH_OP_SET) {
      if (is_added) {
        return invalid_argument((at + "calculated_formula cannot be set on a column the range adds").c_str(),
                                "column=" + std::to_string(i));
      }
      ASSIGN_OR_RETURN_WITH(
          auto mark,
          book.check_table_calculated_formula(table.sheet_index, index, source, calculated, span_first, span_last),
          set_last_error);
      plan.calculated_formula = std::move(calculated);
      plan.calculated_mark = std::move(mark);
    }
    plans->push_back(std::move(plan));
  }
  return 0;
}

/// Applies the column patches `plan_column_patches` accepted, once the table has its final shape, each merged into its
/// column's settings as they stand then. A setting that equals the column's current one changes nothing.
fm_status_t apply_column_plans(fm_workbook_t* wb, std::size_t index, const std::vector<ColumnPlan>& plans) {
  formulon::Workbook& book = wb->workbook();
  const auto merged = [](fm_patch_op_t op, const std::string& value, const std::string& current) {
    return op == FM_PATCH_OP_SET ? value : op == FM_PATCH_OP_CLEAR ? std::string() : current;
  };
  for (const ColumnPlan& plan : plans) {
    formulon::TableMetadata& table = book.mutable_tables()[index];
    formulon::TableColumn& col = table.columns[plan.column];
    const std::string totals_function = merged(plan.function_op, plan.totals_function, col.totals_function);
    const std::string totals_label = merged(plan.label_op, plan.totals_label, col.totals_label);
    // A function other than `custom` keeps no formula.
    std::string stored_formula =
        totals_function == "custom" ? merged(plan.formula_op, plan.totals_formula, col.totals_row_formula) : "";
    if (totals_function == "custom" && plan.formula_op == FM_PATCH_OP_SET) {
      // Entered at the column's cell on the table's last row, so `[Qty]` and `[@Qty]` bind to this table.
      const std::optional<formulon::MergeRange> rect = formulon::parse_a1_rectangle(table.ref);
      if (!rect) {
        return invalid_argument("ref is not a range", "ref=" + table.ref);
      }
      std::string bound;
      if (auto rc = check_entered_cell_formula(wb, table.sheet_index, rect->last_row,
                                               rect->first_col + static_cast<std::uint32_t>(plan.column),
                                               plan.totals_formula, "field=totals_row_formula", &bound);
          rc != 0) {
        return rc;
      }
      stored_formula = book.bind_self_book_names(
          formulon::Workbook::normalize_formula_text(std::move(bound), formulon::Workbook::FormulaSource::kEntered));
      book.bind_external_books(std::string_view(stored_formula));
      stored_formula = std::string(formulon::strip_formula_prefix(stored_formula));
    }
    if (col.totals_function != totals_function || col.totals_label != totals_label ||
        col.totals_row_formula != stored_formula) {
      col.totals_function = totals_function;
      col.totals_label = totals_label;
      col.totals_row_formula = std::move(stored_formula);
      if (table.totals_row) {
        if (auto rc = finish_status(book.write_table_totals_cell(index, plan.column)); rc != 0) {
          return rc;
        }
      }
    }
    if (plan.calculated_formula_op == FM_PATCH_OP_SET) {
      if (plan.calculated_mark != col.calculated_column_formula) {
        if (auto rc = finish_status(
                book.set_table_calculated_column(table.sheet_index, index, plan.column, plan.calculated_formula));
            rc != 0) {
          return rc;
        }
      }
    } else if (plan.calculated_formula_op == FM_PATCH_OP_CLEAR && !col.calculated_column_formula.empty()) {
      if (auto rc = finish_status(book.clear_table_calculated_column(table.sheet_index, index, plan.column)); rc != 0) {
        return rc;
      }
    }
  }
  return 0;
}

struct TableUpdatePlan {
  bool header_toggle = false;
  bool totals_toggle = false;
  formulon::TableShape shape;
  std::optional<formulon::MergeRange> range;
  std::vector<ColumnPlan> columns;
};

fm_status_t prepare_table_update(fm_workbook_t* wb, std::size_t index, const fm_table_patch_t* patch,
                                 TableUpdatePlan* plan) {
  const formulon::Workbook& book = wb->workbook();
  const formulon::TableMetadata& table = book.tables()[index];
  const std::optional<formulon::MergeRange> current_rect = formulon::parse_a1_rectangle(table.ref);
  if (!current_rect) {
    return invalid_argument("ref is not a range", "ref=" + table.ref);
  }
  std::optional<formulon::MergeRange> range;
  std::string range_ref;
  if (patch->range_op == FM_PATCH_OP_SET) {
    if (auto rc = table_ref_text(patch->range, &range_ref); rc != 0) {
      return rc;
    }
    range = to_merge_range(patch->range);
  }
  const bool header_shown = patch->header_row == 1;
  const bool totals_shown = patch->totals_row == 1;
  const bool header_toggle = patch->header_row_op == FM_PATCH_OP_SET && header_shown != table.header_row;
  const bool totals_toggle = patch->totals_row_op == FM_PATCH_OP_SET && totals_shown != table.totals_row;

  // Every refusal is checked before the first change, in application order: the header toggle, the totals toggle,
  // the range, the column patches. Each check takes the shape and the cell shifts the steps before it leave.
  formulon::TableShape shape{*current_rect, table.header_row, table.totals_row};
  std::vector<formulon::PendingShift> pending;
  if (header_toggle) {
    ASSIGN_OR_RETURN_WITH(auto shift, book.check_table_header_row(index, header_shown, shape, pending), set_last_error);
    if (!header_shown) {
      shape.rect.first_row += 1U;
    } else if (shift.has_value()) {
      shape.rect.last_row += 1U;
      pending.push_back(*shift);
    } else {
      shape.rect.first_row -= 1U;
    }
    shape.header_row = header_shown;
  }
  if (totals_toggle) {
    ASSIGN_OR_RETURN_WITH(auto shift, book.check_table_totals_row(index, totals_shown, shape, pending), set_last_error);
    shape.rect.last_row = totals_shown ? shape.rect.last_row + 1U : shape.rect.last_row - 1U;
    if (shift.has_value()) {
      pending.push_back(*shift);
    }
    shape.totals_row = totals_shown;
  }
  // The range is the table's range after the toggles, whose first row they may have moved.
  if (range.has_value()) {
    if (range->first_row != shape.rect.first_row) {
      return invalid_argument("patch.range must start on the table's first row after the header toggle",
                              "range=" + range_ref + " first_row=" + std::to_string(shape.rect.first_row));
    }
    if (auto checked = book.check_table_resize(index, *range, shape, pending); !checked) {
      return finish_status(checked);
    }
  }
  NextShape next_shape;
  next_shape.rect = range.value_or(shape.rect);
  next_shape.header_row = shape.header_row;
  next_shape.totals_row = shape.totals_row;
  next_shape.totals_defaults = totals_toggle && totals_shown && !table.totals_row_shown.value_or(true);
  next_shape.column_count = table.columns.size();
  if (range.has_value()) {
    next_shape.column_count = static_cast<std::size_t>(range->last_col - range->first_col) + 1U;
    // `check_table_resize` refused a range that adds columns on the left.
    next_shape.first_kept = range->first_col - shape.rect.first_col;
  }
  *plan = {header_toggle, totals_toggle, shape, range, {}};
  return plan_column_patches(wb, index, patch, next_shape, &plan->columns);
}

fm_status_t apply_update_table(fm_workbook_t* wb, std::size_t index, const fm_table_patch_t* patch,
                               TableUpdatePlan plan, bool recheck, formulon::EditPasses* passes) {
  if (recheck) {
    // Pending spills can change the occupancy checked by the plan.
    if (auto rc = prepare_table_update(wb, index, patch, &plan); rc != 0) {
      return rc;
    }
  }
  auto& book = wb->workbook();
  const auto& [header_toggle, totals_toggle, shape, range, column_plans] = plan;
  if (header_toggle) {
    const formulon::Expected<void, formulon::Error> toggled = book.set_table_header_row(index, patch->header_row == 1);
    assert(toggled.has_value());
    if (auto rc = finish_status(toggled); rc != 0) {
      return rc;
    }
  }
  if (totals_toggle) {
    const formulon::Expected<void, formulon::Error> toggled = book.set_table_totals_row(index, patch->totals_row == 1);
    assert(toggled.has_value());
    if (auto rc = finish_status(toggled); rc != 0) {
      return rc;
    }
  }
  if (range.has_value() && !(*range == shape.rect)) {
    *passes = {2U, false};
    // The first row the new range adds below the data rows the toggles left.
    const std::uint32_t first_new_row = shape.rect.last_row + (shape.totals_row ? 0U : 1U);
    const formulon::Expected<void, formulon::Error> resized = book.resize_table(index, *range);
    assert(resized.has_value());
    if (auto rc = finish_status(resized); rc != 0) {
      return rc;
    }
    // An AutoFilter the model could not parse keeps its text; only its ref follows the header and data rows.
    formulon::TableMetadata& shaped = book.mutable_tables()[index];
    if (const formulon::AutoFilter* filter = shaped.auto_filter_xml.get(); filter != nullptr && filter->is_opaque()) {
      formulon::MergeRange filter_rect = *range;
      if (shaped.totals_row && filter_rect.last_row > filter_rect.first_row) {
        filter_rect.last_row -= 1U;
      }
      std::string filter_ref;
      formulon::append_a1_rectangle(filter_ref, filter_rect);
      shaped.auto_filter_xml.set(
          formulon::io::auto_filter_from_xml(table_auto_filter_xml(formulon::io::auto_filter_xml(filter), filter_ref)));
    }
    const formulon::Expected<void, formulon::Error> inferred =
        book.infer_table_calculated_columns(shaped.sheet_index, index, first_new_row);
    assert(inferred.has_value());
    if (auto rc = finish_status(inferred); rc != 0) {
      return rc;
    }
  }
  const fm_status_t applied = apply_column_plans(wb, index, column_plans);
  assert(applied == 0);
  return applied;
}

}  // namespace

extern "C" fm_status_t fm_sheet_update_table(fm_workbook_t* wb, size_t sheet_index, size_t table_index,
                                             const fm_table_patch_t* patch) {
  clear_last_error();
  if (wb == nullptr || patch == nullptr) {
    return null_argument();
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*patch); rc != 0) {
    return rc;
  }
  std::size_t index = 0;
  if (auto rc = resolve_sheet_table(wb, sheet_index, table_index, &index); rc != 0) {
    return rc;
  }
  // The whole patch is checked before anything changes; no field is clearable.
  for (const auto& [op, field] : {std::pair<fm_patch_op_t, const char*>{patch->range_op, "range"},
                                  {patch->header_row_op, "header_row"},
                                  {patch->totals_row_op, "totals_row"},
                                  {patch->columns_op, "columns"}}) {
    if (auto rc = check_patch_op(op, field, false); rc != 0) {
      return rc;
    }
  }
  for (const auto& [op, value, field] :
       {std::tuple<fm_patch_op_t, int32_t, const char*>{patch->header_row_op, patch->header_row, "header_row"},
        {patch->totals_row_op, patch->totals_row, "totals_row"}}) {
    if (op == FM_PATCH_OP_SET) {
      if (auto rc = check_flag(value, field); rc != 0) {
        return rc;
      }
    }
  }
  TableUpdatePlan plan;
  if (auto rc = prepare_table_update(wb, index, patch, &plan); rc != 0) {
    return rc;
  }
  const bool keep = patch->range_op == FM_PATCH_OP_KEEP && patch->header_row_op == FM_PATCH_OP_KEEP &&
                    patch->totals_row_op == FM_PATCH_OP_KEEP && patch->columns_op == FM_PATCH_OP_KEEP;
  const auto& book = wb->workbook();
  const bool recheck = !keep && book.calc_mode() != formulon::CalcMode::kManual;
  const auto settle = keep ? formulon::EditSettle::kNever : formulon::EditSettle::kWhenCounting;
  if (const fm_status_t gate = begin_counted_edit(wb, settle); gate != 0) {
    return gate;
  }
  formulon::EditPasses passes = keep ? formulon::EditPasses{0U, false} : formulon::EditPasses{1U, true};
  const fm_status_t applied = keep ? 0 : apply_update_table(wb, index, patch, std::move(plan), recheck, &passes);
  return finish_counted_edit(wb, applied, passes);
}
