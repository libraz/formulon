//
// C ABI - PivotCache calculated fields and calculated items: add, set,
// move and remove, each checked against the cache before it applies and
// entered through the pivot formula grammar.

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <type_traits>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/pivot_internal.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "eval/builtin_names.h"
#include "eval/eval_profile_scope.h"
#include "eval/formula_entry.h"
#include "eval/pivot_formula.h"
#include "parser/parse_status.h"
#include "pivot/calculated.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_formula_host.h"
#include "utils/arena.h"
#include "utils/formula_text.h"
#include "utils/utf8_length.h"
#include "value.h"
#include "workbook.h"

using formulon::c_api::parts::begin_counted_edit;
using formulon::c_api::parts::cache_tables;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_utf8;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::finish_counted_edit;
using formulon::c_api::parts::formula_parse_failed;
using formulon::c_api::parts::fresh_read_scratch;
using formulon::c_api::parts::invalid_argument;
using formulon::c_api::parts::invalid_argument_at;
using formulon::c_api::parts::invalidate_pivot_results_for_cache;
using formulon::c_api::parts::kMaxPivotNameUnits;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::resolve_cache;
using formulon::c_api::parts::resolve_cache_mut;
using formulon::c_api::parts::set_last_error;
using formulon::c_api::parts::store_cstr;
using formulon::c_api::parts::store_cstr_or_null;
using formulon::c_api::parts::with_formula_prefix;

// ---------------------------------------------------------------------------
// Calculated fields and calculated items
// ---------------------------------------------------------------------------

namespace {

// Longest calculated formula, in UTF-16 code units.
// @limit: excel
constexpr std::uint32_t kMaxFormulaUnits = 8192U;

// Validates a required name or formula argument: NULL, malformed UTF-8, empty
// and over-long text are refused.
fm_status_t check_calculated_text(const char* text, const char* path, std::uint32_t max_units) {
  if (text == nullptr) {
    return null_argument(path);
  }
  if (auto rc = check_utf8({text}); rc != 0) {
    return rc;
  }
  if (text[0] == '\0') {
    return invalid_argument_at(std::string(path), " must not be empty");
  }
  if (formulon::utf16_units_in(text) > max_units) {
    return invalid_argument(
        (std::string(path) + " must be at most " + std::to_string(max_units) + " UTF-16 units").c_str());
  }
  return 0;
}

// The evaluator, noting whether its first compile was refused as a syntax
// error. Every edit taking a formula compiles the entered one first.
class EntryHost final : public formulon::pivot::PivotFormulaHost {
 public:
  formulon::Expected<std::uint32_t, formulon::Error> compile(std::string_view formula,
                                                             const formulon::pivot::FormulaScope& scope,
                                                             std::vector<formulon::pivot::FormulaRef>* refs,
                                                             std::string* canonical) override {
    formulon::Expected<std::uint32_t, formulon::Error> id = evaluator_.compile(formula, scope, refs, canonical);
    if (compiles_++ == 0U && !id) {
      const auto code = static_cast<std::int32_t>(id.error().code);
      entry_refused_ = code >= static_cast<std::int32_t>(formulon::FormulonErrorCode::kParserUnexpectedToken) &&
                       code <= static_cast<std::int32_t>(formulon::FormulonErrorCode::kParserTooManyErrors);
    }
    return id;
  }

  formulon::Value evaluate(std::uint32_t formula_id, const formulon::Value* ref_values,
                           std::size_t ref_count) override {
    return evaluator_.evaluate(formula_id, ref_values, ref_count);
  }

  bool entry_refused() const noexcept { return entry_refused_; }

 private:
  formulon::eval::PivotFormulaEvaluator evaluator_;
  std::size_t compiles_ = 0U;
  bool entry_refused_ = false;
};

// Reports `formula` through `formula_parse_failed` (context `field=formula`,
// range into the caller's text) when it does not parse as a plain formula;
// returns 0 when it does.
fm_status_t entered_formula_syntax(std::string_view formula) {
  const auto prefix = static_cast<std::uint32_t>(formulon::formula_prefix_len(formula));
  formulon::Arena arena;
  formulon::parser::ParseFailure failure;
  if (formulon::eval::parse_formula_entry_with_diagnostics(formula.substr(prefix), arena, &failure) != nullptr) {
    return 0;
  }
  failure.range.start += prefix;
  failure.range.end += prefix;
  if (failure.range.line == 1U) {
    failure.range.column += prefix;
  }
  return formula_parse_failed(formula, failure, "field=formula");
}

using CalculatedTables = std::vector<formulon::pivot::PivotTable*>;

using EditResult = formulon::Expected<void, formulon::Error>;

/// A calculated edit's check, `check(ctx, book, host)`.
using CalculatedCheck = EditResult (*)(void* ctx, const formulon::Workbook& book,
                                       formulon::pivot::PivotFormulaHost& host);

/// A calculated edit, `edit(ctx, cache, tables, host)`.
using CalculatedEdit = EditResult (*)(void* ctx, formulon::pivot::PivotCache& cache, const CalculatedTables& tables,
                                      formulon::pivot::PivotFormulaHost& host);

// Reports a refused calculated edit; a malformed `entered` formula reports as the parser's failure.
fm_status_t calculated_edit_failed(const EntryHost& host, const char* entered, const formulon::Error& error) {
  if (entered != nullptr && host.entry_refused()) {
    if (fm_status_t rc = entered_formula_syntax(entered); rc != 0) {
      return rc;
    }
  }
  return set_last_error(error);
}

// Runs one calculated-field / -item model edit on cache `cache_id` and every
// table drawing from it, formulas compiled and names collated under the
// workbook's profile. The edit changes the cache, so the tables are left
// pending rather than projected. When the edit refuses `entered` (non-NULL
// for the edits taking a formula) and the text is malformed as a plain
// formula too, or holds whitespace entry refuses, the failure is the
// parser's. Pivot names the plain parser cannot read are left to the host,
// which accepts them.
fm_status_t check_calculated_edit(const fm_workbook_t* wb, std::uint32_t cache_id, const char* entered,
                                  CalculatedCheck check, void* ctx) {
  if (wb == nullptr) {
    return null_argument("wb");
  }
  const formulon::pivot::PivotCache* cache = nullptr;
  if (fm_status_t rc = resolve_cache(wb, cache_id, &cache); rc != 0) {
    return rc;
  }
  if (entered != nullptr) {
    if (const auto failure = formulon::eval::refused_entry_whitespace(wb->workbook(), entered); failure.has_value()) {
      return formula_parse_failed(entered, *failure, "field=formula");
    }
  }
  const formulon::eval::ScopedEvalProfile profile_scope(wb->workbook().excel_profile(),
                                                        wb->workbook().text_index_unit());
  EntryHost host;
  const EditResult done = check(ctx, wb->workbook(), host);
  if (!done) {
    return calculated_edit_failed(host, entered, done.error());
  }
  return 0;
}

fm_status_t apply_calculated_edit(fm_workbook_t* wb, std::uint32_t cache_id, const char* entered, CalculatedEdit edit,
                                  void* ctx) {
  formulon::pivot::PivotCache* cache = nullptr;
  if (fm_status_t rc = resolve_cache_mut(wb, cache_id, &cache); rc != 0) {
    return rc;
  }
  const formulon::eval::ScopedEvalProfile profile_scope(wb->workbook().excel_profile(),
                                                        wb->workbook().text_index_unit());
  EntryHost host;
  const EditResult done = edit(ctx, *cache, cache_tables(wb->workbook(), cache_id), host);
  if (!done) {
    return calculated_edit_failed(host, entered, done.error());
  }
  invalidate_pivot_results_for_cache(wb->workbook(), cache_id);
  return 0;
}

template <typename Check>
EditResult CallCalculatedCheck(void* ctx, const formulon::Workbook& book, formulon::pivot::PivotFormulaHost& host) {
  return (*static_cast<Check*>(ctx))(book, host);
}

template <typename Edit>
EditResult CallCalculatedEdit(void* ctx, formulon::pivot::PivotCache& cache, const CalculatedTables& tables,
                              formulon::pivot::PivotFormulaHost& host) {
  return (*static_cast<Edit*>(ctx))(cache, tables, host);
}

template <typename Check>
fm_status_t check_calculated_edit(const fm_workbook_t* wb, std::uint32_t cache_id, const char* entered, Check&& check) {
  return check_calculated_edit(wb, cache_id, entered, &CallCalculatedCheck<std::remove_reference_t<Check>>, &check);
}

template <typename Edit>
fm_status_t apply_calculated_edit(fm_workbook_t* wb, std::uint32_t cache_id, const char* entered, Edit&& edit) {
  return apply_calculated_edit(wb, cache_id, entered, &CallCalculatedEdit<std::remove_reference_t<Edit>>, &edit);
}

// `edit_calculated` of an add entering `formula`: `add(cache, tables, host)`
// returns the new index, which lands in `*out_index` on success.
template <typename Add>
fm_status_t add_calculated(fm_workbook_t* wb, std::uint32_t cache_id, const char* formula, std::size_t* out_index,
                           Add&& add) {
  std::size_t added = 0;
  const fm_status_t status =
      apply_calculated_edit(wb, cache_id, formula,
                            [&](formulon::pivot::PivotCache& cache, const CalculatedTables& tables,
                                formulon::pivot::PivotFormulaHost& host) -> formulon::Expected<void, formulon::Error> {
                              formulon::Expected<std::size_t, formulon::Error> index = add(cache, tables, host);
                              if (!index) {
                                return index.error();
                              }
                              added = index.value();
                              return formulon::Expected<void, formulon::Error>::Ok();
                            });
  if (status == 0) {
    *out_index = added;
  }
  return status;
}

}  // namespace

extern "C" fm_status_t fm_workbook_add_pivot_cache_calculated_field(fm_workbook_t* wb, std::uint32_t cache_id,
                                                                    const char* name, const char* formula,
                                                                    std::size_t* out_field_index) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_field_index}); rc != 0) {
    return rc;
  }
  if (auto rc = check_calculated_text(name, "name", kMaxPivotNameUnits); rc != 0) {
    return rc;
  }
  if (auto rc = check_calculated_text(formula, "formula", kMaxFormulaUnits); rc != 0) {
    return rc;
  }
  if (fm_status_t rc =
          check_calculated_edit(wb, cache_id, formula,
                                [&](const formulon::Workbook& book, formulon::pivot::PivotFormulaHost& host) {
                                  return book.check_add_calculated_field(cache_id, name, formula, host);
                                });
      rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = add_calculated(
      wb, cache_id, formula, out_field_index,
      [&](formulon::pivot::PivotCache& cache, const CalculatedTables& tables, formulon::pivot::PivotFormulaHost& host) {
        return formulon::pivot::add_calculated_field(cache, tables, name, formula, host);
      });
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_workbook_set_pivot_cache_calculated_field_formula(fm_workbook_t* wb, std::uint32_t cache_id,
                                                                            std::size_t field_index,
                                                                            const char* formula) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  if (auto rc = check_calculated_text(formula, "formula", kMaxFormulaUnits); rc != 0) {
    return rc;
  }
  if (fm_status_t rc =
          check_calculated_edit(wb, cache_id, formula,
                                [&](const formulon::Workbook& book, formulon::pivot::PivotFormulaHost& host) {
                                  return book.check_set_calculated_field_formula(cache_id, field_index, formula, host);
                                });
      rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_calculated_edit(
      wb, cache_id, formula,
      [&](formulon::pivot::PivotCache& cache, const CalculatedTables&, formulon::pivot::PivotFormulaHost& host) {
        return formulon::pivot::set_calculated_field_formula(cache, field_index, formula, host);
      });
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_workbook_remove_pivot_cache_calculated_field(fm_workbook_t* wb, std::uint32_t cache_id,
                                                                       std::size_t field_index) {
  clear_last_error();
  if (fm_status_t rc =
          check_calculated_edit(wb, cache_id, nullptr,
                                [&](const formulon::Workbook& book, formulon::pivot::PivotFormulaHost& host) {
                                  return book.check_remove_calculated_field(cache_id, field_index, host);
                                });
      rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_calculated_edit(
      wb, cache_id, nullptr,
      [&](formulon::pivot::PivotCache& cache, const CalculatedTables& tables, formulon::pivot::PivotFormulaHost& host) {
        return formulon::pivot::remove_calculated_field(cache, tables, field_index, host);
      });
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_workbook_add_pivot_cache_calculated_item(fm_workbook_t* wb, std::uint32_t cache_id,
                                                                   std::size_t field_index, const char* name,
                                                                   const char* formula, std::size_t* out_index) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_index}); rc != 0) {
    return rc;
  }
  if (auto rc = check_calculated_text(name, "name", kMaxPivotNameUnits); rc != 0) {
    return rc;
  }
  if (auto rc = check_calculated_text(formula, "formula", kMaxFormulaUnits); rc != 0) {
    return rc;
  }
  if (fm_status_t rc =
          check_calculated_edit(wb, cache_id, formula,
                                [&](const formulon::Workbook& book, formulon::pivot::PivotFormulaHost& host) {
                                  return book.check_add_calculated_item(cache_id, field_index, name, formula, host);
                                });
      rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = add_calculated(
      wb, cache_id, formula, out_index,
      [&](formulon::pivot::PivotCache& cache, const CalculatedTables& tables, formulon::pivot::PivotFormulaHost& host) {
        return formulon::pivot::add_calculated_item(cache, tables, field_index, name, formula, host);
      });
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_workbook_get_pivot_cache_calculated_item_count(const fm_workbook_t* wb,
                                                                         std::uint32_t cache_id,
                                                                         std::size_t* out_count) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_count}); rc != 0) {
    return rc;
  }
  const formulon::pivot::PivotCache* cache = nullptr;
  if (fm_status_t rc = resolve_cache(wb, cache_id, &cache); rc != 0) {
    return rc;
  }
  *out_count = cache->calculated_items().size();
  return 0;
}

extern "C" fm_status_t fm_workbook_get_pivot_cache_calculated_item_at(const fm_workbook_t* wb, std::uint32_t cache_id,
                                                                      std::size_t idx,
                                                                      fm_pivot_calculated_item_info_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  const formulon::pivot::PivotCache* cache = nullptr;
  if (fm_status_t rc = resolve_cache(wb, cache_id, &cache); rc != 0) {
    return rc;
  }
  if (fm_status_t rc = check_index(idx, cache->calculated_items().size(), "item_index"); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  const formulon::pivot::PivotCalculatedItem& entry = cache->calculated_items()[idx];
  // The item is the one the entry's area selects on its own field; any
  // reference to another field scopes the formula to an intersection.
  std::string_view name;
  bool scoped = false;
  for (const formulon::pivot::PivotAreaReference& reference : entry.area.references) {
    if (!reference.field.has_value()) {
      continue;
    }
    if (*reference.field != entry.cache_field_index) {
      scoped = true;
    } else if (name.empty() && !reference.items.empty() && entry.cache_field_index < cache->fields().size()) {
      const std::vector<formulon::Value>& shared = cache->fields()[entry.cache_field_index].shared_items;
      const std::uint32_t item = reference.items.front();
      if (item < shared.size() && shared[item].is_text()) {
        name = shared[item].as_text();
      }
    }
  }
  formulon::c_api::parts::TextStore& store = fresh_read_scratch(wb);
  fm_pivot_calculated_item_info_t result{};
  result.struct_size = out->struct_size;
  result.field_index = entry.cache_field_index;
  result.name = store_cstr_or_null(store, name);
  result.formula = store_cstr(store, with_formula_prefix(entry.formula));
  result.scoped = entry.has_area && scoped ? 1 : 0;
  *out = result;
  return 0;
}

extern "C" fm_status_t fm_workbook_set_pivot_cache_calculated_item_formula(fm_workbook_t* wb, std::uint32_t cache_id,
                                                                           std::size_t idx, const char* formula) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  if (auto rc = check_calculated_text(formula, "formula", kMaxFormulaUnits); rc != 0) {
    return rc;
  }
  if (fm_status_t rc =
          check_calculated_edit(wb, cache_id, formula,
                                [&](const formulon::Workbook& book, formulon::pivot::PivotFormulaHost& host) {
                                  return book.check_set_calculated_item_formula(cache_id, idx, formula, host);
                                });
      rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_calculated_edit(
      wb, cache_id, formula,
      [&](formulon::pivot::PivotCache& cache, const CalculatedTables&, formulon::pivot::PivotFormulaHost& host) {
        return formulon::pivot::set_calculated_item_formula(cache, idx, formula, host);
      });
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_workbook_move_pivot_cache_calculated_item(fm_workbook_t* wb, std::uint32_t cache_id,
                                                                    std::size_t idx, std::size_t new_index) {
  clear_last_error();
  if (fm_status_t rc = check_calculated_edit(wb, cache_id, nullptr,
                                             [&](const formulon::Workbook& book, formulon::pivot::PivotFormulaHost&) {
                                               return book.check_move_calculated_item(cache_id, idx, new_index);
                                             });
      rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_calculated_edit(
      wb, cache_id, nullptr,
      [&](formulon::pivot::PivotCache& cache, const CalculatedTables&, formulon::pivot::PivotFormulaHost&) {
        return formulon::pivot::move_calculated_item(cache, idx, new_index);
      });
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_workbook_remove_pivot_cache_calculated_item(fm_workbook_t* wb, std::uint32_t cache_id,
                                                                      std::size_t idx) {
  clear_last_error();
  if (fm_status_t rc =
          check_calculated_edit(wb, cache_id, nullptr,
                                [&](const formulon::Workbook& book, formulon::pivot::PivotFormulaHost& host) {
                                  return book.check_remove_calculated_item(cache_id, idx, host);
                                });
      rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_calculated_edit(
      wb, cache_id, nullptr,
      [&](formulon::pivot::PivotCache& cache, const CalculatedTables& tables, formulon::pivot::PivotFormulaHost& host) {
        return formulon::pivot::remove_calculated_item(cache, tables, idx, host);
      });
  return finish_counted_edit(wb, applied, {1U, true});
}
