//
// Defined names for `Workbook`: replacing and editing the name table with the
// formula re-indexing that follows, and the erasers for the hidden names an
// AutoFilter or slicer keeps.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <mutex>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>
#include <vector>

#include "defined_name.h"
#include "defined_name_table.h"
#include "eval/builtin_names.h"
#include "eval/eval_profile_scope.h"
#include "eval/formula_entry.h"
#include "eval/formula_localize.h"
#include "eval/recalc_engine.h"
#include "excel_locale.h"
#include "io/xlsb/table_records.h"
#include "parser/ast.h"
#include "parser/external_book_spelling.h"
#include "parser/formula_prefix.h"
#include "parser/parse_status.h"
#include "sheet.h"
#include "sheet_name.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/formula_text.h"
#include "utils/name_syntax.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "workbook.h"
#include "workbook_formula_index.h"
#include "workbook_internal.h"
#include "workbook_ref_rewrite.h"
#include "workbook_sheet_mutation.h"

namespace formulon {

namespace {

using detail::defined_name_index;
using detail::kFilterDatabaseName;

// The uses of a defined name `name` of scope `scope` (-1 for the workbook), seen from the formulas owned by
// sheet `host` (-1 for none), respelled to the name's spelling. A use is an unqualified name or an unknown call
// that collates `=` with it and that the scope rules bind to it; a qualified use of a workbook-scope name whose
// sheet has no such local is stored as `[0]!name`.
class DefinedNameRespell final : public parser::RefTransform {
 public:
  DefinedNameRespell(const std::vector<Sheet>& sheets, const DefinedNameTable& names, std::string_view name,
                     std::int32_t scope, std::int32_t host)
      : sheets_(sheets), names_(names), name_(name), keys_{std::string(name)}, scope_(scope), host_(host) {}

  std::optional<parser::Reference> apply(const parser::Reference& ref) const override { return ref; }

  std::optional<NameRespell> apply_name(std::string_view sheet, std::string_view name) const override {
    if (!sheet_names::wide_equal(name, name_)) {
      return std::nullopt;
    }
    if (!sheet.empty()) {
      const std::size_t qualifier = detail::find_sheet_index(sheets_, sheet);
      if (scope_ >= 0 || qualifier == Workbook::kNoSheet || has_local(static_cast<std::int32_t>(qualifier))) {
        return std::nullopt;
      }
      return NameRespell{name_, true};
    }
    if (!binds_here() || name == name_) {
      return std::nullopt;
    }
    return NameRespell{name_, false};
  }

  bool filters_parsed_trees() const noexcept override { return true; }
  bool may_rewrite(const parser::AstNode& root) const override { return references_any_name(root, keys_); }
  const std::vector<std::string>* required_name_references() const noexcept override { return &keys_; }

  std::optional<std::string_view> apply_call_name(std::string_view name) const override {
    if (!sheet_names::wide_equal(name, name_) || eval::resolve_builtin_function_name(name) != nullptr ||
        !binds_here() || name == name_) {
      return std::nullopt;
    }
    return name_;
  }

 private:
  // A same-key sheet-local name hides a workbook-scope name from a call as it does from a name.
  bool binds_here() const { return scope_ >= 0 ? host_ == scope_ : host_ < 0 || !has_local(host_); }

  bool has_local(std::int32_t sheet) const {
    for (const DefinedName& entry : names_.entries()) {
      if (entry.local_sheet_id == sheet && sheet_names::wide_equal(entry.name, name_)) {
        return true;
      }
    }
    return false;
  }

  const std::vector<Sheet>& sheets_;
  const DefinedNameTable& names_;
  std::string_view name_;
  std::vector<std::string> keys_;
  std::int32_t scope_;
  std::int32_t host_;
};

// Respells every formula's use of `name` of scope `scope` after it was defined or took a new spelling.
void respell_defined_name_uses(Workbook& owner, std::vector<Sheet>& sheets, DefinedNameTable& names,
                               std::vector<TableMetadata>& tables,
                               std::vector<std::unique_ptr<pivot::PivotCache>>& pivot_caches,
                               const eval::RecalcEngine::LockedMutator& mutator, const FormulaTree::Ledger& ledger,
                               std::string_view name, std::int32_t scope) {
  if (strings::case_insensitive_starts_with(name, parser::kNamePrefix)) {
    return;
  }
  std::vector<DefinedNameRespell> hosts;
  hosts.reserve(sheets.size());
  for (std::size_t sheet = 0; sheet < sheets.size(); ++sheet) {
    hosts.emplace_back(sheets, names, name, scope, static_cast<std::int32_t>(sheet));
  }
  std::vector<const parser::RefTransform*> per_sheet;
  per_sheet.reserve(hosts.size());
  for (const DefinedNameRespell& host : hosts) {
    per_sheet.push_back(&host);
  }
  const DefinedNameRespell unowned(sheets, names, name, scope, -1);
  rewrite_workbook_formulas(owner, sheets, names, tables, pivot_caches, per_sheet, unowned, mutator, ledger, {}, {}, {},
                            FormulaRebind::kRespell);
}

/// `formula` without its leading '=', bound to `book_name`; refuses a bare '=' and a second '=' as entry does.
Expected<std::string, Error> normalize_defined_name_body(std::string formula, std::string_view book_name) {
  const std::size_t prefix = formula_prefix_len(formula);
  if (prefix != 0U && (formula.size() == prefix || formula[prefix] == '=')) {
    const auto code = formula.size() == prefix ? parser::ParseErrorCode::ExpectedExpression
                                               : parser::ParseErrorCode::EntryDoubleEquals;
    return make_error(parser::parse_error_status(code), parser::default_message(code), "field=formula");
  }
  formula.erase(0, prefix);
  if (!book_name.empty()) {
    return parser::bind_self_book_names(formula, book_name);
  }
  return formula;
}

/// Diagnostic context naming a defined-name scope: `scope=workbook` or
/// `scope=<sheet index>` (a workbook-scope id is -1).
std::string scope_context(std::int32_t local_sheet_id) {
  return local_sheet_id == -1 ? std::string("scope=workbook") : "scope=" + std::to_string(local_sheet_id);
}

/// True for the built-ins a sheet owns: `Print_Area` and `Print_Titles`.
bool is_sheet_builtin(std::string_view builtin) {
  return builtin == "Print_Area" || builtin == "Print_Titles";
}

/// The `SheetKind` word a refusal names.
std::string_view sheet_kind_word(SheetKind kind) {
  return kind == SheetKind::kDialogsheet  ? "dialog sheet"
         : kind == SheetKind::kMacrosheet ? "macro sheet"
                                          : "sheet of another kind";
}

}  // namespace

/// Removes the `_FilterDatabase` name scoped to `sheet_index`. Returns true
/// when one existed.
bool erase_filter_database_name(DefinedNameTable& names, std::size_t sheet_index) {
  const std::size_t index = defined_name_index(names, kFilterDatabaseName, static_cast<std::int32_t>(sheet_index));
  if (index == names.size()) {
    return false;
  }
  names.edit([index](std::vector<DefinedName>& entries) {
    entries.erase(entries.begin() + static_cast<std::ptrdiff_t>(index));
  });
  return true;
}

/// Removes the workbook-scoped names `cache_names` (slicer cache names)
/// resolve to. Returns true when any was removed.
bool erase_slicer_cache_names(DefinedNameTable& names, const std::vector<std::string>& cache_names) {
  bool removed = false;
  // One removal per cache name, in order: each removal changes what the next name resolves to, so this cannot batch.
  for (const std::string& cache_name : cache_names) {
    if (const std::size_t index = defined_name_index(names, cache_name, -1); index != names.size()) {
      names.edit([index](std::vector<DefinedName>& entries) {
        entries.erase(entries.begin() + static_cast<std::ptrdiff_t>(index));
      });
      removed = true;
    }
  }
  return removed;
}

void Workbook::set_defined_names(std::vector<DefinedName> names) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  if (!file_name().empty()) {
    for (DefinedName& entry : names) {
      entry.formula = parser::bind_self_book_names(entry.formula, file_name());
    }
  }
  std::vector<std::string> changed;
  {
    // Declaration order matters for duplicate definitions. Metadata and
    // case-only spelling changes do not alter name resolution.
    using Definitions = std::vector<std::pair<std::int32_t, std::string_view>>;
    const auto group = [](const std::vector<DefinedName>& entries) {
      std::unordered_map<std::string, Definitions> grouped;
      for (const DefinedName& entry : entries) {
        grouped[collection_names::fold_key(entry.name)].emplace_back(entry.local_sheet_id, entry.formula);
      }
      return grouped;
    };
    const auto before = group(defined_names_.entries());
    const auto after = group(names);
    for (const auto& [name, definitions] : before) {
      const auto found = after.find(name);
      if (found == after.end() || definitions != found->second) {
        changed.push_back(name);
      }
    }
    for (const auto& [name, definitions] : after) {
      if (before.find(name) == before.end()) {
        changed.push_back(name);
      }
    }
  }
  for (const DefinedName& entry : names) {
    bind_external_books_unlocked(std::string_view(entry.formula));
  }
  defined_names_.edit([&names](std::vector<DefinedName>& entries) { entries = std::move(names); });
  if (changed.empty()) {
    return;
  }
  const auto affected = close_affected_names(defined_names_, std::move(changed));
  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  reindex_formulas_if(sheets_, mutator, *this,
                      [&](const parser::AstNode& root) { return references_any_name(root, affected); });
}

Expected<void, Error> Workbook::set_defined_name(std::string name, std::string formula) {
  return set_defined_name_scoped(std::move(name), std::move(formula), -1);
}

std::string Workbook::stored_defined_name(std::string_view name) const {
  return eval::stored_defined_name(excel_profile_.locale, name);
}

std::string Workbook::addressed_defined_name(std::string_view name, std::int32_t local_sheet_id) const {
  if (defined_name_index(defined_names_, name, local_sheet_id) != defined_names_.size()) {
    return std::string(name);
  }
  return stored_defined_name(name);
}

Expected<DefinedNameKey, Error> Workbook::resolve_defined_name_key_unlocked(std::string_view name,
                                                                            std::string_view formula,
                                                                            std::int32_t local_sheet_id) const {
  if (name.empty()) {
    return make_error(FormulonErrorCode::kInvalidArgument, "name is empty");
  }
  if (local_sheet_id < -1 || (local_sheet_id >= 0 && static_cast<std::size_t>(local_sheet_id) >= sheets_.size())) {
    return make_error(FormulonErrorCode::kInvalidArgument, "local_sheet_id is out of range",
                      scope_context(local_sheet_id) + " sheet_count=" + std::to_string(sheets_.size()));
  }
  DefinedNameKey key{addressed_defined_name(name, local_sheet_id), local_sheet_id};
  // An existing entry is upserted unchecked, and an empty formula with no entry is a no-op.
  if (formula.empty() || defined_name_index(defined_names_, key.name, key.local_sheet_id) != defined_names_.size()) {
    return key;
  }
  // A new print area or print titles added at workbook scope goes to the
  // active worksheet whatever its formula names; with a chartsheet active it
  // stays at workbook scope.
  const bool sheet_builtin = strings::case_insensitive_starts_with(key.name, parser::kNamePrefix) &&
                             is_sheet_builtin(eval::builtin_defined_name(key.name));
  if (sheet_builtin && key.local_sheet_id < 0 && !sheets_.empty()) {
    const std::uint32_t active = active_sheet();
    const SheetKind kind = sheets_[active].kind();
    if (kind == SheetKind::kWorksheet) {
      key.local_sheet_id = static_cast<std::int32_t>(active);
      if (defined_name_index(defined_names_, key.name, key.local_sheet_id) != defined_names_.size()) {
        return key;
      }
    } else if (kind != SheetKind::kChartsheet) {
      return make_error(FormulonErrorCode::kInvalidArgument,
                        "a built-in Print_Area or Print_Titles in workbook scope needs the active sheet to be a "
                        "worksheet or chartsheet, but it is a " +
                            std::string(sheet_kind_word(kind)),
                        "name=\"" + key.name + "\" active_sheet=" + std::to_string(active));
    }
  }
  // Only a worksheet takes a new print area or print titles; a loaded one stays settable and clearable.
  if (key.local_sheet_id >= 0 && is_sheet_builtin(eval::builtin_defined_name(key.name)) &&
      sheets_[static_cast<std::size_t>(key.local_sheet_id)].kind() != SheetKind::kWorksheet) {
    return make_error(FormulonErrorCode::kInvalidArgument,
                      "name is a print area or print titles, which needs a worksheet scope",
                      "name=\"" + key.name + "\" " + scope_context(key.local_sheet_id));
  }
  const auto table_named = [&key](const auto& table) { return detail::table_named(table, key.name); };
  const std::vector<io::xlsb::XlsbRetainedTable> retained = io::xlsb::xlsb_retained_tables(*this);
  const LocaleFacts& locale = locale_facts(excel_profile_);
  if (!is_valid_defined_name(key.name) || opens_with_r1c1(key.name, locale.r1c1_row, locale.r1c1_col)) {
    return make_error(FormulonErrorCode::kInvalidArgument, "name is not a valid defined name",
                      "name=\"" + key.name + "\"");
  }
  if (std::any_of(tables_.begin(), tables_.end(), table_named) ||
      std::any_of(retained.begin(), retained.end(), table_named)) {
    return make_error(FormulonErrorCode::kAlreadyExists, "name is taken by a table", "name=\"" + key.name + "\"");
  }
  if (defined_names_.index().collides(key.name, NameScope::only(key.local_sheet_id))) {
    return make_error(FormulonErrorCode::kAlreadyExists, "name is taken in this scope", "name=\"" + key.name + "\"");
  }
  return key;
}

Expected<DefinedNameKey, Error> Workbook::resolve_defined_name_key(std::string name, std::string formula,
                                                                   std::int32_t local_sheet_id) const {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  ASSIGN_OR_RETURN(auto body, normalize_defined_name_body(std::move(formula), file_name()));
  return resolve_defined_name_key_unlocked(name, body, local_sheet_id);
}

Expected<void, Error> Workbook::set_defined_name_scoped(std::string name, std::string formula,
                                                        std::int32_t local_sheet_id, DefinedNameKey* stored_key) {
  // Resolution, mutation, and the dependent graph rebuild must share one
  // critical section. Otherwise a concurrent sheet removal can change the
  // count between validation and insertion, or a recalc can observe the
  // new definition before its graph is rebuilt.
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  // A call respells to the name only where the host has no built-in of that name.
  const eval::ScopedEvalProfile profile_scope(excel_profile(), text_index_unit());
  ASSIGN_OR_RETURN(formula, normalize_defined_name_body(std::move(formula), file_name()));
  ASSIGN_OR_RETURN(auto resolved, resolve_defined_name_key_unlocked(name, formula, local_sheet_id));
  name = std::move(resolved.name);
  local_sheet_id = resolved.local_sheet_id;
  bind_external_books_unlocked(std::string_view(formula));
  if (stored_key != nullptr) {
    *stored_key = DefinedNameKey{name, local_sheet_id};
  }
  // An upsert: the name resolves within the requested scope only, and the
  // entry found takes the new spelling and formula and keeps its hidden flag,
  // comment and macro kind, as an Excel RefersTo edit does.
  if (const std::size_t index = defined_name_index(defined_names_, name, local_sheet_id);
      index != defined_names_.size()) {
    // Formulas spelling the stored name are found through it; the new spelling resolves to the same entry.
    std::string stored = defined_names_.entries()[index].name;
    const bool respelled = !formula.empty() && name != stored;
    // A new formula or a removal changes what each use of the name means without rewriting it; a respelling
    // passes through the reference rewrite.
    const bool retargeted = formula.empty() || formula != defined_names_.entries()[index].formula;
    defined_names_.edit([&](std::vector<DefinedName>& entries) {
      const auto it = entries.begin() + static_cast<std::ptrdiff_t>(index);
      if (formula.empty()) {
        entries.erase(it);
        return;
      }
      it->name = std::move(name);
      it->formula = std::move(formula);
      // Excel files a macro name whose formula is assigned under function category 14.
      if (it->macro_kind != NameMacroKind::kNone) {
        it->function_group = 14U;
      }
    });
    // Retargeting or removing an existing name changes what every formula
    // that references it (directly or through another name that expands
    // to it) resolves to, so their dep-graph edges and cached values are
    // now stale; a formula that never mentions this name is unaffected.
    // Re-register and dirty just that subset, and clear spill geometry
    // only where one of them anchors a spill, rather than the workbook-
    // wide rebuild `reindex_all_formulas` would force.
    const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
    if (respelled) {
      // Excel respells every use of a name whose spelling an edit changed.
      const std::string spelled = defined_names_.entries()[index].name;
      respell_defined_name_uses(*this, sheets_, defined_names_, tables_, pivot_caches_, mutator, kept_tree_bytes_,
                                spelled, local_sheet_id);
    }
    reindex_formulas_referencing_name(sheets_, mutator, *this, stored);
    if (retargeted) {
      bump_reference_epoch();
    }
    return Expected<void, Error>::Ok();
  }
  // No existing entry; appending only makes sense if a formula is
  // supplied. An empty-formula "remove" against a non-existent name is
  // a successful no-op.
  if (formula.empty()) {
    return Expected<void, Error>::Ok();
  }
  DefinedName entry;
  entry.name = std::move(name);
  entry.formula = std::move(formula);
  entry.local_sheet_id = local_sheet_id;
  defined_names_.append(std::move(entry));
  const std::string defined = defined_names_.entries().back().name;
  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  // Excel respells every formula's use of a new name, an unknown call of that spelling included.
  respell_defined_name_uses(*this, sheets_, defined_names_, tables_, pivot_caches_, mutator, kept_tree_bytes_, defined,
                            local_sheet_id);
  // Adding a name can make an already-calculated #NAME? formula resolvable.
  // Only a formula that actually mentions this name (or another name that
  // expands to it) could have produced that stale #NAME?, so scope the
  // re-register/dirty pass to that subset rather than every formula.
  reindex_formulas_referencing_name(sheets_, mutator, *this, defined);
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::set_defined_name_hidden(std::string_view name, std::int32_t local_sheet_id,
                                                        bool hidden) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  if (const std::size_t index = defined_name_index(defined_names_, name, local_sheet_id);
      index != defined_names_.size()) {
    defined_names_.set_hidden(index, hidden);
    return Expected<void, Error>::Ok();
  }
  return make_error(FormulonErrorCode::kInvalidArgument, "name matches no defined name",
                    "name=\"" + std::string(name) + "\" " + scope_context(local_sheet_id));
}

Expected<void, Error> Workbook::set_defined_name_comment(std::string_view name, std::int32_t local_sheet_id,
                                                         std::string comment) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  if (const std::size_t index = defined_name_index(defined_names_, name, local_sheet_id);
      index != defined_names_.size()) {
    defined_names_.set_comment(index, std::move(comment));
    return Expected<void, Error>::Ok();
  }
  return make_error(FormulonErrorCode::kInvalidArgument, "name matches no defined name",
                    "name=\"" + std::string(name) + "\" " + scope_context(local_sheet_id));
}

std::vector<std::string> loaded_builtin_name_folds(const std::vector<LoadedNameScope>& names, ExcelLocale locale) {
  std::vector<std::string> folds(names.size());
  for (std::size_t i = 0; i < names.size(); ++i) {
    const LoadedNameScope& entry = names[i];
    if (strings::case_insensitive_starts_with(entry.name, parser::kNamePrefix)) {
      continue;
    }
    const std::string_view builtin = eval::entered_builtin_defined_name(locale, entry.name);
    if (builtin.empty()) {
      continue;
    }
    const bool hidden_by_builtin = std::any_of(names.begin(), names.end(), [&](const LoadedNameScope& other) {
      return (other.local_sheet_id == entry.local_sheet_id ||
              (entry.local_sheet_id >= 0 && other.local_sheet_id < 0)) &&
             strings::case_insensitive_starts_with(other.name, parser::kNamePrefix) &&
             strings::case_insensitive_eq(eval::builtin_defined_name(other.name), builtin);
    });
    if (!hidden_by_builtin) {
      folds[i] = std::string(parser::kNamePrefix).append(builtin);
    }
  }
  return folds;
}

std::vector<LoadedNameFold> Workbook::fold_loaded_builtin_names(std::vector<DefinedName>& names,
                                                                ExcelLocale locale) const {
  std::vector<LoadedNameScope> scopes;
  scopes.reserve(names.size());
  for (const DefinedName& entry : names) {
    scopes.push_back(LoadedNameScope{entry.name, entry.local_sheet_id});
  }
  std::vector<std::string> stored = loaded_builtin_name_folds(scopes, locale);
  std::vector<LoadedNameFold> folds;
  for (std::size_t i = 0; i < names.size(); ++i) {
    if (!stored[i].empty()) {
      folds.push_back(LoadedNameFold{names[i].name, stored[i], names[i].local_sheet_id});
      names[i].name = std::move(stored[i]);
    }
  }
  if (!folds.empty()) {
    for (DefinedName& entry : names) {
      entry.formula = eval::spell_folded_names(*this, names, entry.local_sheet_id, folds, entry.formula);
    }
  }
  return folds;
}

}  // namespace formulon
