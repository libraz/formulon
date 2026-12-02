//
// Workbook host function registration: the re-entry and mutex discipline
// around the workbook's `eval::HostFunctionTable`, the file-format name
// reservation the table itself does not know about, and the immediate
// re-analysis of every formula that calls a name only a host function can
// answer, so the next calculation sees the change.

#include <cstddef>
#include <mutex>
#include <string>
#include <string_view>
#include <utility>

#include "cell.h"
#include "eval/function_registry.h"
#include "eval/host_functions.h"
#include "eval/host_tokens.h"
#include "eval/recalc_engine.h"
#include "eval/recalc_reentry.h"
#include "io/future_functions.h"
#include "parser/ast_format.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "workbook.h"
#include "workbook_formula_index.h"

namespace formulon {
namespace {

Error registration_reentry_error(const char* what) {
  return make_error(FormulonErrorCode::kGraphRecalcReentrant,
                    "Workbook host function registration called from inside a recalc or a host function callback",
                    std::string("operation=") + what);
}

Expected<void, Error> check_registration_reentry(const char* what) {
  if (eval::detail::in_engine_reentry_scope()) {
    return registration_reentry_error(what);
  }
  return Expected<void, Error>::Ok();
}

// A future function: the file formats store a call to it with a prefix.
bool reserved_by_storage_prefix(std::string_view name) {
  return io::classify_storage_prefix(name) != parser::StoragePrefixKind::None;
}

// Re-registers and dirties every formula that calls a name the evaluator does
// not resolve itself, after the host function table changed. The caller holds
// the engine mutex.
void reregister_external_name_callers(const eval::RecalcEngine::LockedMutator& mutator, const Workbook& workbook) {
  Arena parser_arena;
  for (const eval::CellNodeId cell : mutator.external_name_callers()) {
    const Cell* formula_cell =
        cell.sheet_id < workbook.sheet_count() ? workbook.sheet(cell.sheet_id).cell_at(cell.row, cell.col) : nullptr;
    if (formula_cell == nullptr || formula_cell->formula_text.empty()) {
      continue;
    }
    parser::AstNode* root = parse_stored_formula(formula_cell->formula_text, parser_arena);
    if (root == nullptr) {
      continue;
    }
    mutator.register_formula(cell, *root, workbook);
    mutator.mark_dirty(cell);
  }
}

}  // namespace

Expected<std::string_view, Error> Workbook::add_host_function(eval::HostFunctionSpec spec) {
  if (auto checked = check_registration_reentry("add"); !checked) {
    return checked.error();
  }
  std::string_view registered_name;
  {
    std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
    auto added = host_functions_->add(std::move(spec), eval::default_registry(), &reserved_by_storage_prefix);
    if (!added) {
      return added.error();
    }
    reregister_external_name_callers(engine_->locked_mutator(), *this);
    registered_name = added.value()->spec.name;
  }
  host_tokens_->flush();
  return registered_name;
}

Expected<void, Error> Workbook::check_add_host_function(const eval::HostFunctionSpec& spec) const {
  if (auto checked = check_registration_reentry("add"); !checked) {
    return checked.error();
  }
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  return host_functions_->check_add(spec, eval::default_registry(), &reserved_by_storage_prefix);
}

Expected<void, Error> Workbook::remove_host_function(std::string_view name) {
  if (auto checked = check_registration_reentry("remove"); !checked) {
    return checked.error();
  }
  {
    std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
    auto detached = host_functions_->detach(name);
    if (!detached) {
      return detached.error();
    }
    host_tokens_->detach_entry(*detached.value());
    reregister_external_name_callers(engine_->locked_mutator(), *this);
  }
  host_tokens_->flush();
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::check_remove_host_function(std::string_view name) const {
  if (auto checked = check_registration_reentry("remove"); !checked) {
    return checked.error();
  }
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  auto checked = host_functions_->check_detach(name);
  if (!checked) {
    return checked.error();
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::check_clear_host_functions() const {
  return check_registration_reentry("clear");
}

Expected<void, Error> Workbook::clear_host_functions() {
  if (auto checked = check_clear_host_functions(); !checked) {
    return checked.error();
  }
  {
    std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
    for (const auto& entry : host_functions_->detach_all()) {
      host_tokens_->detach_entry(*entry);
    }
    reregister_external_name_callers(engine_->locked_mutator(), *this);
  }
  host_tokens_->flush();
  return Expected<void, Error>::Ok();
}

std::size_t Workbook::host_function_count() const noexcept {
  return host_functions_->size();
}

const eval::HostFunctionEntry* Workbook::host_function_at(std::size_t index) const noexcept {
  return index < host_functions_->size() ? &host_functions_->at(index) : nullptr;
}

const eval::HostFunctionEntry* Workbook::find_host_function(std::string_view name) const {
  return host_functions_->find(name);
}

const eval::HostFunctionEntry* Workbook::find_called_host_function(std::string_view written) const {
  return find_host_function(eval::strip_storage_prefix(written));
}

std::optional<bool> Workbook::host_function_recalc_always(std::string_view callee) const {
  const eval::HostFunctionEntry* entry = find_called_host_function(callee);
  if (entry == nullptr) {
    return std::nullopt;
  }
  return entry->spec.recalc_always;
}

const eval::HostFunctionTable& Workbook::host_functions() const noexcept {
  return *host_functions_;
}

Expected<void, Error> Workbook::post_host_result_value(std::uint64_t token, const Value* value, bool is_final) {
  return host_tokens_->post_value(token, value, is_final);
}

Expected<void, Error> Workbook::post_host_result_array(std::uint64_t token, std::uint32_t rows, std::uint32_t cols,
                                                       const Value* values, bool is_final) {
  return host_tokens_->post_array(token, rows, cols, values, is_final);
}

Expected<void, Error> Workbook::post_host_failure(std::uint64_t token, std::optional<std::string_view> message) {
  return host_tokens_->post_failure(token, message);
}

void Workbook::set_host_result_listener(void (*listener)(std::uint64_t, void*), void* user_data) {
  host_tokens_->set_listener(listener, user_data);
}

bool Workbook::has_pending_host_calls() const noexcept {
  return host_tokens_->has_pending();
}

}  // namespace formulon
