// @size-budget: 4 KB
//
// Host function registration rules and the per-workbook table. See
// `eval/host_functions.h`.

#include "eval/host_functions.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <initializer_list>
#include <memory>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "eval/formula_localize.h"
#include "eval/function_registry.h"
#include "eval/recalc_reentry.h"
#include "eval/special_forms_catalog.h"
#include "eval/tree_walker_lazy_table.h"
#include "excel_locale.h"
#include "excel_profile.h"
#include "parser/formula_prefix.h"
#include "utils/name_syntax.h"
#include "utils/strings.h"

namespace formulon {
namespace eval {
namespace {

constexpr std::string_view kXllPrefix = "_xll.";

Error invalid_spec(const char* message, const std::string& name) {
  return make_error(FormulonErrorCode::kInvalidArgument, message, "name=" + name);
}

bool is_ascii_letter(char c) noexcept {
  return (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z');
}

bool is_name_char(char c) noexcept {
  return is_ascii_letter(c) || (c >= '0' && c <= '9') || c == '.' || c == '_';
}

bool is_logical_name(std::string_view name) noexcept {
  return strings::case_insensitive_eq(name, "TRUE") || strings::case_insensitive_eq(name, "FALSE");
}

// An ASCII letter (which rules out every `_xl` storage prefix), then letters,
// digits, `.` and `_`, forming a defined name no profile reads as a reference.
bool is_valid_host_name(std::string_view name) {
  if (name.empty() || !is_ascii_letter(name.front()) || !std::all_of(name.begin(), name.end(), is_name_char)) {
    return false;
  }
  // TRUE / FALSE are taken rather than malformed, refused with the collisions.
  if (!is_logical_name(name) && !is_valid_defined_name(name)) {
    return false;
  }
  for (const ::formulon::detail::ExcelProfileIdEntry& entry : ::formulon::detail::kExcelProfileIds) {
    const LocaleFacts& facts = locale_facts(entry.profile);
    if (opens_with_r1c1(name, facts.r1c1_row, facts.r1c1_col)) {
      return false;
    }
  }
  return true;
}

Expected<void, Error> check_params(const HostFunctionSpec& spec) {
  if (spec.description.has_value() && spec.description->empty()) {
    return invalid_spec("function description is empty", spec.name);
  }
  if (spec.params.size() > kMaxHostFunctionParams) {
    return invalid_spec("more than 255 parameters", spec.name);
  }
  if (spec.repeating_count > spec.params.size()) {
    return invalid_spec("repeating_count is larger than the parameter count", spec.name);
  }
  bool seen_optional = false;
  for (const HostParamSpec& param : spec.params) {
    if (param.description.has_value() && param.description->empty()) {
      return invalid_spec("parameter description is empty", spec.name);
    }
    if (param.kind < HostParamKind::kValue || param.kind > HostParamKind::kReference) {
      return invalid_spec("parameter kind is out of range", spec.name);
    }
    if (seen_optional && !param.optional) {
      return invalid_spec("a required parameter follows an optional one", spec.name);
    }
    seen_optional = seen_optional || param.optional;
  }
  return Expected<void, Error>::Ok();
}

// Whether the evaluator already gives `name` a meaning under some profile or locale.
bool evaluator_reserves(std::string_view name, const FunctionRegistry& registry) {
  std::uint32_t min_arity = 0;
  std::uint32_t max_arity = 0;
  if (registry.lookup(name) != nullptr || find_lazy_entry(name) != nullptr ||
      find_special_form_arity(name, &min_arity, &max_arity) || is_logical_name(name)) {
    return true;
  }
  return std::any_of(::formulon::detail::kExcelProfileIds.begin(), ::formulon::detail::kExcelProfileIds.end(),
                     [name](const ::formulon::detail::ExcelProfileIdEntry& entry) {
                       return canonical_function_name(entry.profile.locale, name) != nullptr;
                     });
}

// Releases `entry`'s user data inside the host callback scope.
void release(HostFunctionEntry& entry) {
  if (entry.spec.free_user_data != nullptr) {
    detail::HostCallbackScope scope;
    entry.spec.free_user_data(entry.spec.user_data);
  }
}

}  // namespace

std::uint32_t HostFunctionSpec::min_arity() const noexcept {
  const auto required = std::count_if(params.begin(), params.end(), [](const HostParamSpec& p) { return !p.optional; });
  return static_cast<std::uint32_t>(required);
}

std::uint32_t HostFunctionSpec::max_arity() const noexcept {
  const std::uint32_t n = param_count();
  const std::uint32_t r = repeating_count;
  if (r == 0U) {
    return n;
  }
  return n + (static_cast<std::uint32_t>(kMaxHostFunctionParams) - n) / r * r;
}

bool HostFunctionSpec::accepts_arg_count(std::uint32_t count) const noexcept {
  const std::uint32_t n = param_count();
  if (count < min_arity() || count > max_arity()) {
    return false;
  }
  return count <= n || (count - n) % repeating_count == 0U;
}

HostParamKind HostFunctionSpec::param_kind(std::uint32_t index) const noexcept {
  const std::uint32_t n = param_count();
  if (index < n) {
    return params[index].kind;
  }
  return params[n - repeating_count + (index - n) % repeating_count].kind;
}

std::string_view strip_storage_prefix(std::string_view name) noexcept {
  for (const std::string_view prefix : {parser::kFnWsPrefix, parser::kFnPrefix, kXllPrefix, parser::kUdfPrefix}) {
    if (strings::case_insensitive_starts_with(name, prefix)) {
      return name.size() > prefix.size() ? name.substr(prefix.size()) : name;
    }
  }
  return name;
}

HostFunctionTable::~HostFunctionTable() {
  clear();
}

Expected<const HostFunctionEntry*, Error> HostFunctionTable::add(HostFunctionSpec spec,
                                                                 const FunctionRegistry& registry,
                                                                 ReservedNamePredicate also_reserved) {
  if (spec.callback == nullptr) {
    return make_error(FormulonErrorCode::kBindingNullPointer, "callback is null", "name=" + spec.name);
  }
  if (!is_valid_host_name(spec.name)) {
    return invalid_spec("name is not a valid host function name", spec.name);
  }
  if (auto checked = check_params(spec); !checked) {
    return checked.error();
  }
  if (find(spec.name) != nullptr || evaluator_reserves(spec.name, registry) ||
      (also_reserved != nullptr && also_reserved(spec.name))) {
    return make_error(FormulonErrorCode::kAlreadyExists, "name is already taken", "name=" + spec.name);
  }
  auto entry = std::make_unique<HostFunctionEntry>();
  entry->id = next_id_++;
  entry->spec = std::move(spec);
  entries_.push_back(std::move(entry));
  ++generation_;
  return entries_.back().get();
}

Expected<void, Error> HostFunctionTable::remove(std::string_view name) {
  const auto it = std::find_if(entries_.begin(), entries_.end(), [name](const auto& entry) {
    return strings::case_insensitive_eq(entry->spec.name, name);
  });
  if (it == entries_.end()) {
    return make_error(FormulonErrorCode::kNotFound, "name is not a registered host function",
                      "name=" + std::string(name));
  }
  std::unique_ptr<HostFunctionEntry> removed = std::move(*it);
  entries_.erase(it);
  ++generation_;
  release(*removed);
  return Expected<void, Error>::Ok();
}

void HostFunctionTable::clear() {
  if (entries_.empty()) {
    return;
  }
  std::vector<std::unique_ptr<HostFunctionEntry>> removed = std::move(entries_);
  entries_.clear();
  ++generation_;
  for (const std::unique_ptr<HostFunctionEntry>& entry : removed) {
    release(*entry);
  }
}

const HostFunctionEntry* HostFunctionTable::find(std::string_view name) const {
  for (const std::unique_ptr<HostFunctionEntry>& entry : entries_) {
    if (strings::case_insensitive_eq(entry->spec.name, name)) {
      return entry.get();
    }
  }
  return nullptr;
}

}  // namespace eval
}  // namespace formulon
