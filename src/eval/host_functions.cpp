// @size-budget: 4 KB
//
// Host function registration rules and the per-workbook table. See
// `eval/host_functions.h`.

#include "eval/host_functions.h"

#include <algorithm>
#include <cassert>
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
#include "eval/tree_walker.h"
#include "excel_locale.h"
#include "excel_profile.h"
#include "parser/formula_prefix.h"
#include "sheet_name.h"
#include "utils/name_syntax.h"
#include "utils/strings.h"
#include "utils/text_ops.h"

namespace formulon {
namespace eval {
namespace {

Error invalid_spec(const char* message, const std::string& name) {
  return make_error(FormulonErrorCode::kInvalidArgument, message, "name=\"" + name + "\"");
}

bool is_ascii(std::string_view name) noexcept {
  return std::all_of(name.begin(), name.end(), [](char c) { return static_cast<unsigned char>(c) < 0x80U; });
}

// Whether `a` and `b` are one name under the defined-name key: ASCII case for
// two ASCII spellings, else the wide fold a written defined name collides under.
bool same_name_key(std::string_view a, std::string_view b) {
  if (is_ascii(a) && is_ascii(b)) {
    return strings::case_insensitive_eq(a, b);
  }
  return sheet_names::write_collides(a, b);
}

bool is_logical_name(std::string_view name) {
  return same_name_key(name, "TRUE") || same_name_key(name, "FALSE");
}

// `_` (either width), which every storage prefix opens with.
bool opens_with_underscore(std::string_view name) noexcept {
  std::size_t bytes = 0;
  const std::uint32_t first = decode_utf8_step(name, 0U, &bytes);
  return first == '_' || first == 0xFF3FU;
}

// `?` and `\` (either width) and U+FEFF, refused anywhere in a host name.
bool holds_uncallable_char(std::string_view name) noexcept {
  for (const std::string_view c : {"?", "\\", "\xEF\xBC\x9F", "\xEF\xBC\xBC", "\xEF\xBB\xBF"}) {
    if (name.find(c) != std::string_view::npos) {
      return true;
    }
  }
  return false;
}

// A defined name of well-formed UTF-8 that opens with no `_`, holds none of
// the refused characters, and that no profile reads as a reference.
bool is_valid_host_name(std::string_view name) {
  if (name.empty() || !sheet_names::valid_utf8(name) || opens_with_underscore(name) || holds_uncallable_char(name)) {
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

bool any_name_in(const char* const* names, std::string_view name) {
  for (; *names != nullptr; ++names) {
    if (same_name_key(*names, name)) {
      return true;
    }
  }
  return false;
}

// Whether the evaluator already gives `name` a meaning under some profile or
// locale, compared under the defined-name key.
bool evaluator_reserves(std::string_view name, const FunctionRegistry& registry) {
  struct Probe {
    std::string_view name;
    bool hit;
  } probe{name, false};
  registry.for_each_name(
      [](std::string_view builtin, void* context) {
        auto& p = *static_cast<Probe*>(context);
        p.hit = p.hit || same_name_key(builtin, p.name);
      },
      &probe);
  if (probe.hit || any_name_in(lazy_form_names(), name) || any_name_in(parser_special_form_names(), name) ||
      is_logical_name(name)) {
    return true;
  }
  return any_localized_function_name(
      [](std::string_view localized, const void* context) {
        return same_name_key(localized, *static_cast<const std::string_view*>(context));
      },
      &name);
}

}  // namespace

void HostRegistration::destroy(HostRegistration* registration) {
  std::unique_ptr<HostRegistration> owned(registration);
  if (owned->free_user_data != nullptr) {
    detail::HostCallbackScope scope;
    owned->free_user_data(owned->user_data);
  }
}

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
  for (const std::string_view prefix :
       {parser::kFnWsPrefix, parser::kFnPrefix, parser::kXllPrefix, parser::kUdfPrefix}) {
    if (strings::case_insensitive_starts_with(name, prefix)) {
      return name.size() > prefix.size() ? name.substr(prefix.size()) : name;
    }
  }
  return name;
}

HostFunctionTable::~HostFunctionTable() {
  assert(entries_.empty());
}

Expected<const HostFunctionEntry*, Error> HostFunctionTable::add(HostFunctionSpec spec,
                                                                 const FunctionRegistry& registry,
                                                                 ReservedNamePredicate also_reserved) {
  if (auto checked = check_add(spec, registry, also_reserved); !checked) {
    return checked.error();
  }
  auto entry = std::make_unique<HostFunctionEntry>();
  entry->id = next_id_++;
  entry->registration = std::make_unique<HostRegistration>(
      HostRegistration{1, spec.on_cancel, spec.free_user_data, spec.user_data, spec.name});
  entry->spec = std::move(spec);
  entries_.push_back(std::move(entry));
  ++generation_;
  return entries_.back().get();
}

Expected<void, Error> HostFunctionTable::check_add(const HostFunctionSpec& spec, const FunctionRegistry& registry,
                                                   ReservedNamePredicate also_reserved) const {
  if (spec.callback == nullptr) {
    return make_error(FormulonErrorCode::kBindingNullPointer, "callback is null", "name=\"" + spec.name + "\"");
  }
  if (!is_valid_host_name(spec.name)) {
    return invalid_spec("name is not a valid host function name", spec.name);
  }
  if (auto checked = check_params(spec); !checked) {
    return checked.error();
  }
  const bool sync = spec.mode == HostFunctionMode::kSync;
  if (!sync && spec.mode != HostFunctionMode::kAsync && spec.mode != HostFunctionMode::kStream) {
    return invalid_spec("host function mode is out of range", spec.name);
  }
  if (!sync && spec.recalc_always) {
    return invalid_spec("recalc_always requires a synchronous host function", spec.name);
  }
  if (sync != (spec.on_cancel == nullptr)) {
    return invalid_spec("on_cancel is required exactly for asynchronous and streaming host functions", spec.name);
  }
  const bool taken = std::any_of(entries_.begin(), entries_.end(),
                                 [&spec](const auto& entry) { return same_name_key(entry->spec.name, spec.name); });
  if (taken || evaluator_reserves(spec.name, registry) || (also_reserved != nullptr && also_reserved(spec.name))) {
    return make_error(FormulonErrorCode::kAlreadyExists, "name is already taken", "name=\"" + spec.name + "\"");
  }
  return Expected<void, Error>::Ok();
}

Expected<const HostFunctionEntry*, Error> HostFunctionTable::check_detach(std::string_view name) const {
  const HostFunctionEntry* entry = find(name);
  if (entry == nullptr) {
    return make_error(FormulonErrorCode::kNotFound, "name is not a registered host function",
                      "name=\"" + std::string(name) + "\"");
  }
  return entry;
}

Expected<std::unique_ptr<HostFunctionEntry>, Error> HostFunctionTable::detach(std::string_view name) {
  auto checked = check_detach(name);
  if (!checked) {
    return checked.error();
  }
  const HostFunctionEntry* target = checked.value();
  const auto it =
      std::find_if(entries_.begin(), entries_.end(), [target](const auto& entry) { return entry.get() == target; });
  if (it == entries_.end()) {
    return make_error(FormulonErrorCode::kNotFound, "name is not a registered host function",
                      "name=\"" + std::string(name) + "\"");
  }
  std::unique_ptr<HostFunctionEntry> removed = std::move(*it);
  entries_.erase(it);
  ++generation_;
  return removed;
}

std::vector<std::unique_ptr<HostFunctionEntry>> HostFunctionTable::detach_all() {
  if (!entries_.empty()) {
    ++generation_;
  }
  return std::exchange(entries_, {});
}

const HostFunctionEntry* HostFunctionTable::find(std::string_view name) const {
  const std::size_t index = sheet_names::resolve_by(entries_.size(), [&](std::size_t i, sheet_names::Fold fold) {
    return sheet_names::same(entries_[i]->spec.name, name, fold);
  });
  return index == sheet_names::kNotFound ? nullptr : entries_[index].get();
}

}  // namespace eval
}  // namespace formulon
