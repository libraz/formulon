// @size-budget: 1 KB
//
// The thread-local error-origin slot. See `error_origin.h`.

#include "eval/error_origin.h"

#include <cstdint>
#include <optional>
#include <vector>

#include "sheet_metadata.h"
#include "value.h"

namespace formulon::eval {

namespace {

thread_local ErrorOriginSnapshot g_origin_slot;
// One minted handle: its detail and where its error entered the formula.
struct HandleEntry {
  CellErrorDetail detail;
  const parser::AstNode* entry = nullptr;
  // The argument that last read this error in bulk, as an array element.
  const parser::AstNode* bulk_arg = nullptr;
  // The argument that last read this error among two or more elements.
  const parser::AstNode* many_arg = nullptr;
  // The outermost evaluated argument this error came out of so far.
  const parser::AstNode* through_arg = nullptr;
  // Whether an operator or function stamped this error after it entered.
  bool stamped = false;
};

// The error-origin table of the evaluation under the outermost open scope;
// handle h is entry h - 1.
thread_local std::vector<HandleEntry> g_handle_table;
thread_local std::uint32_t g_scope_depth = 0;
thread_local std::uint64_t g_handle_mints = 0;
thread_local std::uint64_t g_stamp_scans = 0;
thread_local std::uint64_t g_through_arg_writes = 0;

// Whether the stamp nearest the received cell is kept when a second of the
// same kind meets it, per kind; Excel's choice is not yet measured.
constexpr bool kOperatorStampKeepsInner = true;
constexpr bool kFunctionStampKeepsInner = true;

bool stamps_received_value() noexcept {
  return g_origin_slot.origin == ErrorOrigin::kReceived && g_origin_slot.detail.code == ErrorCode::Value;
}

// The table entry behind `value`'s handle; null for a value carrying none.
const HandleEntry* entry_of(const Value& value) noexcept {
  const std::uint32_t handle = value.error_handle();
  return handle == 0U || handle > g_handle_table.size() ? nullptr : &g_handle_table[handle - 1U];
}

std::uint32_t mint_entry(HandleEntry entry) {
  if (g_scope_depth == 0U) {
    return 0U;
  }
  g_handle_table.push_back(entry);
  ++g_handle_mints;
  return static_cast<std::uint32_t>(g_handle_table.size());
}

}  // namespace

void note_error_origin(CellErrorDetail detail) noexcept {
  g_origin_slot.origin = ErrorOrigin::kMeasured;
  g_origin_slot.detail = detail;
}

void note_calc_sub_type(std::uint32_t sub_type) noexcept {
  note_error_origin(CellErrorDetail{ErrorCode::Calc, CellErrorDetail::Shape::kSubType, sub_type, 0U});
}

void note_unknown_error_origin() noexcept {
  g_origin_slot.origin = ErrorOrigin::kUnknown;
}

void note_refused_read() noexcept {
  g_origin_slot.origin = ErrorOrigin::kRefusedRead;
}

bool is_refused_read(const Value& value) noexcept {
  return g_origin_slot.origin == ErrorOrigin::kRefusedRead && value.is_error() && value.as_error() == ErrorCode::Calc;
}

void note_received_error(ErrorCode code) noexcept {
  g_origin_slot.origin = ErrorOrigin::kReceived;
  g_origin_slot.detail = CellErrorDetail{code, CellErrorDetail::Shape::kPropagated, 0U, 0U};
  g_origin_slot.anchor = nullptr;
}

void anchor_received_error(const parser::AstNode* node) noexcept {
  if (g_origin_slot.origin == ErrorOrigin::kReceived) {
    g_origin_slot.anchor = node;
  }
}

const parser::AstNode* received_error_anchor() noexcept {
  return g_origin_slot.origin == ErrorOrigin::kReceived ? g_origin_slot.anchor : nullptr;
}

void stamp_received_operator(std::uint8_t binop) noexcept {
  if (stamps_received_value() && (!kOperatorStampKeepsInner || g_origin_slot.detail.binop == 0U)) {
    g_origin_slot.detail.binop = binop;
  }
}

void stamp_received_function(std::optional<std::uint32_t> iftab) noexcept {
  if (!stamps_received_value()) {
    return;
  }
  if (!iftab.has_value()) {
    g_origin_slot.origin = ErrorOrigin::kNone;
    return;
  }
  if (*iftab != 0U && (!kFunctionStampKeepsInner || g_origin_slot.detail.iftab == 0U)) {
    g_origin_slot.detail.iftab = *iftab;
  }
}

void note_spill_refused_here() noexcept {
  g_origin_slot.origin = ErrorOrigin::kRefusedHere;
}

void forget_error_origin() noexcept {
  g_origin_slot.origin = ErrorOrigin::kNone;
}

ErrorOrigin error_origin() noexcept {
  return g_origin_slot.origin;
}

CellErrorDetail noted_error_detail() noexcept {
  return g_origin_slot.detail;
}

ErrorOriginSnapshot snapshot_error_origin() noexcept {
  return g_origin_slot;
}

void restore_error_origin(const ErrorOriginSnapshot& snapshot) noexcept {
  g_origin_slot = snapshot;
}

std::uint32_t mint_error_handle(CellErrorDetail detail) noexcept {
  return mint_entry(HandleEntry{detail, nullptr});
}

std::optional<CellErrorDetail> error_handle_detail(std::uint32_t handle) noexcept {
  if (handle == 0U || handle > g_handle_table.size()) {
    return std::nullopt;
  }
  return g_handle_table[handle - 1U].detail;
}

std::optional<CellErrorDetail> carried_error_detail(const Value& value) noexcept {
  if (!value.is_error()) {
    return std::nullopt;
  }
  const ErrorCode code = value.as_error();
  const std::optional<CellErrorDetail> received = error_handle_detail(value.error_handle());
  if (received.has_value() && received->code == code) {
    return received;
  }
  if (g_origin_slot.origin == ErrorOrigin::kMeasured && g_origin_slot.detail.code == code) {
    return g_origin_slot.detail;
  }
  return std::nullopt;
}

bool error_handles_minted() noexcept {
  return !g_handle_table.empty();
}

std::uint32_t error_handle_mark() noexcept {
  return static_cast<std::uint32_t>(g_handle_table.size());
}

void enter_error_handles(std::uint32_t mark, const parser::AstNode* node, bool overwrite) noexcept {
  for (std::size_t i = mark; i < g_handle_table.size(); ++i) {
    if (overwrite || g_handle_table[i].entry == nullptr) {
      g_handle_table[i].entry = node;
      g_handle_table[i].stamped = false;
    }
  }
}

const parser::AstNode* error_handle_entry(std::uint32_t handle) noexcept {
  return handle == 0U || handle > g_handle_table.size() ? nullptr : g_handle_table[handle - 1U].entry;
}

void note_bulk_read_handles(std::uint32_t mark, const parser::AstNode* arg) noexcept {
  for (std::size_t i = mark; i < g_handle_table.size(); ++i) {
    g_handle_table[i].bulk_arg = arg;
  }
}

const parser::AstNode* error_handle_bulk_arg(std::uint32_t handle) noexcept {
  return handle == 0U || handle > g_handle_table.size() ? nullptr : g_handle_table[handle - 1U].bulk_arg;
}

void note_argument_read(std::uint32_t mark, const parser::AstNode* arg, std::size_t elements) noexcept {
  enter_error_handles(mark, arg, /*overwrite=*/false);
  if (elements < 2U) {
    return;
  }
  for (std::size_t i = mark; i < g_handle_table.size(); ++i) {
    g_handle_table[i].many_arg = arg;
  }
}

const parser::AstNode* error_handle_many_arg(std::uint32_t handle) noexcept {
  return handle == 0U || handle > g_handle_table.size() ? nullptr : g_handle_table[handle - 1U].many_arg;
}

void note_argument_handles(std::uint32_t mark, const parser::AstNode* arg) noexcept {
  g_through_arg_writes += g_handle_table.size() - mark;
  for (std::size_t i = mark; i < g_handle_table.size(); ++i) {
    g_handle_table[i].through_arg = arg;
  }
}

const parser::AstNode* error_handle_through_arg(std::uint32_t handle) noexcept {
  return handle == 0U || handle > g_handle_table.size() ? nullptr : g_handle_table[handle - 1U].through_arg;
}

bool error_handle_stamped(std::uint32_t handle) noexcept {
  return handle != 0U && handle <= g_handle_table.size() && g_handle_table[handle - 1U].stamped;
}

Value reenter_error(const Value& value, const parser::AstNode* node) {
  const HandleEntry* entry = entry_of(value);
  if (entry == nullptr || entry->entry == node) {
    return value;
  }
  return Value::error(value.as_error(), mint_entry(HandleEntry{entry->detail, node}));
}

bool carries_stampable_error(const Value& value) noexcept {
  const HandleEntry* entry = entry_of(value);
  return entry != nullptr && entry->detail.code == ErrorCode::Value &&
         entry->detail.shape == CellErrorDetail::Shape::kPropagated;
}

Value stamp_error_operator(const Value& value, std::uint8_t binop) {
  if (!carries_stampable_error(value)) {
    return value;
  }
  HandleEntry stamped = *entry_of(value);
  if (kOperatorStampKeepsInner && stamped.detail.binop != 0U) {
    return value;
  }
  stamped.detail.binop = binop;
  stamped.stamped = true;
  return Value::error(ErrorCode::Value, mint_entry(stamped));
}

Value stamp_error_function(const Value& value, std::optional<std::uint32_t> iftab) {
  if (!carries_stampable_error(value)) {
    return value;
  }
  if (!iftab.has_value()) {
    return Value::error(ErrorCode::Value);
  }
  HandleEntry stamped = *entry_of(value);
  if (*iftab == 0U || (kFunctionStampKeepsInner && stamped.detail.iftab != 0U)) {
    return value;
  }
  stamped.detail.iftab = *iftab;
  stamped.stamped = true;
  return Value::error(ErrorCode::Value, mint_entry(stamped));
}

std::uint64_t error_handle_mints() noexcept {
  return g_handle_mints;
}

void reset_error_handle_mints() noexcept {
  g_handle_mints = 0;
}

void note_error_stamp_scan(std::size_t count) noexcept {
  g_stamp_scans += count;
}

std::uint64_t error_stamp_scans() noexcept {
  return g_stamp_scans;
}

void reset_error_stamp_scans() noexcept {
  g_stamp_scans = 0;
}

std::uint64_t error_through_arg_writes() noexcept {
  return g_through_arg_writes;
}

void reset_error_through_arg_writes() noexcept {
  g_through_arg_writes = 0;
}

ErrorOriginScope::ErrorOriginScope() noexcept : saved_(g_origin_slot) {
  g_origin_slot.origin = ErrorOrigin::kNone;
  ++g_scope_depth;
}

ErrorOriginScope::~ErrorOriginScope() noexcept {
  g_origin_slot = saved_;
  if (--g_scope_depth == 0U) {
    g_handle_table.clear();
  }
}

}  // namespace formulon::eval
