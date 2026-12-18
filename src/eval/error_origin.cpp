// @size-budget: 1 KB
//
// The thread-local error-origin slot. See `error_origin.h`.

#include "eval/error_origin.h"

#include <cstdint>
#include <optional>

#include "sheet_metadata.h"
#include "value.h"

namespace formulon::eval {

namespace {

thread_local ErrorOriginSnapshot g_origin_slot;

// Whether the stamp nearest the received cell is kept when a second of the
// same kind meets it, per kind; Excel's choice is not yet measured.
constexpr bool kOperatorStampKeepsInner = true;
constexpr bool kFunctionStampKeepsInner = true;

bool stamps_received_value() noexcept {
  return g_origin_slot.origin == ErrorOrigin::kReceived && g_origin_slot.detail.code == ErrorCode::Value;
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

ErrorOriginScope::ErrorOriginScope() noexcept : saved_(g_origin_slot) {
  g_origin_slot.origin = ErrorOrigin::kNone;
}

ErrorOriginScope::~ErrorOriginScope() noexcept {
  g_origin_slot = saved_;
}

}  // namespace formulon::eval
