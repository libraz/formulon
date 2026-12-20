//
// `SpillCommitter::commit` implementation. The behavioural contract — in
// particular the four-case dispatch — is documented on the header.

#include "eval/spill_committer.h"

#include <cassert>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <utility>
#include <vector>

#include "eval/error_origin.h"
#include "sheet.h"
#include "utils/error.h"
#include "value.h"

namespace formulon {
namespace eval {

namespace {

thread_local SpillRefusalCapture* g_refusal_capture = nullptr;

std::optional<CellErrorDetail> ElementDetail(void* /*ctx*/, std::uint32_t /*index*/, const Value& element) {
  return carried_error_detail(element);
}

}  // namespace

SpillRefusalCapture::SpillRefusalCapture(const Sheet* sheet, std::uint32_t row, std::uint32_t col) noexcept
    : sheet_(sheet), row_(row), col_(col) {
  assert(g_refusal_capture == nullptr && "a refusal capture is already open on this thread");
  g_refusal_capture = this;
}

SpillRefusalCapture::~SpillRefusalCapture() noexcept {
  g_refusal_capture = nullptr;
}

void record_spill_refusal(Sheet& sheet, std::uint32_t row, std::uint32_t col, std::uint32_t rows, std::uint32_t cols,
                          SpillCause cause) {
  SpillRefusalCapture* capture = g_refusal_capture;
  if (capture != nullptr && capture->sheet_ == &sheet && capture->row_ == row && capture->col_ == col) {
    capture->refusal_ = BlockedSpillFootprint{row, col, rows, cols, cause};
  } else {
    sheet.reject_spill_footprint(row, col, rows, cols, cause);
  }
  note_spill_refused_here();
}

void SpillCommitter::notify_release() const noexcept {
  if (sheet_ == nullptr || release_callback_ == nullptr) {
    return;
  }
  const auto footprint = sheet_->committed_spill_footprint_covering(row_, col_);
  if (!footprint.has_value()) {
    return;
  }
  release_callback_(release_user_data_, *sheet_, footprint->anchor_row, footprint->anchor_col, footprint->rows,
                    footprint->cols);
}

Value SpillCommitter::commit(Value v) const {
  v = contain_escape(v);
  // A former array formula can subsequently evaluate to a scalar. Drop any
  // old region before returning it; otherwise the reverse index continues
  // to mask real cells in the former footprint.
  if (!v.is_array()) {
    if (sheet_ != nullptr) {
      // A legacy array block keeps its fixed rectangle whatever the anchor
      // commits: a scalar (a cycle value, an error) fills every cell, as
      // fitting it through the block's fill rule would.
      const auto block = sheet_->array_block_covering(row_, col_);
      if (block.has_value() && block->anchor_row == row_ && block->anchor_col == col_) {
        std::vector<Value> cells(static_cast<std::size_t>(block->rows) * block->cols, v);
        return commit_cells(block->rows, block->cols, std::move(cells));
      }
      // One scalar is not a producer giving up its array shape: a `#SPILL!`
      // from a refusal made at this anchor means a producer measured its own
      // footprint, refused it, and recorded the rectangle so the anchor can
      // be retried once whatever occupies it goes away
      // (`Sheet::reject_spill_footprint`). That record lives in the same
      // table `clear_spill` empties, so it is captured here and re-applied
      // below — the stale region still goes away and the release
      // notification still fires, but the anchor keeps the rectangle it must
      // be retried from. A `#SPILL!` that arrived from elsewhere drops a
      // stale record instead. Every other scalar takes the original path.
      std::optional<BlockedSpillFootprint> refused;
      if (v.is_error() && v.as_error() == ErrorCode::Spill && error_origin() == ErrorOrigin::kRefusedHere) {
        for (const BlockedSpillFootprint& blocked : sheet_->blocked_spill_footprints()) {
          if (blocked.anchor_row == row_ && blocked.anchor_col == col_) {
            refused = blocked;
            break;
          }
        }
      }
      notify_release();
      sheet_->clear_spill(row_, col_);
      if (refused.has_value()) {
        sheet_->reject_spill_footprint(row_, col_, refused->rows, refused->cols, refused->cause);
      }
    }
    return v;
  }
  // Inactive committer: caller did not opt in to spill, so we behave like
  // a read-only context and surface the array verbatim. The eventual
  // top-level consumer (writer / caller) decides what to do.
  if (sheet_ == nullptr) {
    return v;
  }

  const std::uint32_t rows = v.as_array_rows();
  const std::uint32_t cols = v.as_array_cols();
  if (rows == 0U || cols == 0U) {
    // Producers never emit a degenerate shape today; surface #VALUE! so
    // the caller does not silently discard the result.
    notify_release();
    sheet_->clear_spill(row_, col_);
    return Value::error(ErrorCode::Value);
  }

  // A spill whose footprint would extend past the grid edge cannot be
  // placed. `commit_spill` returns false without touching the anchor in
  // this case, which would leave a stale value (or a prior spill region)
  // in place. Detect it here — the anchor is in-grid, so `kMaxRows - row_`
  // and `kMaxCols - col_` are >= 1 and the comparison cannot wrap — clear
  // any region already anchored here, and surface the deterministic
  // `#SPILL!` Excel returns when a dynamic array runs off the sheet.
  // The refusal is recorded with the needed rectangle, as an in-grid one is.
  if (rows > Sheet::kMaxRows - row_ || cols > Sheet::kMaxCols - col_) {
    notify_release();
    sheet_->clear_spill(row_, col_);
    sheet_->reject_spill_footprint(row_, col_, rows, cols, SpillCause::kBeyondEdge);
    return Value::error(ErrorCode::Spill);
  }

  // Deep-copy the row-major cells into an owned vector. Text payloads in
  // `cells` are still string_views into the source arena; that's fine —
  // `Sheet::commit_spill` re-interns Text bytes into its own owned_strings
  // so the spill region's lifetime is independent of the producing arena.
  const Value* src = v.as_array_cells();
  const std::size_t total = static_cast<std::size_t>(rows) * static_cast<std::size_t>(cols);
  std::vector<Value> cells_vec(src, src + total);
  return commit_cells(rows, cols, std::move(cells_vec));
}

Value SpillCommitter::commit_cells(std::uint32_t rows, std::uint32_t cols, std::vector<Value> cells_vec) const {
  // Re-evaluating a producer without changing its occupied rectangle does
  // not release any blockers. In particular, volatile array formulas are
  // evaluated on every recalc wave; notifying the same blocked producers for
  // an unchanged, collision-free shape would create an artificial recovery
  // loop. A callback is still required when the shape changes or when a new
  // literal/merge now collides with the former region.
  const auto old_footprint = sheet_->committed_spill_footprint_covering(row_, col_);
  const bool release_needed =
      old_footprint.has_value() && (old_footprint->rows != rows || old_footprint->cols != cols ||
                                    sheet_->spill_would_collide(row_, col_, rows, cols));

  // commit_spill sets the anchor's cached_value to either cells[0] (on
  // success) or #SPILL! (on collision); resolve_cell_value at the anchor
  // returns that stored value. The bool return is intentionally ignored:
  // either outcome is encoded in the resolved value the caller receives.
  if (release_needed) {
    notify_release();
  }
  // The anchor's element keeps its error's origin for the commit; the stored copy carries none.
  // Every later element's detail is read from its handle or the slot before the strip.
  const Value first = cells_vec.front();
  (void)sheet_->commit_spill(row_, col_, rows, cols, std::move(cells_vec), SpillElementDetailSource{ElementDetail});
  const Value anchored = sheet_->resolve_cell_value(row_, col_);
  return first.error_handle() != 0U && anchored == first ? first : anchored;
}

}  // namespace eval
}  // namespace formulon
