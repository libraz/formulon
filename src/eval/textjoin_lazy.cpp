
#include "eval/textjoin_lazy.h"

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "eval/array_context.h"
#include "eval/coerce.h"
#include "eval/error_origin.h"
#include "eval/eval_context.h"
#include "eval/lazy_impls.h"
#include "eval/omitted_arg.h"
#include "eval/range_args.h"
#include "eval/scalar_args.h"
#include "eval/tail_array.h"
#include "parser/ast.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/text_ops.h"
#include "utils/utf8_length.h"
#include "value.h"

namespace formulon {
namespace eval {

namespace {

// Longest UTF-8 sequence, and therefore the most trailing bytes of a buffer
// whose decoding a later append can still change.
// @limit: internal
constexpr std::size_t kMaxUtf8SequenceBytes = 4u;

// Running UTF-16 unit count for a buffer that is appended to repeatedly.
//
// `utf16_units_in` walks the whole buffer, so calling it after every append
// costs O(n^2) in the accumulated length. Summing the pieces' own counts
// instead would be O(1) but not the same number: a truncated sequence at
// the end of one piece counts as one malformed unit per byte until the
// continuation bytes arrive, at which point the same bytes decode as a
// single codepoint. Since the cap decides whether TEXTJOIN returns text or
// `#CALC!`, that difference is Excel-observable.
//
// So the count is committed only for the prefix a later append can no
// longer affect — everything up to the last `kMaxUtf8SequenceBytes` — and
// the short tail is re-decoded each round. `units_of` returns exactly what
// `utf16_units_in` would, at O(1) amortised cost per append.
class RunningUtf16Units {
 public:
  std::uint64_t units_of(std::string_view buffer) {
    while (committed_bytes_ + kMaxUtf8SequenceBytes <= buffer.size()) {
      std::size_t step = 0;
      const std::uint32_t cp = decode_utf8_step(buffer, committed_bytes_, &step);
      if (step == 0) {
        break;  // Defensive: the decoder only reports 0 past the end.
      }
      committed_units_ += utf16_width(cp);
      committed_bytes_ += step;
    }
    return committed_units_ + utf16_units_in(buffer.substr(committed_bytes_));
  }

 private:
  std::size_t committed_bytes_ = 0;
  std::uint64_t committed_units_ = 0;
};

// Flattened text argument cells: `texts` views every cell's text, and each run
// covers `count` consecutive texts repeated `repeat` times over. A text cell is
// viewed in place; any other cell's text projection is interned in `arena`.
struct TextRuns {
  struct Run {
    std::size_t first;
    std::size_t count;
    std::uint64_t repeat;
  };
  Arena& arena;
  std::vector<std::string_view> texts;
  std::vector<Run> runs;

  bool push_text(const Value& v, Value* out_err) {
    if (v.is_text()) {
      texts.push_back(v.as_text());
      return true;
    }
    auto t = coerce_to_text(v);
    if (!t) {
      *out_err = Value::error(t.error());
      return false;
    }
    texts.push_back(arena.intern(t.value()));
    return true;
  }

  // Makes the last pushed text a run of its own, repeated `repeat` times.
  void close_single(std::uint64_t repeat) { runs.push_back(Run{texts.size() - 1U, 1U, repeat}); }
};

// Appends `v`'s text projection as a single cell.
bool push_cell(const Value& v, TextRuns* out, Value* out_err) {
  if (!out->push_text(v, out_err)) {
    return false;
  }
  out->close_single(1U);
  return true;
}

// Flattens a whole-axis array in row-major order: the repeated tail becomes
// one run, so the declared size is honoured without being expanded.
bool flatten_tail_array(const TailArray& ta, TextRuns* out, Value* out_err) {
  if (ta.axis == TailAxis::kRows) {
    for (std::uint32_t r = 0; r < ta.head; ++r) {
      for (std::uint32_t c = 0; c < ta.cols; ++c) {
        if (!push_cell(tail_array_at(ta, r, c), out, out_err)) {
          return false;
        }
      }
    }
    const std::size_t first = out->texts.size();
    for (std::uint32_t c = 0; c < ta.cols; ++c) {
      if (!out->push_text(ta.tail[c], out_err)) {
        return false;
      }
    }
    const std::uint64_t repeat = ta.rows - ta.head;
    if (repeat > 0U) {
      out->runs.push_back(TextRuns::Run{first, ta.cols, repeat});
    } else {
      out->texts.resize(first);
    }
    return true;
  }
  for (std::uint32_t r = 0; r < ta.rows; ++r) {
    for (std::uint32_t c = 0; c < ta.head; ++c) {
      if (!push_cell(tail_array_at(ta, r, c), out, out_err)) {
        return false;
      }
    }
    if (ta.cols > ta.head) {
      if (!out->push_text(ta.tail[r], out_err)) {
        return false;
      }
      out->close_single(ta.cols - ta.head);
    }
  }
  return true;
}

// Whether `node` is a written reference spanning a whole column or row.
bool spans_whole_axis(const parser::AstNode& node, const EvalContext& ctx) {
  std::uint32_t rows = 0;
  std::uint32_t cols = 0;
  return static_reference_shape(node, ctx, &rows, &cols) && (rows == Sheet::kMaxRows || cols == Sheet::kMaxCols);
}

// Flattens `node` (scalar, range, or array) into `out`, appending each
// cell's text projection in row-major order. Mirrors the range-flattening
// the generic `accepts_ranges` dispatcher performs for an ordinary
// aggregator argument; TEXTJOIN's own `text1, [text2], ...` positions need
// the same treatment, just resolved directly from the AST instead of
// through the dispatcher's per-position loop (which cannot special-case
// `delimiter` — see the header comment).
bool flatten_text_arg(const parser::AstNode& node, Arena& arena, const FunctionRegistry& registry,
                      const EvalContext& ctx, TextRuns* out, Value* out_err) {
  // A whole column / row, a reference a call returns and an operator over one are joined at their declared size, the
  // way SUMPRODUCT reads them: `A:A&""` keeps every row past the used range, and an empty `Z:Z` is all empty texts.
  const parser::AstNode& target = node;
  const parser::NodeKind k = target.kind();
  // A multi-area reference is refused, a union of one area with itself included.
  if (k == parser::NodeKind::UnionOp) {
    *out_err = Value::error(ErrorCode::Value);
    return false;
  }
  if (k == parser::NodeKind::BinaryOp || k == parser::NodeKind::UnaryOp || k == parser::NodeKind::NameRef ||
      k == parser::NodeKind::ExternalRef || is_returned_reference(target, ctx) || spans_whole_axis(target, ctx)) {
    const Shaped shaped = eval_node_shaped(target, arena, registry, ctx);
    if (shaped.tail_array != nullptr) {
      return flatten_tail_array(*shaped.tail_array, out, out_err);
    }
    if (shaped.value.is_error()) {
      *out_err = shaped.value;
      return false;
    }
    if (!shaped.value.is_array()) {
      return push_cell(shaped.value, out, out_err);
    }
    const ArrayValue* arr = shaped.value.as_array();
    const std::size_t n = static_cast<std::size_t>(arr->rows) * static_cast<std::size_t>(arr->cols);
    for (std::size_t i = 0; i < n; ++i) {
      if (!push_cell(arr->cells[i], out, out_err)) {
        return false;
      }
    }
    return true;
  }
  const Value v = eval_node_as_array(node, arena, registry, ctx);
  if (v.is_error()) {
    *out_err = v;
    return false;
  }
  const ArrayValue* arr = v.as_array();
  const std::size_t n = static_cast<std::size_t>(arr->rows) * static_cast<std::size_t>(arr->cols);
  out->texts.reserve(out->texts.size() + n);
  out->runs.reserve(out->runs.size() + n);
  for (std::size_t i = 0; i < n; ++i) {
    if (!push_cell(arr->cells[i], out, out_err)) {
      return false;
    }
  }
  return true;
}

}  // namespace

Value eval_textjoin_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                         const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  if (arity < 3U) {
    return Value::error(ErrorCode::Value);
  }

  // delimiter (arg 0): scalar or range/array text. `eval_node_as_array`
  // always wraps a scalar into a 1x1 array, so `delimiters` is never
  // empty. An array delimiter is applied cyclically below, over the
  // flattened text pieces.
  // An error held in a delimiter cell is reported once ignore_empty has coerced.
  std::uint32_t delim_ref_rows = 0;
  std::uint32_t delim_ref_cols = 0;
  std::uint32_t delim_cols = 1U;
  const bool delim_from_cells = static_reference_shape(call.as_call_arg(0), ctx, &delim_ref_rows, &delim_ref_cols);
  Value delim_cell_error = Value::blank();
  std::vector<std::string> delimiters;
  const Value delim_v = eval_delimiters_as_array(call.as_call_arg(0), arena, registry, ctx);
  if (delim_v.is_error()) {
    if (!delim_from_cells) {
      return delim_v;
    }
    delim_cell_error = delim_v;
  } else {
    const ArrayValue* delim_arr = delim_v.as_array();
    const std::size_t delim_n = static_cast<std::size_t>(delim_arr->rows) * static_cast<std::size_t>(delim_arr->cols);
    delimiters.reserve(delim_n);
    delim_cols = delim_arr->cols;
    for (std::size_t i = 0; i < delim_n; ++i) {
      auto t = coerce_to_text(delim_arr->cells[i]);
      if (!t) {
        if (!delim_from_cells) {
          return Value::error(t.error());
        }
        delim_cell_error = Value::error(t.error());
        break;
      }
      delimiters.push_back(std::move(t.value()));
    }
  }

  // ignore_empty (arg 1): scalar only; omitted is TRUE, a blank reference FALSE.
  bool ignore_empty = true;
  if (!is_omitted_arg(call.as_call_arg(1))) {
    Value ignore_err = Value::blank();
    if (!eval_bool_arg(call.as_call_arg(1), arena, registry, ctx, ignore_empty, ignore_err)) {
      return ignore_err;
    }
  }
  if (delim_cell_error.is_error()) {
    return delim_cell_error;
  }

  // text1, [text2], ... (args 2..N): each may be scalar, range, or array;
  // flatten every argument's cells, in call order, into one run list.
  TextRuns pieces{arena, {}, {}};
  for (std::uint32_t i = 2; i < arity; ++i) {
    Value err = Value::blank();
    if (!flatten_text_arg(call.as_call_arg(i), arena, registry, ctx, &pieces, &err)) {
      return err;
    }
  }

  std::string out;
  bool first = true;
  RunningUtf16Units counter;
  std::uint64_t delim_index = 0;
  // The delimiters of a whole column or row repeat at its declared size; past the cells read they are empty.
  const std::uint64_t row_len = delim_from_cells ? std::max(delim_ref_cols, delim_cols) : delim_cols;
  const std::uint64_t cycle =
      delim_from_cells ? std::max<std::uint64_t>(delim_ref_rows * row_len, delimiters.size()) : delimiters.size();
  const auto next_delimiter = [&]() -> std::string_view {
    const std::uint64_t at = delim_index++ % cycle;
    const std::uint64_t cell = (at / row_len) * delim_cols + at % row_len;
    if (at % row_len >= delim_cols || cell >= delimiters.size()) {
      return {};
    }
    return delimiters[static_cast<std::size_t>(cell)];
  };
  bool all_delimiters_empty = true;
  for (const std::string& d : delimiters) {
    all_delimiters_empty = all_delimiters_empty && d.empty();
  }
  for (const TextRuns::Run& piece : pieces.runs) {
    // A run of only empty cells that are skipped, or joined by empty
    // delimiters, adds nothing however often it repeats. Any other run grows
    // the result each round, so the cap below ends a long one early.
    bool contributes = false;
    for (std::size_t t = piece.first; t < piece.first + piece.count; ++t) {
      contributes = contributes || !pieces.texts[t].empty();
    }
    if (!contributes && (ignore_empty || all_delimiters_empty)) {
      first = first && ignore_empty;
      continue;
    }
    for (std::uint64_t k = 0; k < piece.repeat; ++k) {
      for (std::size_t t = piece.first; t < piece.first + piece.count; ++t) {
        const std::string_view text = pieces.texts[t];
        if (ignore_empty && text.empty()) {
          continue;
        }
        // An empty cell joined by empty delimiters adds nothing.
        if (text.empty() && all_delimiters_empty) {
          first = false;
          continue;
        }
        if (!first) {
          out.append(next_delimiter());
        }
        out.append(text);
        first = false;
        // Cap check after each appended piece, on the joined result rather than
        // on the piece: the cap is a property of the whole string, and the
        // first piece that carries it over is the one that fails the call.
        if (counter.units_of(out) > kExcelTextCapUnits) {
          note_error_origin(CellErrorDetail{ErrorCode::Calc, CellErrorDetail::Shape::kIftab, 9U, 605U});
          return Value::error(ErrorCode::Calc);
        }
      }
    }
  }
  return Value::text(arena.intern(out));
}

}  // namespace eval
}  // namespace formulon
