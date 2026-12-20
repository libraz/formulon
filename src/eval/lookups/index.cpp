//
// INDEX: the classic lookup-family lazy impl that selects by position (CHOOSE
// is in `lookups/choose.cpp`). See `lookups/classic.h` for the dispatch-table
// contract and `eval/lazy_impls.h` for the shared vocabulary.

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <limits>
#include <optional>
#include <string_view>
#include <utility>
#include <vector>

#include "eval/array_alloc.h"
#include "eval/coerce.h"
#include "eval/declared_rect.h"
#include "eval/dynamic_array/common.h"
#include "eval/element_lift_scope.h"
#include "eval/eval_context.h"
#include "eval/external_ref.h"
#include "eval/function_registry.h"
#include "eval/group_element.h"
#include "eval/lazy_impls.h"
#include "eval/lift_form.h"
#include "eval/lookups/classic.h"
#include "eval/lookups/common.h"
#include "eval/lookups/selector.h"
#include "eval/name_env_resolve.h"
#include "eval/omitted_arg.h"
#include "eval/range_args.h"
#include "eval/range_resolvers.h"
#include "eval/reference/deref.h"
#include "eval/reference/ref_value.h"
#include "eval/tree_walker/broadcast.h"
#include "eval/tree_walker/dispatch.h"
#include "parser/ast.h"
#include "utils/arena.h"
#include "utils/expected.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace {

using lookup_selector::decode_index_cell;
using lookup_selector::decode_row_col;
using lookup_selector::decode_selector;
using lookup_selector::decoded_selector_at;
using lookup_selector::DecodedIndex;
using lookup_selector::IndexAxisState;
using lookup_selector::IndexSnap;
using lookup_selector::make_selector_view;
using lookup_selector::selector_cols;
using lookup_selector::selector_rows;
using lookup_selector::SelectorView;

// Materialises the whole `col`-th column (0-based) of a row-major `cells`
// rectangle (`rows` x `cols`) as a vertical `rows` x 1 `Value::Array`. Used
// by `INDEX(array, 0, col)` which Excel 365 spills as a column. Returns
// `#NUM!` on arena exhaustion.
Value index_whole_column(const std::vector<Value>& cells, std::uint32_t rows, std::uint32_t cols, std::uint32_t col,
                         Arena& arena) {
  return build_derived_array_value(rows, 1U, arena, [&](Value* buffer) {
    for (std::uint32_t r = 0; r < rows; ++r) {
      buffer[r] = cells[(static_cast<std::size_t>(r) * cols) + col];
    }
  });
}

// Materialises a whole row-major `cells` rectangle (`rows` x `cols`) as a
// `Value::Array` of the same shape. Used by the INDEX forms that select no
// single axis — `INDEX(array, 0, 0)` and its two-argument spelling
// `INDEX(array, 0)`. Returns `#NUM!` on arena exhaustion.
Value index_whole_array(const std::vector<Value>& cells, std::uint32_t rows, std::uint32_t cols, Arena& arena) {
  ArrayValue* out = array_from_values(rows, cols, cells.data(), cells.size(), arena);
  if (out == nullptr) {
    return Value::error(ErrorCode::Num);
  }
  return Value::array(out);
}

// Materialises the whole `row`-th row (0-based) of a row-major `cells`
// rectangle (`rows` x `cols`) as a horizontal 1 x `cols` `Value::Array`.
// Used by `INDEX(array, row, 0)` which Excel 365 spills as a row. Returns
// `#NUM!` on arena exhaustion.
Value index_whole_row(const std::vector<Value>& cells, std::uint32_t cols, std::uint32_t row, Arena& arena) {
  return build_derived_array_value(1U, cols, arena, [&](Value* buffer) {
    for (std::uint32_t c = 0; c < cols; ++c) {
      buffer[c] = cells[(static_cast<std::size_t>(row) * cols) + c];
    }
  });
}

enum class IndexTileKind : std::uint8_t { kScalar, kRow, kColumn, kWhole };

struct IndexTile {
  IndexTileKind kind = IndexTileKind::kScalar;
  std::uint32_t rows = 1U;
  std::uint32_t cols = 1U;
  std::uint32_t source_row = 0U;
};

// `rows` x `cols` is the source's shape, which decides the selection; a tile
// spans `span_rows` x `span_cols`, the part of the source that holds values.
IndexTile index_tile_for(std::uint32_t rows, std::uint32_t cols, std::uint32_t span_rows, std::uint32_t span_cols,
                         std::uint32_t row_idx, std::uint32_t col_idx, bool col_explicit) {
  IndexTile tile;
  if (!col_explicit) {
    if (rows == 1U && cols == 1U) {
      return tile;
    }
    if (rows == 1U) {
      if (row_idx == 0U) {
        tile.kind = IndexTileKind::kRow;
        tile.cols = span_cols;
      }
      return tile;
    }
    if (cols == 1U) {
      if (row_idx == 0U) {
        tile.kind = IndexTileKind::kColumn;
        tile.rows = span_rows;
      }
      return tile;
    }
    // The two-argument form on a 2-D source reads the omitted column
    // argument as zero, so a row selector returns that complete row and a
    // zero selector spans every row as well -- the whole array, exactly as
    // the explicit `INDEX(src, 0, 0)`. Matches the scalar path.
    if (row_idx == 0U) {
      tile.kind = IndexTileKind::kWhole;
      tile.rows = span_rows;
      tile.cols = span_cols;
      return tile;
    }
    tile.kind = IndexTileKind::kRow;
    tile.cols = span_cols;
    tile.source_row = row_idx - 1U;
    return tile;
  }

  if (rows == 1U && cols == 1U) {
    return tile;
  }
  if (rows == 1U) {
    if (col_idx == 0U) {
      tile.kind = IndexTileKind::kRow;
      tile.cols = span_cols;
    }
    return tile;
  }
  if (cols == 1U) {
    if (row_idx == 0U) {
      tile.kind = IndexTileKind::kColumn;
      tile.rows = span_rows;
    }
    return tile;
  }
  if (row_idx == 0U && col_idx == 0U) {
    tile.kind = IndexTileKind::kWhole;
    tile.rows = span_rows;
    tile.cols = span_cols;
  } else if (row_idx == 0U) {
    tile.kind = IndexTileKind::kColumn;
    tile.rows = span_rows;
  } else if (col_idx == 0U) {
    tile.kind = IndexTileKind::kRow;
    tile.cols = span_cols;
  }
  return tile;
}

template <typename CellAt>
Value index_tile_cell(const CellAt& cell_at, std::uint32_t source_rows, std::uint32_t span_rows,
                      std::uint32_t span_cols, std::uint32_t row_idx, std::uint32_t col_idx, bool col_explicit,
                      const IndexTile& tile, std::uint32_t output_row, std::uint32_t output_col) {
  if (tile.kind == IndexTileKind::kScalar) {
    const std::uint32_t source_row = col_explicit ? row_idx - 1U : (source_rows == 1U ? 0U : row_idx - 1U);
    // A 0 reaches this branch only over a single cell, which it selects.
    const std::uint32_t row_cell = row_idx == 0U ? 0U : row_idx - 1U;
    const std::uint32_t source_col = col_explicit ? col_idx - 1U : (source_rows == 1U ? row_cell : 0U);
    return cell_at(source_row, source_col);
  }

  std::uint32_t source_row = 0U;
  std::uint32_t source_col = 0U;
  switch (tile.kind) {
    case IndexTileKind::kRow:
      source_row = col_explicit ? row_idx - 1U : tile.source_row;
      source_col = output_col;
      break;
    case IndexTileKind::kColumn:
      source_row = output_row;
      source_col = col_explicit ? col_idx - 1U : 0U;
      break;
    case IndexTileKind::kWhole:
      source_row = output_row;
      source_col = output_col;
      break;
    case IndexTileKind::kScalar:
      break;
  }
  if (source_row >= span_rows && tile.kind != IndexTileKind::kRow) {
    return Value::error(ErrorCode::NA);
  }
  if (source_col >= span_cols && tile.kind != IndexTileKind::kColumn) {
    return Value::error(ErrorCode::NA);
  }
  return cell_at(source_row, source_col);
}

// The rectangle INDEX selects from, in its declared shape. A static
// reference is read on demand, so a single-cell selection reads one cell; a
// whole row, column or array spans the walked extent, as a full expansion
// would. Every other argument arrives materialised.
class IndexSource {
 public:
  IndexSource(std::vector<Value> cells, std::uint32_t rows, std::uint32_t cols)
      : cells_(std::move(cells)), rows_(rows), cols_(cols), stored_rows_(rows), stored_cols_(cols) {}
  explicit IndexSource(const ReferenceTable& table)
      : table_(&table), rows_(table.declared.rows()), cols_(table.declared.cols()) {}

  std::uint32_t rows() const noexcept { return rows_; }
  std::uint32_t cols() const noexcept { return cols_; }
  // The part of the rectangle that can hold values.
  std::uint32_t span_rows() const noexcept { return table_ != nullptr ? table_->walked.rows() : rows_; }
  std::uint32_t span_cols() const noexcept { return table_ != nullptr ? table_->walked.cols() : cols_; }

  // Reads the whole walked rectangle, for selections that may touch any of it.
  bool load(Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx, ErrorCode* out_err) {
    if (table_ == nullptr || loaded_) {
      return true;
    }
    const DeclaredRect& walked = table_->walked;
    auto block = read_table_block(*table_, walked.row_first, walked.row_last, walked.col_first, walked.col_last, arena,
                                  registry, ctx);
    if (!block) {
      *out_err = block.error();
      return false;
    }
    cells_ = std::move(block.value());
    stored_rows_ = walked.rows();
    stored_cols_ = walked.cols();
    loaded_ = true;
    return true;
  }

  // The cell at (`row`, `col`) of a materialised or loaded source.
  Value at(std::uint32_t row, std::uint32_t col) const {
    if (table_ != nullptr && (row >= stored_rows_ || col >= stored_cols_)) {
      return Value::blank(BlankGridProjection::kReferenceGridZero);
    }
    const std::size_t flat = (static_cast<std::size_t>(row) * stored_cols_) + col;
    return flat < cells_.size() ? cells_[flat] : Value::error(ErrorCode::Ref);
  }

  Value cell(std::uint32_t row, std::uint32_t col, Arena& arena, const FunctionRegistry& registry,
             const EvalContext& ctx) const {
    if (table_ != nullptr && !loaded_) {
      return read_table_cell(*table_, row, col, arena, registry, ctx);
    }
    return at(row, col);
  }

  Value row(std::uint32_t row, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx) const {
    if (table_ == nullptr) {
      return index_whole_row(cells_, cols_, row, arena);
    }
    const std::uint32_t sheet_row = table_->declared.row_first + row;
    return block_array(sheet_row, sheet_row, table_->walked.col_first, table_->walked.col_last, arena, registry, ctx);
  }

  Value column(std::uint32_t col, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx) const {
    if (table_ == nullptr) {
      return index_whole_column(cells_, rows_, cols_, col, arena);
    }
    const std::uint32_t sheet_col = table_->declared.col_first + col;
    return block_array(table_->walked.row_first, table_->walked.row_last, sheet_col, sheet_col, arena, registry, ctx);
  }

  Value whole(Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx) const {
    if (table_ == nullptr) {
      return index_whole_array(cells_, rows_, cols_, arena);
    }
    const DeclaredRect& walked = table_->walked;
    return block_array(walked.row_first, walked.row_last, walked.col_first, walked.col_last, arena, registry, ctx);
  }

 private:
  Value block_array(std::uint32_t row_first, std::uint32_t row_last, std::uint32_t col_first, std::uint32_t col_last,
                    Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx) const {
    ASSIGN_OR_RETURN_WITH(auto block,
                          read_table_block(*table_, row_first, row_last, col_first, col_last, arena, registry, ctx),
                          Value::error);
    return index_whole_array(block, row_last - row_first + 1U, col_last - col_first + 1U, arena);
  }

  const ReferenceTable* table_ = nullptr;
  std::vector<Value> cells_;
  std::uint32_t rows_ = 0U;
  std::uint32_t cols_ = 0U;
  std::uint32_t stored_rows_ = 0U;
  std::uint32_t stored_cols_ = 0U;
  bool loaded_ = false;
};

// What a scalar (row, col) selection names inside an INDEX source: one cell,
// one whole row, one whole column, or the whole source.
enum class IndexPickKind : std::uint8_t { kCell, kRow, kColumn, kWhole };

struct IndexPick {
  IndexPickKind kind = IndexPickKind::kCell;
  std::uint32_t row = 0U;  // 0-based; meaningful for kCell / kRow.
  std::uint32_t col = 0U;  // 0-based; meaningful for kCell / kColumn.
};

// The part of the one-area reference `source` a scalar pick names, keeping its sheet and its dynamic mark.
Value picked_reference(const Value& source, const IndexPick& pick, Arena& arena) {
  const RefArea& a = source.as_ref().areas[0];
  DeclaredRect rect = ref_area_rect(a);
  if (pick.kind == IndexPickKind::kCell || pick.kind == IndexPickKind::kRow) {
    rect.row_first = rect.row_last = a.row_first + pick.row;
  }
  if (pick.kind == IndexPickKind::kCell || pick.kind == IndexPickKind::kColumn) {
    rect.col_first = rect.col_last = a.col_first + pick.col;
  }
  return derived_area_ref(source, rect, arena);
}

// Resolves a scalar (row_idx, col_idx) pair against a `rows` x `cols` source.
// Zero indices are "whole dimension" in Excel's spill model. The value path
// reads the pick out of the source and the reference path maps it onto the
// source rectangle, so the two cannot disagree on what INDEX selects.
// `reference` marks the reference form, whose 2-D area needs both indices.
Expected<IndexPick, ErrorCode> index_pick(std::uint32_t rows, std::uint32_t cols, std::uint32_t row_idx,
                                          std::uint32_t col_idx, bool col_explicit, bool reference) {
  if (!col_explicit) {
    // Two-arg form.
    if (rows == 1U && cols == 1U) {
      // 1x1 range: row_num must be 1 (or 0 "whole", which collapses to the
      // sole cell).
      if (row_idx > 1U) {
        return ErrorCode::Ref;
      }
      return IndexPick{IndexPickKind::kCell, 0U, 0U};
    }
    if (rows == 1U) {
      // Row vector: sole index selects the column. Index 0 spills the
      // whole vector (a 1xN horizontal array).
      if (row_idx == 0U) {
        return IndexPick{IndexPickKind::kRow, 0U, 0U};
      }
      if (row_idx > cols) {
        return ErrorCode::Ref;
      }
      return IndexPick{IndexPickKind::kCell, 0U, row_idx - 1U};
    }
    if (cols == 1U) {
      // Column vector: sole index selects the row. Index 0 spills the
      // whole vector (an Nx1 vertical array).
      if (row_idx == 0U) {
        return IndexPick{IndexPickKind::kColumn, 0U, 0U};
      }
      if (row_idx > rows) {
        return ErrorCode::Ref;
      }
      return IndexPick{IndexPickKind::kCell, row_idx - 1U, 0U};
    }
    // A 2-D reference with a row number alone, 0 included, is #REF!
    // (Excel 365).
    if (reference) {
      return ErrorCode::Ref;
    }
    // A 2-D array with only a row selector reads the omitted column as zero,
    // so the selected row spills whole, and a zero row the whole array, as
    // `INDEX(array, 0, 0)` does below.
    if (row_idx == 0U) {
      return IndexPick{IndexPickKind::kWhole, 0U, 0U};
    }
    if (row_idx > rows) {
      return ErrorCode::Ref;
    }
    return IndexPick{IndexPickKind::kRow, row_idx - 1U, 0U};
  }
  // Three-arg form.
  if (rows == 1U) {
    // Row vector: row_num must be 1 (or 0 "whole row", which spans the
    // single row anyway).
    if (row_idx != 1U && row_idx != 0U) {
      return ErrorCode::Ref;
    }
    if (col_idx == 0U) {
      // Whole row of a 1-row source -> spill the entire vector.
      return IndexPick{IndexPickKind::kRow, 0U, 0U};
    }
    if (col_idx > cols) {
      return ErrorCode::Ref;
    }
    // A zero row keeps the column as a slice, a one-element array over an array source.
    return IndexPick{row_idx == 0U ? IndexPickKind::kColumn : IndexPickKind::kCell, 0U, col_idx - 1U};
  }
  if (cols == 1U) {
    // Column vector: col_num must be 1 (or 0 "whole column", which spans
    // the single column anyway).
    if (col_idx != 1U && col_idx != 0U) {
      return ErrorCode::Ref;
    }
    if (row_idx == 0U) {
      // Whole column of a 1-column source -> spill the entire vector.
      return IndexPick{IndexPickKind::kColumn, 0U, 0U};
    }
    if (row_idx > rows) {
      return ErrorCode::Ref;
    }
    // A zero column keeps the row as a slice, a one-element array over an array source.
    return IndexPick{col_idx == 0U ? IndexPickKind::kRow : IndexPickKind::kCell, row_idx - 1U, 0U};
  }
  // 2-D array. Zero indices spill the spanned dimension.
  if (row_idx == 0U && col_idx == 0U) {
    return IndexPick{IndexPickKind::kWhole, 0U, 0U};
  }
  if (row_idx == 0U) {
    if (col_idx > cols) {
      return ErrorCode::Ref;
    }
    return IndexPick{IndexPickKind::kColumn, 0U, col_idx - 1U};
  }
  if (col_idx == 0U) {
    if (row_idx > rows) {
      return ErrorCode::Ref;
    }
    return IndexPick{IndexPickKind::kRow, row_idx - 1U, 0U};
  }
  if (row_idx > rows || col_idx > cols) {
    return ErrorCode::Ref;
  }
  return IndexPick{IndexPickKind::kCell, row_idx - 1U, col_idx - 1U};
}

std::uint32_t area_rows(const Value& ref) {
  const RefArea& a = ref.as_ref().areas[0];
  return a.row_last - a.row_first + 1U;
}

std::uint32_t area_cols(const Value& ref) {
  const RefArea& a = ref.as_ref().areas[0];
  return static_cast<std::uint32_t>(a.col_last) - a.col_first + 1U;
}

// A source value's cells, row-major; a scalar is one cell.
std::vector<Value> value_cells(const Value& value) {
  if (!value.is_array()) {
    return {value};
  }
  const Value* cells = value.as_array_cells();
  return {cells, cells + static_cast<std::size_t>(value.as_array_rows()) * value.as_array_cols()};
}

std::uint32_t value_rows(const Value& value) {
  return value.is_array() ? value.as_array_rows() : 1U;
}

std::uint32_t value_cols(const Value& value) {
  return value.is_array() ? value.as_array_cols() : 1U;
}

Value eval_index_array_selector(const IndexSource& source, bool source_ok, ErrorCode source_error,
                                const Value& row_value, const Value* col_value, bool col_explicit, Arena& arena) {
  const std::uint32_t source_rows = source.rows();
  const std::uint32_t source_cols = source.cols();
  const SelectorView row_selector = make_selector_view(row_value);
  const Value implicit_col = Value::number(0.0);
  const SelectorView col_selector = col_explicit ? make_selector_view(*col_value) : make_selector_view(implicit_col);
  std::vector<DecodedIndex> row_decoded = decode_selector(row_selector, IndexSnap::kNearInteger);
  std::vector<DecodedIndex> col_decoded = decode_selector(col_selector, IndexSnap::kNearInteger);
  // Lifted element by element, the three-argument form, and the two-argument
  // form over a vector, select a 0 as 1: each lane yields one cell, never a
  // whole row or column (Excel 365).
  if (col_explicit || source_rows == 1U || source_cols == 1U) {
    for (std::vector<DecodedIndex>* decoded : {&row_decoded, &col_decoded}) {
      for (DecodedIndex& index : *decoded) {
        if (index.state == IndexAxisState::kValid && index.index == 0U) {
          index.index = 1U;
        }
      }
    }
  }

  const std::uint32_t selector_out_rows = selector_rows(row_selector, col_selector);
  const std::uint32_t selector_out_cols = selector_cols(row_selector, col_selector);
  std::uint32_t out_rows = selector_out_rows;
  std::uint32_t out_cols = selector_out_cols;

  // A zero selector is a tile in scalar INDEX. In array-selector mode the
  // tile is composed directly into the one flat output rectangle; no nested
  // ArrayValue is allocated per lane. Scan the selector rectangle once to
  // discover the largest tile shape that contributes to that rectangle.
  if (source_ok) {
    for (std::uint32_t r = 0; r < selector_out_rows; ++r) {
      for (std::uint32_t c = 0; c < selector_out_cols; ++c) {
        bool row_missing = false;
        const DecodedIndex& row = decoded_selector_at(row_selector, row_decoded, r, c, &row_missing);
        if (row_missing || row.state == IndexAxisState::kError) {
          continue;
        }
        DecodedIndex col{};
        bool col_missing = false;
        if (col_explicit) {
          col = decoded_selector_at(col_selector, col_decoded, r, c, &col_missing);
          if (col_missing || col.state == IndexAxisState::kError) {
            continue;
          }
        }
        if (!index_pick(source_rows, source_cols, row.index, col.index, col_explicit, /*reference=*/false)
                 .has_value()) {
          continue;
        }
        const IndexTile tile = index_tile_for(source_rows, source_cols, source.span_rows(), source.span_cols(),
                                              row.index, col.index, col_explicit);
        out_rows = std::max(out_rows, tile.rows);
        out_cols = std::max(out_cols, tile.cols);
      }
    }
  }

  return build_derived_array_value(out_rows, out_cols, arena, [&](Value* output_cells) {
    for (std::uint32_t r = 0; r < out_rows; ++r) {
      for (std::uint32_t c = 0; c < out_cols; ++c) {
        Value result = Value::error(ErrorCode::NA);
        bool row_missing = false;
        const DecodedIndex& row = decoded_selector_at(row_selector, row_decoded, r, c, &row_missing);
        if (row_missing) {
          output_cells[static_cast<std::size_t>(r) * out_cols + c] = result;
          continue;
        }
        if (row.state == IndexAxisState::kError) {
          output_cells[static_cast<std::size_t>(r) * out_cols + c] = row.error;
          continue;
        }

        DecodedIndex col{};
        bool col_missing = false;
        if (col_explicit) {
          col = decoded_selector_at(col_selector, col_decoded, r, c, &col_missing);
          if (col_missing) {
            output_cells[static_cast<std::size_t>(r) * out_cols + c] = result;
            continue;
          }
          if (col.state == IndexAxisState::kError) {
            output_cells[static_cast<std::size_t>(r) * out_cols + c] = col.error;
            continue;
          }
        }

        // Source errors are global to INDEX, but an array selector still
        // determines the output rectangle. Selector errors above retain their
        // lane-local precedence over that source error.
        if (!source_ok) {
          output_cells[static_cast<std::size_t>(r) * out_cols + c] = Value::error(source_error);
          continue;
        }
        if (!index_pick(source_rows, source_cols, row.index, col.index, col_explicit, /*reference=*/false)
                 .has_value()) {
          output_cells[static_cast<std::size_t>(r) * out_cols + c] = Value::error(ErrorCode::Ref);
          continue;
        }
        const IndexTile tile = index_tile_for(source_rows, source_cols, source.span_rows(), source.span_cols(),
                                              row.index, col.index, col_explicit);
        result = index_tile_cell(
            [&source](std::uint32_t row_at, std::uint32_t col_at) { return source.at(row_at, col_at); }, source_rows,
            source.span_rows(), source.span_cols(), row.index, col.index, col_explicit, tile, r, c);
        output_cells[static_cast<std::size_t>(r) * out_cols + c] = promote_array_result_cell(picked_group_lane(result));
      }
    }
  });
}

// Appends the areas of a (possibly nested) parenthesised union to `out`, in
// source order.
void collect_union_areas(const parser::AstNode& node, const EvalContext& ctx,
                         std::vector<const parser::AstNode*>* out) {
  const parser::AstNode& resolved = resolve_name_ast(node, ctx.name_env());
  if (resolved.kind() != parser::NodeKind::UnionOp) {
    out->push_back(&resolved);
    return;
  }
  const std::uint32_t arity = resolved.as_union_arity();
  for (std::uint32_t i = 0; i < arity; ++i) {
    collect_union_areas(resolved.as_union_child(i), ctx, out);
  }
}

// The area INDEX reads from: the `area_num`-th area of its first argument
// (default 1), where a parenthesised union supplies several areas and any
// other argument is its only area. An area past the end is `#REF!`; a 3-D
// span is `#VALUE!` whatever the area. An error `area_num` or name answers as
// it was read.
Expected<const parser::AstNode*, Value> select_index_area(const parser::AstNode& call, const Value* area_num,
                                                          Arena& arena, const FunctionRegistry& registry,
                                                          const EvalContext& ctx) {
  const parser::AstNode& source = resolve_name_ast(call.as_call_arg(0), ctx.name_env());
  if (is_three_d_reference(source)) {
    return Value::error(three_d_reference_error(source));
  }
  if (source.kind() == parser::NodeKind::UnionOp) {
    if (const std::optional<ErrorCode> invalid = union_reference_error(source, ctx)) {
      return Value::error(*invalid);
    }
  }
  // A workbook name is read as the reference its body evaluates to, and a union is evaluated once, so a failing
  // operand fails it whichever area is picked.
  const bool evaluated = source.kind() == parser::NodeKind::NameRef || source.kind() == parser::NodeKind::UnionOp;
  const Value source_ref = evaluated ? eval_node_ref(source, arena, registry, ctx) : Value::blank();
  if (source_ref.is_error()) {
    return source_ref;
  }
  const Value* united = nullptr;
  if (source_ref.is_ref() && source_ref.ref_form() == RefForm::kUnion) {
    united = &source_ref;
  } else if (source.kind() == parser::NodeKind::Literal && source.as_literal().is_ref() &&
             source.as_literal().ref_form() == RefForm::kUnion) {
    united = &source.as_literal();
  }
  std::vector<const parser::AstNode*> areas;
  if (united != nullptr) {
    // A union, or a name bound to one, supplies each of its areas as a one-area reference.
    const RefView view = united->as_ref();
    for (std::uint32_t i = 0; i < view.area_count; ++i) {
      const parser::AstNode* area =
          parser::make_literal(arena, make_ref(arena, RefForm::kArea, view.book, &view.areas[i], 1U));
      if (area == nullptr) {
        return Value::error(ErrorCode::Num);
      }
      areas.push_back(area);
    }
  } else {
    collect_union_areas(call.as_call_arg(0), ctx, &areas);
  }
  std::uint32_t area_idx = 1U;
  if (area_num != nullptr) {
    const DecodedIndex area = decode_index_cell(*area_num, IndexSnap::kNearInteger);
    if (area.state == IndexAxisState::kError) {
      return area.error;
    }
    if (area.index == 0U) {
      return Value::error(ErrorCode::Value);
    }
    area_idx = area.index;
  }
  if (area_idx > areas.size()) {
    return Value::error(ErrorCode::Ref);
  }
  // A lone first argument keeps its own node so a LET binding reaches the
  // lookup seams through their usual name look-through.
  return areas.size() == 1U ? &call.as_call_arg(0) : areas[area_idx - 1U];
}

// INDEX(array, row_num, [column_num])
//
// Returns a cell — or a whole row / column — from `array` by 1-based
// (row_num, column_num). The source array must be a `RangeOp(Ref, Ref)` or
// a single `Ref`; anything else is `#VALUE!`. Out-of-bounds indices are
// `#REF!`. Negative or non-coercible indices are `#VALUE!`.
//
// Shape disambiguation for the 2-arg form: if the array is 1-D (rows == 1
// or cols == 1), the sole index selects along the non-singleton dimension.
// For a 2-D array with only two args provided, `row_num` selects the row
// and Excel 365 spills the entire selected row — we materialise that row as
// a horizontal `Value::Array` so the spill committer places it on the sheet.
//
// Zero indices spill the whole spanned dimension, matching Excel 365:
//   * `INDEX(array, 0, col)` / `INDEX(col_vector, 0)` -> the whole column
//     `col` as a vertical array.
//   * `INDEX(array, row, 0)` / `INDEX(array, row)` (2-D, 2-arg) /
//     `INDEX(row_vector, 0)` -> the whole row `row` as a horizontal array.
//   * `INDEX(array, 0, 0)` -> the whole array.
// A 1x1 source collapses any zero index to its sole cell.

// INDEX over a grid of references. A row and a column pick one element, the
// element itself; a zero index keeps that whole row or column as a grid slice.
// One index into a one-row grid is its column; into any other grid, its row.
// An array index gives #VALUE! per element.
Value index_grid(const parser::AstNode& call, const Value& grid, Arena& arena, const FunctionRegistry& registry,
                 const EvalContext& ctx) {
  const RefView view = grid.as_ref();
  const std::uint32_t arity = call.as_call_arity();
  const bool col_explicit = arity >= 3U;
  Value indices[2] = {eval_node(call.as_call_arg(1), arena, registry, ctx),
                      col_explicit ? eval_node(call.as_call_arg(2), arena, registry, ctx) : Value::number(0.0)};
  if (indices[0].is_array() || indices[1].is_array()) {
    const Value lift_args[2] = {indices[0], indices[1]};
    return lift_over_array_args(lift_args, 2U, arena,
                                [](const Value*, std::uint32_t) { return Value::error(ErrorCode::Value); });
  }
  double picked[2] = {0.0, 0.0};
  for (int i = 0; i < 2; ++i) {
    if (indices[i].is_error()) {
      return indices[i];
    }
    ASSIGN_OR_RETURN_WITH(const auto n, coerce_to_number(indices[i]), Value::error);
    picked[i] = std::trunc(n);
    if (picked[i] < 0.0) {
      return Value::error(ErrorCode::Value);
    }
  }
  if (arity == 4U) {
    const Value area = eval_node(call.as_call_arg(3), arena, registry, ctx);
    const auto n = area.is_error() ? Expected<double, ErrorCode>(area.as_error()) : coerce_to_number(area);
    if (!n) {
      return Value::error(n.error());
    }
    if (std::trunc(n.value()) != 1.0) {
      return Value::error(ErrorCode::Ref);
    }
  }
  double row = picked[0];
  double col = picked[1];
  if (!col_explicit && view.rows == 1U) {
    row = 1.0;
    col = picked[0];
  }
  if (row > view.rows || col > view.cols) {
    return Value::error(ErrorCode::Ref);
  }
  const auto r = static_cast<std::uint32_t>(row);
  const auto c = static_cast<std::uint32_t>(col);
  if (r != 0U && c != 0U) {
    return grid_element(view, static_cast<std::size_t>(r - 1U) * view.cols + (c - 1U), arena);
  }
  return grid_slice(grid, r == 0U ? 0U : r - 1U, c == 0U ? 0U : c - 1U, r == 0U ? view.rows : 1U,
                    c == 0U ? view.cols : 1U, arena);
}

// Where INDEX reads a non-grid source: a deferred reference table, cells, or
// the error it fails with. `source` may point at `table`, so it stays put.
struct ResolvedIndexSource {
  ReferenceTable table;
  bool by_reference = false;
  ErrorCode error = ErrorCode::Value;
  std::optional<IndexSource> source;
};

// Resolves `source_node` into `*out`. A single-cell pick reads one cell by its
// declared position, so the whole-axis extent walk waits until a selection
// spans a line or more; a picked reference needs no source at all.
void resolve_index_source(const parser::AstNode& source_node, const Value& source_ref, bool picks_reference,
                          Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx,
                          ResolvedIndexSource* out) {
  const bool evaluated_source = source_node.kind() == parser::NodeKind::Call ||
                                source_node.kind() == parser::NodeKind::NameRef ||
                                source_node.kind() == parser::NodeKind::Literal;
  if (picks_reference && evaluated_source) {
    out->by_reference = true;
    return;
  }
  if (evaluated_source && evaluates_to_reference(source_node)) {
    // The call answered a value or an error, read as the source's cells.
    if (source_ref.is_error()) {
      out->error = source_ref.as_error();
    } else {
      out->source.emplace(value_cells(source_ref), value_rows(source_ref), value_cols(source_ref));
    }
    return;
  }
  const Expected<bool, ErrorCode> by_reference =
      resolve_reference_table(source_node, ctx, &out->table, TableWalk::kDeferred);
  if (!by_reference) {
    out->error = by_reference.error();
    return;
  }
  out->by_reference = by_reference.value();
  if (out->by_reference) {
    out->source.emplace(out->table);
    return;
  }
  auto resolved = resolve_range_arg(source_node, arena, registry, ctx);
  if (resolved) {
    out->source.emplace(std::move(resolved.value().cells), resolved.value().rows, resolved.value().cols);
  } else {
    out->error = resolved.error();
  }
}

// Reads every cell of a resolved source for an array row or column selector;
// false with `out->error` set when it cannot be read.
bool load_for_array_selector(const Value& source_ref, bool picks_reference, Arena& arena,
                             const FunctionRegistry& registry, const EvalContext& ctx, ResolvedIndexSource* out) {
  if (picks_reference && !out->source.has_value()) {
    auto cells = deref_cells(source_ref, /*allow_span3d=*/false, arena, registry, ctx, ReadCount::kCounted);
    if (!cells) {
      out->error = cells.error();
      return false;
    }
    out->source.emplace(std::move(cells.value().cells), cells.value().rows, cells.value().cols);
  } else {
    const auto walked = walk_reference_table(&out->table, ctx);
    if (!walked) {
      out->error = walked.error();
      return false;
    }
  }
  return out->source->load(arena, registry, ctx, &out->error);
}

// INDEX with its `area_num` already evaluated (null when omitted).
// Where the lifts noted under one INDEX call came from: its array argument,
// or the arguments that index it (and the call's own lift over an array
// index); `single` when the call picked one cell.
struct IndexLifts {
  bool array_arg = false;
  bool index_args = false;
  bool single = false;
};

Value index_in_area(const parser::AstNode& call, const Value* area_num, Arena& arena, const FunctionRegistry& registry,
                    const EvalContext& ctx, IndexLifts* lifts) {
  const std::uint32_t arity = call.as_call_arity();
  const auto area = select_index_area(call, area_num, arena, registry, ctx);
  if (!area) {
    return area.error();
  }
  const parser::AstNode& source_node = *area.value();
  // A source that evaluates to a `Ref` is picked as a reference; its cells are read only for array indices.
  const Value source_ref =
      evaluates_to_reference(source_node) ? eval_node_ref(source_node, arena, registry, ctx) : Value::blank();
  if (source_ref.is_ref() && source_ref.ref_form() == RefForm::kGrid) {
    return index_grid(call, source_ref, arena, registry, ctx);
  }
  const bool picks_reference = is_one_area_ref(source_ref);
  ResolvedIndexSource resolved_source;
  resolve_index_source(source_node, source_ref, picks_reference, arena, registry, ctx, &resolved_source);
  ReferenceTable& table = resolved_source.table;
  const bool by_reference = resolved_source.by_reference;
  ErrorCode& source_error = resolved_source.error;
  std::optional<IndexSource>& source = resolved_source.source;
  const std::uint32_t rows = picks_reference ? area_rows(source_ref) : source.has_value() ? source->rows() : 0U;
  const std::uint32_t cols = picks_reference ? area_cols(source_ref) : source.has_value() ? source->cols() : 0U;
  bool source_ok = picks_reference || source.has_value();

  // row_num is required, col_num is optional.
  const bool col_explicit = arity >= 3U;
  lifts->array_arg = take_element_lift() || lifts->array_arg;
  const Value row_val = eval_node(call.as_call_arg(1), arena, registry, ctx);
  Value col_val = Value::number(0.0);
  if (col_explicit) {
    col_val = eval_node(call.as_call_arg(2), arena, registry, ctx);
  }
  note_element_argument(call.as_call_arg(1), ctx);
  if (col_explicit) {
    note_element_argument(call.as_call_arg(2), ctx);
  }
  lifts->index_args = take_element_lift() || lifts->index_args;
  if (row_val.is_array() || col_val.is_array()) {
    lifts->index_args = true;
    // Excel's saved recalculation mark counts no read through an array index.
    source_ok = source_ok && load_for_array_selector(source_ref, picks_reference, arena, registry,
                                                     ctx.without_volatile_read_marks(), &resolved_source);
    const IndexSource no_source(std::vector<Value>{}, 0U, 0U);
    return eval_index_array_selector(source_ok ? *source : no_source, source_ok && rows != 0U && cols != 0U,
                                     source_error, row_val, col_explicit ? &col_val : nullptr, col_explicit, arena);
  }
  // A source that failed answers its own error; an empty one has no cell to pick.
  if (!source_ok || rows == 0U || cols == 0U) {
    return Value::error(source_ok ? ErrorCode::Ref : source_error);
  }
  DecodedIndex row;
  DecodedIndex col;
  Value decode_error = Value::error(ErrorCode::Value);
  if (!decode_row_col(row_val, col_val, col_explicit, &row, &col, &decode_error)) {
    return decode_error;
  }
  ASSIGN_OR_RETURN_WITH(const auto pick, index_pick(rows, cols, row.index, col.index, col_explicit, by_reference),
                        Value::error);
  lifts->single = pick.kind == IndexPickKind::kCell;
  if (picks_reference) {
    return picked_reference(source_ref, pick, arena);
  }
  if (pick.kind != IndexPickKind::kCell) {
    RETURN_IF_ERROR_WITH(walk_reference_table(&table, ctx), Value::error);
  }
  switch (pick.kind) {
    case IndexPickKind::kRow:
      return source->row(pick.row, arena, registry, ctx);
    case IndexPickKind::kColumn:
      return source->column(pick.col, arena, registry, ctx);
    case IndexPickKind::kWhole:
      return source->whole(arena, registry, ctx);
    case IndexPickKind::kCell:
      break;
  }
  const Value cell = source->cell(pick.row, pick.col, arena, registry, ctx);
  // A row number alone over a multi-row column array (not a reference) picks a 1x1 array.
  if (!col_explicit && cols == 1U && rows > 1U && !by_reference) {
    ArrayValue* one = array_from_values(1U, 1U, &cell, 1U, arena);
    if (one == nullptr) {
      return Value::error(ErrorCode::Num);
    }
    return Value::array(one);
  }
  return picked_group_element(cell);
}

}  // namespace

namespace {

// True when a GROUPBY or PIVOTBY call sits anywhere under `node`.
bool has_group_aggregator(const parser::AstNode& node) {
  if (node.kind() == parser::NodeKind::Call) {
    const std::string_view name = strip_future_prefix(node.as_call_name());
    if (strings::case_insensitive_eq(name, "GROUPBY") || strings::case_insensitive_eq(name, "PIVOTBY")) {
      return true;
    }
  }
  return parser::any_child_node(node, [](const parser::AstNode& child) { return has_group_aggregator(child); });
}

Value eval_index_call(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                      const EvalContext& ctx, IndexLifts* lifts) {
  const std::uint32_t arity = call.as_call_arity();
  if (arity < 2U || arity > 4U) {
    return Value::error(ErrorCode::Value);
  }
  if (!call_arg_supplied(call, 3U)) {
    return index_in_area(call, nullptr, arena, registry, ctx, lifts);
  }
  const Value area_num = eval_node(call.as_call_arg(3), arena, registry, ctx);
  lifts->index_args = take_element_lift();
  if (!area_num.is_array()) {
    return index_in_area(call, &area_num, arena, registry, ctx, lifts);
  }
  lifts->index_args = true;
  // An array area_num lifts the call: each element picks from its area, and the picks are read as values.
  const ArrayValue* areas = area_num.as_array();
  const Value picks = build_derived_array_value(areas->rows, areas->cols, arena, [&](Value* cells) {
    const std::size_t n = static_cast<std::size_t>(areas->rows) * areas->cols;
    for (std::size_t i = 0; i < n; ++i) {
      const Value pick = index_in_area(call, &areas->cells[i], arena, registry, ctx, lifts);
      const Value read = pick.is_ref() ? deref_shaped(pick, arena, registry, ctx, ReadCount::kCounted).value : pick;
      cells[i] = read.is_array() ? read.as_array()->cells[0] : read;
    }
  });
  lifts->single = false;
  return picks;
}

}  // namespace

// A one-cell pick takes back the lifts its array argument made, unless a
// GROUPBY / PIVOTBY sits among the arguments; lifts in the other arguments stay.
Value eval_index_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                      const EvalContext& ctx) {
  const bool before = take_element_lift();
  IndexLifts lifts;
  const Value out = eval_index_call(call, arena, registry, ctx, &lifts);
  lifts.array_arg = take_element_lift() || lifts.array_arg;
  const bool restore = lifts.single && !has_group_aggregator(call);
  put_element_lift(before || lifts.index_args || (lifts.array_arg && !restore));
  return out;
}

}  // namespace eval
}  // namespace formulon
