#include "io/shared_formula_groups.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <string>
#include <string_view>
#include <vector>

#include "io/dynamic_array_formula.h"
#include "merge_range.h"
#include "parser/ast.h"
#include "parser/func_id_table.h"
#include "parser/parser.h"
#include "parser/parser_detail.h"
#include "parser/token.h"
#include "parser/tokenizer.h"
#include "row_cells.h"
#include "utils/a1_ref.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/formula_text.h"
#include "utils/heap_budget.h"
#include "utils/index_sort.h"
#include "utils/status_macros.h"
#include "utils/strings.h"

namespace formulon {
namespace io {

bool sharable_formula_cell(const Sheet& sheet, std::uint32_t row, std::uint32_t col, const Cell* cell) {
  return cell != nullptr && !cell->formula_text.empty() && cell->array_block_rows == 0U &&
         !is_dynamic_array_formula(*cell) && sheet.spill_region_at_anchor(row, col) == nullptr &&
         sheet.data_table_anchored_at(row, col) == nullptr;
}

bool unshared_reference(const parser::AstNode& node, SharedGroupSite site) {
  const auto any_child = [&node, site] {
    return parser::any_child_node(node,
                                  [site](const parser::AstNode& child) { return unshared_reference(child, site); });
  };
  const bool xlsx = site == SharedGroupSite::kXlsxSave;
  switch (node.kind()) {
    case parser::NodeKind::Ref:
      return !node.as_ref().sheet.empty();
    case parser::NodeKind::Ref3D:
    case parser::NodeKind::StructuredRef:
      return true;
    case parser::NodeKind::ExternalRef:
      return !xlsx;
    case parser::NodeKind::UnionOp:
    case parser::NodeKind::IntersectOp:
      return !xlsx || any_child();
    case parser::NodeKind::RangeOp: {
      if (xlsx) {
        return any_child();
      }
      if (node.as_range_arity() != 2U || parser::range_token_width(node, 0) != 2U) {
        return true;
      }
      const parser::AstNode& first = node.as_range_operand(0);
      const parser::AstNode& last = node.as_range_operand(1);
      if (first.kind() != parser::NodeKind::Ref || last.kind() != parser::NodeKind::Ref) {
        return true;
      }
      const parser::Reference& a = first.as_ref();
      const parser::Reference& b = last.as_ref();
      return !a.sheet.empty() || !b.sheet.empty() ||
             (site == SharedGroupSite::kFormation && (a.col_abs != b.col_abs || a.row_abs != b.row_abs));
    }
    default:
      return any_child();
  }
}

namespace {

// Whether `root` is one token Excel never groups on open: an integer PtgInt holds (0..65535) unless `leading_space`
// precedes it, a boolean, an error, or a call of an argument-less fixed-arity built-in (PtgFunc). A group a file
// declares over such a token is kept, as Excel keeps it.
bool LoneUngroupedToken(const parser::AstNode& root, bool leading_space) {
  if (root.paren_depth() != 0U) {
    return false;
  }
  switch (root.kind()) {
    case parser::NodeKind::Literal: {
      const Value& v = root.as_literal();
      if (v.is_boolean()) {
        return true;
      }
      if (!v.is_number()) {
        return false;
      }
      constexpr double kPtgIntMax = 65535.0;
      const double d = v.as_number();
      return !leading_space && d >= 0.0 && d <= kPtgIntMax && d == static_cast<double>(static_cast<std::uint16_t>(d));
    }
    case parser::NodeKind::ErrorLiteral:
      return root.as_ref_error_site() == nullptr;
    case parser::NodeKind::Call: {
      if (root.as_call_arity() != 0U) {
        return false;
      }
      const parser::XlsbFuncEntry* entry = parser::lookup_func_by_name(root.as_call_name());
      return entry != nullptr && !entry->variadic && entry->arg_min == 0U && entry->arg_max == 0U;
    }
    default:
      return false;
  }
}

using parser::Token;
using parser::TokenKind;

// Smallest rectangle of free cells of one formula that Excel makes a group on open: five stay single and six group,
// measured.
constexpr std::uint64_t kOpenGroupCells = 6U;

// Opens and closes a reference endpoint in a shift key; a literal byte of this value is doubled.
constexpr char kMark = '\x01';

constexpr std::uint32_t kNoCell = UINT32_MAX;

void AppendLiteral(std::string& key, std::string_view text) {
  for (const char c : text) {
    key.push_back(c);
    if (c == kMark) {
      key.push_back(c);
    }
  }
}

void AppendSigned(std::string& key, std::int64_t value) {
  if (value < 0) {
    key.push_back('-');
    value = -value;
  }
  char digits[20];
  std::size_t n = 0;
  do {
    digits[n++] = static_cast<char>('0' + value % 10);
    value /= 10;
  } while (value != 0);
  while (n != 0) {
    key.push_back(digits[--n]);
  }
}

// A column endpoint: `C` and the column when absolute, `c` and its offset from `col` when relative.
void AppendColumn(std::string& key, std::uint32_t one_based, bool absolute, std::uint32_t col) {
  key.push_back(absolute ? 'C' : 'c');
  AppendSigned(key, absolute ? static_cast<std::int64_t>(one_based)
                             : static_cast<std::int64_t>(one_based) - 1 - static_cast<std::int64_t>(col));
}

// A row endpoint: `R` and the row when absolute, `r` and its offset from `row` when relative.
void AppendRow(std::string& key, std::uint64_t one_based, bool absolute, std::uint32_t row) {
  key.push_back(absolute ? 'R' : 'r');
  AppendSigned(key, absolute ? static_cast<std::int64_t>(one_based)
                             : static_cast<std::int64_t>(one_based) - 1 - static_cast<std::int64_t>(row));
}

// The 1-based column of a whole-column endpoint (`A`, `$XFD`), 0 when the lexeme is none.
std::uint32_t ColumnEndpoint(std::string_view lexeme, bool* absolute) {
  *absolute = !lexeme.empty() && lexeme.front() == '$';
  return parser::detail::DecodeColumnLetters(*absolute ? lexeme.substr(1) : lexeme);
}

// The 1-based row of a whole-row endpoint (`1`, `$1048576`), 0 when the token is none.
std::uint64_t RowEndpoint(const Token& token, bool* absolute) {
  std::string_view digits = token.lexeme;
  *absolute = !digits.empty() && digits.front() == '$';
  if (*absolute) {
    digits.remove_prefix(1);
  }
  if (!token.is_integer || digits.empty() || !parser::detail::IsAllAsciiDigits(digits)) {
    return 0U;
  }
  const std::uint64_t row = parser::detail::DecodeDigitRunClamped(digits, a1::kMaxRows);
  return row > a1::kMaxRows ? 0U : row;
}

// A formula's shift key before it is placed at a cell: the kept bytes, escaped, and the reference endpoints between
// them. One formula text gives one template wherever it stands.
struct ShiftTemplate {
  struct Endpoint {
    std::uint32_t literal_end;  // end of the bytes kept before this endpoint
    std::uint64_t one_based;
    bool column;
    bool absolute;
    bool opens;   // a mark precedes it
    bool closes;  // a mark follows it
  };
  std::string literals;
  std::vector<Endpoint> endpoints;

  void Add(std::uint64_t one_based, bool column, bool absolute, bool opens, bool closes) {
    endpoints.push_back(
        Endpoint{static_cast<std::uint32_t>(literals.size()), one_based, column, absolute, opens, closes});
  }
};

// The shift key of `tmpl` placed at `(row, col)`.
void RenderKey(const ShiftTemplate& tmpl, std::uint32_t row, std::uint32_t col, std::string& key) {
  key.clear();
  std::size_t from = 0;
  for (const ShiftTemplate::Endpoint& e : tmpl.endpoints) {
    key.append(tmpl.literals, from, e.literal_end - from);
    from = e.literal_end;
    if (e.opens) {
      key.push_back(kMark);
    }
    if (e.column) {
      AppendColumn(key, static_cast<std::uint32_t>(e.one_based), e.absolute, col);
    } else {
      AppendRow(key, e.one_based, e.absolute, row);
    }
    if (e.closes) {
      key.push_back(kMark);
    }
  }
  key.append(tmpl.literals, from, std::string::npos);
}

// Strips the `_xlfn.` prefix a stored future function may carry.
std::string_view FunctionName(std::string_view lexeme) {
  constexpr std::string_view kFuture = "_xlfn.";
  return strings::case_insensitive_starts_with(lexeme, kFuture) ? lexeme.substr(kFuture.size()) : lexeme;
}

// Appends a call head with ASCII `A`-`Z` folded, so `abs(` and `ABS(` give one key while `äfn(` and `Äfn(`, or a
// full-width spelling, do not, as Excel groups them (measured).
void AppendCallName(std::string& key, std::string_view name) {
  const std::size_t from = key.size();
  AppendLiteral(key, name);
  for (std::size_t i = from; i < key.size(); ++i) {
    key[i] = strings::ascii_to_lower(key[i]);
  }
}

// Builds the shift template of `formula`: placed at a cell, each relative row or column of a reference becomes its
// offset from the cell and every other byte is kept, so two cells have one key exactly when one's formula is the
// other's moved to its cell. False for a text whose references the key does not model (a lexer
// error, a structured or external reference, a sheet span, a `#REF!` with a glued address, a LAMBDA); such a cell
// joins no group. A name a LET binds is kept as text: a pair of them is a range no group shares.
bool BuildShiftTemplate(parser::Tokenizer& tokenizer, std::string_view formula, ShiftTemplate& tmpl) {
  tmpl.literals.clear();
  tmpl.endpoints.clear();
  tokenizer.reset(formula);
  const std::vector<Token>& tokens = tokenizer.tokens();
  if (!tokenizer.errors().empty()) {
    return false;
  }
  const auto next_solid = [&tokens](std::size_t i) {
    for (++i; i < tokens.size() && tokens[i].kind == TokenKind::Whitespace; ++i) {
    }
    return i < tokens.size() ? i : tokens.size() - 1U;
  };
  const auto kind_at = [&tokens](std::size_t i) { return tokens[i].kind; };
  TokenKind previous = TokenKind::Eof;  // the last non-whitespace token before `i`
  for (std::size_t i = 0; i < tokens.size(); ++i) {
    const Token& token = tokens[i];
    const std::size_t next = next_solid(i);
    switch (token.kind) {
      case TokenKind::Eof:
        return true;
      case TokenKind::Invalid:
      case TokenKind::LBracket:
      case TokenKind::RBracket:
      case TokenKind::ExternalQualifier:
        return false;
      case TokenKind::Whitespace:
        AppendLiteral(tmpl.literals, token.lexeme);
        continue;
      case TokenKind::ErrorLiteral:
        if (token.error_code == ErrorCode::Ref &&
            (kind_at(next) == TokenKind::CellRef || kind_at(next) == TokenKind::Ident ||
             kind_at(next) == TokenKind::Number)) {
          return false;
        }
        AppendLiteral(tmpl.literals, token.lexeme);
        break;
      case TokenKind::CellRef: {
        // A cell-shaped function name (`LOG10(`) stays a name, as the parser reads it.
        if (kind_at(next) == TokenKind::LParen && previous != TokenKind::Bang &&
            (next == i + 1U || previous != TokenKind::Colon) && parser::is_cellref_shaped_function_name(token.lexeme)) {
          AppendCallName(tmpl.literals, token.lexeme);
          break;
        }
        std::string_view letters;
        std::string_view digits;
        bool col_abs = false;
        bool row_abs = false;
        if (!parser::detail::SplitA1Run(token.lexeme, &letters, &digits, &col_abs, &row_abs)) {
          return false;
        }
        tmpl.Add(parser::detail::DecodeColumnLetters(letters), true, col_abs, true, false);
        tmpl.Add(parser::detail::DecodeDigitRunClamped(digits, a1::kMaxRows), false, row_abs, false, true);
        break;
      }
      case TokenKind::Ident:
      case TokenKind::Number: {
        const bool ident = token.kind == TokenKind::Ident;
        if (ident && kind_at(next) == TokenKind::LParen &&
            strings::case_insensitive_eq(FunctionName(token.lexeme), "LAMBDA")) {
          return false;
        }
        if (ident && kind_at(next) == TokenKind::LParen) {
          AppendCallName(tmpl.literals, token.lexeme);
          break;
        }
        const std::size_t far = kind_at(next) == TokenKind::Colon ? next_solid(next) : next;
        if (far != next && kind_at(far) == token.kind) {
          if (kind_at(next_solid(far)) == TokenKind::Bang) {
            return false;
          }
          // A whole-column (`A:C`) or whole-row (`1:3`) pair.
          bool first_abs = false;
          bool last_abs = false;
          const std::uint64_t first = ident ? ColumnEndpoint(token.lexeme, &first_abs) : RowEndpoint(token, &first_abs);
          const std::uint64_t last =
              ident ? ColumnEndpoint(tokens[far].lexeme, &last_abs) : RowEndpoint(tokens[far], &last_abs);
          if (first != 0U && last != 0U) {
            for (std::size_t at = i; at <= far; ++at) {
              if (at != i && at != far) {
                AppendLiteral(tmpl.literals, tokens[at].lexeme);
                continue;
              }
              tmpl.Add(at == i ? first : last, ident, at == i ? first_abs : last_abs, true, true);
            }
            previous = token.kind;
            i = far;
            continue;
          }
        }
        // A `$`-anchored row outside a pair is refused by the parser.
        if (!ident && !token.lexeme.empty() && token.lexeme.front() == '$') {
          return false;
        }
        AppendLiteral(tmpl.literals, token.lexeme);
        break;
      }
      default:
        AppendLiteral(tmpl.literals, token.lexeme);
        break;
    }
    previous = token.kind;
  }
  return true;
}

// A formula cell. The pointer stays valid for the whole pass: it inserts and erases no cell.
struct FormulaCell {
  std::uint32_t row;
  std::uint32_t col;
  const Cell* cell;
};

// Sorts distinct row keys ascending: by marking them when they lie dense, else through the shared sort.
void SortRows(std::vector<std::uint32_t>& rows) {
  if (rows.empty()) {
    return;
  }
  std::uint32_t low = rows.front();
  std::uint32_t high = rows.front();
  for (const std::uint32_t row : rows) {
    low = row < low ? row : low;
    high = row > high ? row : high;
  }
  const std::size_t span = static_cast<std::size_t>(high - low) + 1U;
  if (span > 4U * rows.size() + 64U) {
    sort_ascending(rows);
    return;
  }
  std::vector<bool> present(span);
  for (const std::uint32_t row : rows) {
    present[row - low] = true;
  }
  rows.clear();
  for (std::size_t k = 0; k < span; ++k) {
    if (present[k]) {
      rows.push_back(low + static_cast<std::uint32_t>(k));
    }
  }
}

// The sheet's formula cells in row-major order, read straight from its rows (the pass runs on a book being loaded,
// which nothing else can reach yet), with the start of each row's run for lookups by address.
class FormulaGrid {
 public:
  explicit FormulaGrid(const Sheet& sheet) {
    std::vector<std::uint32_t> rows;
    rows.reserve(sheet.rows().size());
    for (const auto& [row, stored] : sheet.rows()) {
      if (!stored.empty()) {
        rows.push_back(row);
      }
    }
    SortRows(rows);
    for (const std::uint32_t row : rows) {
      const std::size_t begin = cells_.size();
      for (const RowCells::Entry entry : sheet.rows().find(row)->second.entries_from(0U)) {
        if (!entry.cell.formula_text.empty()) {
          cells_.push_back(FormulaCell{row, entry.col, &entry.cell});
        }
      }
      if (cells_.size() != begin) {
        rows_.push_back(row);
        row_begin_.push_back(static_cast<std::uint32_t>(begin));
      }
    }
    row_begin_.push_back(static_cast<std::uint32_t>(cells_.size()));
    below_.assign(cells_.size(), kNoCell);
    for (std::size_t p = 0; p + 1U < rows_.size(); ++p) {
      if (rows_[p + 1U] != rows_[p] + 1U) {
        continue;
      }
      std::uint32_t lower = row_begin_[p + 1U];
      for (std::uint32_t i = row_begin_[p]; i < row_begin_[p + 1U]; ++i) {
        while (lower < row_begin_[p + 2U] && cells_[lower].col < cells_[i].col) {
          ++lower;
        }
        if (lower < row_begin_[p + 2U] && cells_[lower].col == cells_[i].col) {
          below_[i] = lower;
        }
      }
    }
  }

  const std::vector<FormulaCell>& cells() const { return cells_; }
  const std::vector<std::uint32_t>& rows() const { return rows_; }

  // Position in `rows()` of the first row at or after `row`.
  std::size_t row_position(std::uint32_t row) const {
    return static_cast<std::size_t>(std::lower_bound(rows_.begin(), rows_.end(), row) - rows_.begin());
  }

  // Index in `cells()` of the first cell of the row at `position` whose column is at or after `col`, and the end of
  // that row's run.
  std::uint32_t first_in_row(std::size_t position, std::uint32_t col) const {
    const auto begin = cells_.begin() + static_cast<std::ptrdiff_t>(row_begin_[position]);
    const auto end = cells_.begin() + static_cast<std::ptrdiff_t>(row_begin_[position + 1U]);
    return static_cast<std::uint32_t>(
        std::lower_bound(begin, end, col, [](const FormulaCell& c, std::uint32_t at) { return c.col < at; }) -
        cells_.begin());
  }
  std::uint32_t row_end(std::size_t position) const { return row_begin_[position + 1U]; }

  // Index in `cells()` of the formula cell right of cell `i`, or directly below it; `kNoCell` when there is none.
  std::uint32_t right(std::uint32_t i) const {
    return i + 1U < cells_.size() && cells_[i + 1U].row == cells_[i].row && cells_[i + 1U].col == cells_[i].col + 1U
               ? i + 1U
               : kNoCell;
  }
  std::uint32_t below(std::uint32_t i) const { return below_[i]; }

 private:
  std::vector<FormulaCell> cells_;
  std::vector<std::uint32_t> rows_;
  std::vector<std::uint32_t> row_begin_;
  std::vector<std::uint32_t> below_;
};

// Shrinks each declared group's `ref` to its members' bounding box and drops a group with none left. A group whose
// members also sit in another group's `ref` keeps its stored `ref`, and once the walk has visited rows and cells
// beyond twice the formula cells plus `kSharedRevisitSlack` the remaining groups keep theirs, so overlapping groups
// cost a linear walk.
void ShrinkDeclaredGroups(Sheet& sheet, const FormulaGrid& grid) {
  const std::vector<FormulaCell>& cells = grid.cells();
  std::vector<SharedFormulaGroup>& groups = sheet.mutable_shared_formula_groups();
  std::vector<std::uint32_t> owner(cells.size(), kNoCell);
  std::vector<MergeRange> boxes(groups.size());
  std::vector<bool> members(groups.size());
  std::vector<bool> overlaps(groups.size());
  std::size_t walked = 0;
  std::size_t visited = 0;
  for (; walked < groups.size() && visited <= 2U * cells.size() + kSharedRevisitSlack; ++walked) {
    const MergeRange& ref = groups[walked].ref;
    MergeRange& box = boxes[walked];
    for (std::size_t p = grid.row_position(ref.first_row); p < grid.rows().size() && grid.rows()[p] <= ref.last_row;
         ++p) {
      ++visited;
      const std::uint32_t end = grid.row_end(p);
      for (std::uint32_t i = grid.first_in_row(p, ref.first_col); i < end && cells[i].col <= ref.last_col; ++i) {
        ++visited;
        const FormulaCell& at = cells[i];
        if (!at.cell->shared_formula_member) {
          continue;
        }
        std::uint32_t& first = owner[i];
        if (first == kNoCell) {
          first = static_cast<std::uint32_t>(walked);
        } else if (first != walked) {
          overlaps[first] = true;
          overlaps[walked] = true;
        }
        if (!members[walked]) {
          box = MergeRange{at.row, at.col, at.row, at.col};
          members[walked] = true;
          continue;
        }
        box.first_row = at.row < box.first_row ? at.row : box.first_row;
        box.first_col = at.col < box.first_col ? at.col : box.first_col;
        box.last_row = at.row > box.last_row ? at.row : box.last_row;
        box.last_col = at.col > box.last_col ? at.col : box.last_col;
      }
    }
  }
  std::size_t kept = 0;
  for (std::size_t g = 0; g < groups.size(); ++g) {
    if (g < walked && !members[g]) {
      continue;
    }
    groups[kept++] = SharedFormulaGroup{g < walked && !overlaps[g] ? boxes[g] : groups[g].ref};
  }
  groups.resize(kept);
}

}  // namespace

bool excel_groups_formula(const parser::AstNode& root, std::string_view formula_text, SharedGroupSource source) {
  if (unshared_reference(root, SharedGroupSite::kFormation)) {
    return false;
  }
  const std::string_view body = strip_formula_prefix(formula_text);
  const bool leading_space = !body.empty() && (body.front() == ' ' || body.front() == '\n' || body.front() == '\r');
  if (!LoneUngroupedToken(root, leading_space)) {
    return true;
  }
  return source == SharedGroupSource::kCalculatedColumnFill && root.kind() == parser::NodeKind::Call &&
         parser::is_volatile_function_name(root.as_call_name());
}

Expected<void, Error> regroup_loaded_shared_formulas(Sheet& sheet) {
  if (!sheet.has_formula_cells() && sheet.shared_formula_groups().empty()) {
    return Expected<void, Error>::Ok();
  }
  // The cell list doubles as it fills; four lists of one word per cell stand beside it.
  const std::uint64_t formulas = sheet.formula_cell_count();
  RETURN_IF_ERROR(check_heap({formulas * 2U * sizeof(FormulaCell), formulas * 2U * sizeof(std::uint32_t),
                              formulas * (sizeof(std::uint32_t) + sizeof(std::size_t))}));
  const FormulaGrid grid(sheet);
  const std::vector<FormulaCell>& cells = grid.cells();
  if (!sheet.shared_formula_groups().empty()) {
    ShrinkDeclaredGroups(sheet, grid);
  }

  // The free cells: sharable formula cells outside every declared group. Any other cell is taken from the start.
  std::vector<bool> taken(cells.size(), true);
  std::size_t free_cells = 0;
  for (std::size_t i = 0; i < cells.size(); ++i) {
    const FormulaCell& at = cells[i];
    if (!at.cell->shared_formula_member && sharable_formula_cell(sheet, at.row, at.col, at.cell)) {
      taken[i] = false;
      ++free_cells;
    }
  }
  if (free_cells < kOpenGroupCells) {
    return Expected<void, Error>::Ok();
  }

  // One shift key per free cell, in one pool; a cell whose key is not modelled is taken. A text equal to the one
  // before it reuses that one's template.
  parser::Tokenizer tokenizer{std::string_view()};
  ShiftTemplate tmpl;
  std::string_view tmpl_text;
  bool tmpl_built = false;
  bool tmpl_ok = false;
  std::string key;
  std::string pool;
  std::vector<std::uint32_t> key_begin(cells.size() + 1U);
  std::vector<std::size_t> key_hash(cells.size());
  for (std::size_t i = 0; i < cells.size(); ++i) {
    key_begin[i] = static_cast<std::uint32_t>(pool.size());
    if (taken[i]) {
      continue;
    }
    const FormulaCell& at = cells[i];
    if (!tmpl_built || at.cell->formula_text != tmpl_text) {
      tmpl_ok = BuildShiftTemplate(tokenizer, at.cell->formula_text, tmpl);
      tmpl_text = at.cell->formula_text;
      tmpl_built = true;
    }
    if (!tmpl_ok) {
      taken[i] = true;
      continue;
    }
    RenderKey(tmpl, at.row, at.col, key);
    key_hash[i] = std::hash<std::string_view>{}(key);
    if (pool.size() + key.size() > pool.capacity()) {
      RETURN_IF_ERROR(check_heap({std::uint64_t{2U} * pool.capacity() + key.size()}));
    }
    pool.append(key);
  }
  key_begin[cells.size()] = static_cast<std::uint32_t>(pool.size());
  const auto same_key = [&](std::uint32_t lhs, std::uint32_t rhs) {
    const std::size_t size = key_begin[lhs + 1U] - key_begin[lhs];
    return key_hash[lhs] == key_hash[rhs] && size == key_begin[rhs + 1U] - key_begin[rhs] &&
           std::memcmp(pool.data() + key_begin[lhs], pool.data() + key_begin[rhs], size) == 0;
  };
  // Whether cell `at` is a free cell not yet cut with the key of `first`.
  const auto joins = [&](std::uint32_t first, std::uint32_t at) {
    return at != kNoCell && !taken[at] && same_key(first, at);
  };

  // Whether Excel shares a group with the formula `text`, parsed once per run of groups with one text.
  Arena arena;
  std::string_view shares_text;
  bool shares_known = false;
  bool shares = false;
  const auto excel_shares = [&](std::string_view text) {
    if (!shares_known || text != shares_text) {
      arena.reset();
      const std::string_view body = strip_formula_prefix(text);
      const parser::AstNode* root = body.empty() ? nullptr : parser::parse_strict(body, arena);
      shares = root != nullptr && excel_groups_formula(*root, text, SharedGroupSource::kOpen);
      shares_text = text;
      shares_known = true;
    }
    return shares;
  };

  std::vector<SharedFormulaGroup>& groups = sheet.mutable_shared_formula_groups();
  for (std::uint32_t i = 0; i < cells.size(); ++i) {
    if (taken[i]) {
      continue;
    }
    // Right along the row, then down while the whole width below joins.
    std::uint32_t width = 1;
    for (std::uint32_t at = grid.right(i); joins(i, at); at = grid.right(at)) {
      ++width;
    }
    std::uint32_t height = 1;
    for (std::uint32_t row_start = i;; ++height) {
      const std::uint32_t next = grid.below(row_start);
      bool grows = joins(i, next);
      for (std::uint32_t k = 1, at = next; grows && k < width; ++k) {
        at = grid.right(at);
        grows = joins(i, at);
      }
      if (!grows) {
        break;
      }
      row_start = next;
    }
    const std::uint64_t area = static_cast<std::uint64_t>(height) * width;
    const bool grouped = area >= kOpenGroupCells && excel_shares(cells[i].cell->formula_text);
    if (grouped) {
      groups.push_back(SharedFormulaGroup{
          MergeRange{cells[i].row, cells[i].col, cells[i].row + height - 1U, cells[i].col + width - 1U}});
    }
    for (std::uint32_t r = 0, row_start = i; r < height; ++r, row_start = grid.below(row_start)) {
      for (std::uint32_t k = 0, at = row_start; k < width; ++k, at = grid.right(at)) {
        taken[at] = true;
        if (grouped) {
          sheet.set_cell_shared_formula_member(cells[at].row, cells[at].col);
        }
      }
    }
  }
  return Expected<void, Error>::Ok();
}

}  // namespace io
}  // namespace formulon
