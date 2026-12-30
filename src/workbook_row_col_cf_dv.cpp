//
// Conditional-format and data-validation re-adjustment for a row or column
// edit: each rule's ranges and formulas are cut into the pieces the edit
// leaves, re-expressed at their new anchors, and merged back where Excel
// keeps them one rule.

#include "workbook_row_col_cf_dv.h"

#include <algorithm>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <functional>
#include <iterator>
#include <limits>
#include <map>
#include <memory>
#include <optional>
#include <set>
#include <string>
#include <string_view>
#include <tuple>
#include <utility>
#include <vector>

#include "io/cf_overlay.h"
#include "io/xlsb/cf_records.h"
#include "parser/ast.h"
#include "parser/ast_format.h"
#include "parser/parser.h"
#include "parser/ref_transforms.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "utils/arena.h"
#include "utils/formula_text.h"
#include "utils/index_sort.h"
#include "workbook.h"

namespace formulon {

namespace {

// One of a rule's formulas, parsed once; a re-adjusted text keeps the written
// spelling while no reference in it moves.
struct CfFormula {
  std::string_view written;  // the rule's own text, which outlives the parse
  bool equals = false;
  const parser::AstNode* root = nullptr;
};

// `texts` parsed into `arena`; nothing when one does not parse.
std::optional<std::vector<CfFormula>> piece_formulas(const std::vector<std::string_view>& texts, Arena& arena) {
  std::vector<CfFormula> out;
  for (const std::string_view text : texts) {
    CfFormula formula;
    formula.written = text;
    const std::string_view body = strip_formula_prefix(formula.written);
    formula.equals = body.size() != formula.written.size();
    formula.root = body.empty() ? nullptr : parser::parse_strict(body, arena);
    if (formula.root == nullptr) {
      return std::nullopt;
    }
    out.push_back(formula);
  }
  return out;
}

// The text of `tree`, a re-adjustment of `formula`: its spelling while nothing moved.
std::string cf_formula_text(const CfFormula& formula, const parser::AstNode* tree) {
  if (tree == formula.root) {
    return std::string(formula.written);
  }
  std::string text = formula.equals ? "=" : "";
  text += parser::format_formula(*tree);
  return text;
}

// Conditional formats and validations under a whole-line insert or delete, as Excel saves them: each range of a rule
// or validation is dropped, kept, re-expressed, or cut into pieces re-created as new rules or validations. Re-created
// rules take the next free priorities above the book's highest and join an equal rule from the same source.
// Not covered, kept as before: a band edit, a rule of another type or with x14 data, names, other-sheet, whole-line or
// structured references, a range over the whole edit axis.

// One part of a reference corner: a line when absolute, else an offset from the cell the rule is read at.
struct CfRefPart {
  bool absolute = false;
  std::int64_t value = 0;
};

// A reference of a rule's formula, free of the cell it is read at. A reference whose target the edit deletes is
// written #REF!; in a cut piece that changes the formula, in a kept range it does not.
struct CfRef {
  CfRefPart part[2][2];  // per corner: the row, then the column
  bool area = false;
  bool deleted = false;  // written #REF! and compared as such
  bool lost = false;     // written #REF!, the formula still counting as unchanged
};

using CfShape = std::vector<CfRef>;     // one formula's references in written order
using CfShapes = std::vector<CfShape>;  // a rule list's formulas in order

// The line `p` stands for when read at line `base`.
std::int64_t cf_part_at(const CfRefPart& p, std::int64_t base) noexcept {
  return p.absolute ? p.value : base + p.value;
}

// Which kinds of part a reference has.
struct CfPartKinds {
  bool any_absolute = false;
  bool any_relative = false;
};

CfPartKinds cf_part_kinds(const CfRef& ref) noexcept {
  CfPartKinds out;
  for (int k = 0; k < 2; ++k) {
    for (int x = 0; x < 2; ++x) {
      (ref.part[k][x].absolute ? out.any_absolute : out.any_relative) = true;
    }
  }
  return out;
}

// A total order on rule lists' references, zero exactly when they are the same form (`lost` is not compared).
int cf_shapes_compare(const CfShapes& a, const CfShapes& b) noexcept {
  const auto three_way = [](auto x, auto y) { return x < y ? -1 : y < x ? 1 : 0; };
  if (const int c = three_way(a.size(), b.size())) {
    return c;
  }
  for (std::size_t i = 0; i < a.size(); ++i) {
    if (const int c = three_way(a[i].size(), b[i].size())) {
      return c;
    }
    for (std::size_t j = 0; j < a[i].size(); ++j) {
      const CfRef& x = a[i][j];
      const CfRef& y = b[i][j];
      for (int k = 0; k < 2; ++k) {
        for (int p = 0; p < 2; ++p) {
          if (const int c = three_way(x.part[k][p].absolute, y.part[k][p].absolute)) {
            return c;
          }
          if (const int c = three_way(x.part[k][p].value, y.part[k][p].value)) {
            return c;
          }
        }
      }
      if (const int c = three_way(x.area, y.area)) {
        return c;
      }
      if (const int c = three_way(x.deleted, y.deleted)) {
        return c;
      }
    }
  }
  return 0;
}
using CfSpan = std::pair<std::int64_t, std::int64_t>;
using CfGroup = std::vector<cf::CFCellRange>;

// The edit axis, also the index of a reference part's row (0) and column (1) end.
constexpr int kRowAxis = 0;
constexpr int kColAxis = 1;

// A whole-line edit in lines along its axis.
struct CfLineEdit {
  bool del = false;
  int axis = kRowAxis;
  std::int64_t lo = 0;
  std::int64_t hi = 0;
  std::int64_t n = 0;
  std::int64_t last = 0;        // the sheet's last line along the axis
  std::int64_t cross_last = 0;  // and across it
  std::int64_t moving = 0;      // the first line that moves
  std::int64_t shift = 0;
  // Whether a range over the sheet's last line keeps covering it: any range under a delete.
  bool keeps_last_line = false;
};

CfLineEdit cf_line_edit(const StructuralEdit& edit) {
  CfLineEdit e;
  e.del = edit.is_delete;
  e.axis = edit.row_axis ? kRowAxis : kColAxis;
  e.lo = edit.index;
  e.n = edit.count;
  e.hi = e.lo + e.n - 1;
  e.last = static_cast<std::int64_t>(edit.row_axis ? Sheet::kMaxRows : Sheet::kMaxCols) - 1;
  e.cross_last = static_cast<std::int64_t>(edit.row_axis ? Sheet::kMaxCols : Sheet::kMaxRows) - 1;
  e.moving = e.del ? e.hi + 1 : e.lo;
  e.shift = e.del ? -e.n : e.n;
  e.keeps_last_line = e.del;
  return e;
}

// Lines `[a, b]` after the edit: shortened by a delete, grown by an insert inside them, cut at the sheet's last line;
// nothing when deleted whole or pushed off the sheet entirely.
std::optional<CfSpan> cf_span_after(std::int64_t a, std::int64_t b, const CfLineEdit& e) {
  if (b < e.lo) {
    return CfSpan{a, b};
  }
  if (e.del) {
    if (a > e.hi) {
      return CfSpan{a - e.n, b - e.n};
    }
    if (e.lo <= a && b <= e.hi) {
      return std::nullopt;
    }
    return CfSpan{a < e.lo ? a : e.lo, b > e.hi ? b - e.n : e.lo - 1};
  }
  if (a >= e.lo) {
    return a + e.n <= e.last ? std::optional<CfSpan>(CfSpan{a + e.n, std::min(b + e.n, e.last)}) : std::nullopt;
  }
  return CfSpan{a, std::min(b + e.n, e.last)};
}

CfSpan cf_along(const cf::CFCellRange& t, int axis) {
  return axis == kRowAxis ? CfSpan{t.first.row, t.last.row} : CfSpan{t.first.col, t.last.col};
}

cf::CFCellRange cf_with_along(cf::CFCellRange t, int axis, std::int64_t a, std::int64_t b) {
  (axis == kRowAxis ? t.first.row : t.first.col) = static_cast<std::uint32_t>(a);
  (axis == kRowAxis ? t.last.row : t.last.col) = static_cast<std::uint32_t>(b);
  return t;
}

std::optional<cf::CFCellRange> cf_range_after(const cf::CFCellRange& t, const CfLineEdit& e) {
  const CfSpan s = cf_along(t, e.axis);
  const std::optional<CfSpan> out = cf_span_after(s.first, s.second, e);
  if (!out.has_value()) {
    return std::nullopt;
  }
  return cf_with_along(t, e.axis, out->first, e.keeps_last_line && s.second == e.last ? e.last : out->second);
}

// A range ending right above an insert grows over the inserted lines.
cf::CFCellRange cf_grown_over_insert(const cf::CFCellRange& t, const CfLineEdit& e) {
  const CfSpan s = cf_along(t, e.axis);
  if (e.del || s.second + 1 != e.lo) {
    return t;
  }
  return cf_with_along(t, e.axis, s.first, std::min(s.second + e.n, e.last));
}

// A rule's references as written at `anchor`, in the order the formula walk meets them; whether every one is a plain
// reference to this sheet.
class CfShapeScan final : public parser::RefTransform {
 public:
  explicit CfShapeScan(CellAddress anchor) noexcept : anchor_(anchor) {}

  std::optional<parser::Reference> apply(const parser::Reference& ref) const override {
    if (plain(ref)) {
      CfRef out;
      out.part[0][0] = part(ref.row_abs, ref.row, anchor_.row);
      out.part[0][1] = part(ref.col_abs, ref.col, anchor_.col);
      out.part[1][0] = out.part[0][0];
      out.part[1][1] = out.part[0][1];
      shape_.push_back(out);
    }
    return ref;
  }
  std::optional<std::pair<parser::Reference, parser::Reference>> apply_range(
      const parser::Reference& lhs, const parser::Reference& rhs) const override {
    if (plain(lhs) && plain(rhs)) {
      CfRef out;
      out.area = true;
      out.part[0][0] = part(lhs.row_abs, lhs.row, anchor_.row);
      out.part[0][1] = part(lhs.col_abs, lhs.col, anchor_.col);
      out.part[1][0] = part(rhs.row_abs, rhs.row, anchor_.row);
      out.part[1][1] = part(rhs.col_abs, rhs.col, anchor_.col);
      shape_.push_back(out);
    }
    return std::make_pair(lhs, rhs);
  }
  std::optional<Ref3DSheetSpan> apply_ref3d_span(std::string_view begin, std::string_view end) const override {
    covered_ = false;
    return Ref3DSheetSpan{begin, end};
  }
  std::optional<parser::StructuredRefTarget> apply_structured_ref(std::string_view table,
                                                                  std::string_view /*column*/) const override {
    covered_ = false;
    return parser::StructuredRefTarget{table, {}};
  }
  const parser::AstNode* apply_external_ref(const parser::AstNode& node, Arena& /*arena*/) const override {
    covered_ = false;
    return &node;
  }
  std::optional<NameRespell> apply_name(std::string_view /*sheet*/, std::string_view /*name*/) const override {
    covered_ = false;
    return std::nullopt;
  }

  bool covered() const noexcept { return covered_; }
  CfShape take() { return std::move(shape_); }

 private:
  bool plain(const parser::Reference& ref) const noexcept {
    if (!ref.sheet.empty() || ref.is_full_col || ref.is_full_row) {
      covered_ = false;
    }
    return covered_;
  }
  static CfRefPart part(bool absolute, std::uint32_t at, std::uint32_t anchor) noexcept {
    return CfRefPart{absolute, absolute ? std::int64_t{at} : std::int64_t{at} - std::int64_t{anchor}};
  }

  CellAddress anchor_;
  mutable bool covered_ = true;
  mutable CfShape shape_;
};

// Writes a rule's references read at `at`, in the order the scan met them; a deleted target or one off the sheet is
// written #REF!.
class CfShapeWrite final : public parser::RefTransform {
 public:
  CfShapeWrite(const CfShape& shape, CellAddress at, const CfLineEdit& e) noexcept : shape_(shape), at_(at), e_(e) {}

  std::optional<parser::Reference> apply(const parser::Reference& ref) const override {
    const CfRef* r = next();
    if (r == nullptr) {
      return ref;
    }
    parser::Reference out = ref;
    return place(out, *r, 0) ? std::optional<parser::Reference>(out) : std::nullopt;
  }
  std::optional<std::pair<parser::Reference, parser::Reference>> apply_range(
      const parser::Reference& lhs, const parser::Reference& rhs) const override {
    const CfRef* r = next();
    if (r == nullptr) {
      return std::make_pair(lhs, rhs);
    }
    std::pair<parser::Reference, parser::Reference> out{lhs, rhs};
    if (!place(out.first, *r, 0) || !place(out.second, *r, 1)) {
      return std::nullopt;
    }
    return out;
  }

 private:
  const CfRef* next() const noexcept { return index_ < shape_.size() ? &shape_[index_++] : nullptr; }
  bool place(parser::Reference& out, const CfRef& r, int corner) const noexcept {
    if (r.deleted || r.lost) {
      return false;
    }
    const CfRefPart& row = r.part[corner][0];
    const CfRefPart& col = r.part[corner][1];
    const std::int64_t rows_last = e_.axis == kRowAxis ? e_.last : e_.cross_last;
    const std::int64_t cols_last = e_.axis == kRowAxis ? e_.cross_last : e_.last;
    const std::int64_t row_at = cf_part_at(row, at_.row);
    const std::int64_t col_at = cf_part_at(col, at_.col);
    if (row_at < 0 || row_at > rows_last || col_at < 0 || col_at > cols_last) {
      return false;
    }
    out.row = static_cast<std::uint32_t>(row_at);
    out.col = static_cast<std::uint32_t>(col_at);
    return true;
  }

  const CfShape& shape_;
  CellAddress at_;
  const CfLineEdit& e_;
  mutable std::size_t index_ = 0;
};

// `shapes` read at cell `from` before the edit, their targets moved through it, read again at `to` after it. A target
// the edit deletes is marked deleted when `deleted_changes`, else lost.
CfShapes cf_reexpressed(const CfShapes& shapes, CellAddress from, CellAddress to, const CfLineEdit& e,
                        bool deleted_changes) {
  const std::int64_t from_at[2] = {from.row, from.col};
  const std::int64_t to_at[2] = {to.row, to.col};
  const int ax = e.axis;
  CfShapes out = shapes;
  for (CfShape& shape : out) {
    for (CfRef& ref : shape) {
      if (ref.deleted) {
        continue;
      }
      std::int64_t target[2][2];
      for (int k = 0; k < 2; ++k) {
        for (int x = 0; x < 2; ++x) {
          target[k][x] = cf_part_at(ref.part[k][x], from_at[x]);
        }
      }
      std::optional<CfSpan> moved;
      const std::int64_t a = target[0][ax];
      const std::int64_t b = ref.area ? target[1][ax] : a;
      if (const std::optional<CfSpan> s = cf_span_after(std::min(a, b), std::max(a, b), e)) {
        moved = a <= b ? *s : CfSpan{s->second, s->first};
      }
      if (!moved.has_value()) {
        if (deleted_changes) {
          ref = CfRef{};
          ref.deleted = true;
        } else {
          ref.lost = true;
        }
        continue;
      }
      target[0][ax] = moved->first;
      target[1][ax] = moved->second;
      for (int k = 0; k < 2; ++k) {
        for (int x = 0; x < 2; ++x) {
          CfRefPart& p = ref.part[k][x];
          p.value = p.absolute ? target[k][x] : target[k][x] - to_at[x];
        }
      }
    }
  }
  return out;
}

// Marks in `into` the references `from` lost.
void cf_take_lost(CfShapes& into, const CfShapes& from) {
  for (std::size_t i = 0; i < into.size() && i < from.size(); ++i) {
    for (std::size_t j = 0; j < into[i].size() && j < from[i].size(); ++j) {
      into[i][j].lost = into[i][j].lost || from[i][j].lost;
    }
  }
}

// What a rule's references reach from one of its ranges, along the edit axis: an end relative along it spreads over
// the range.
struct CfReach {
  int count = 0;
  bool relative_along_offset = false;  // one not on the cell's own line
  std::optional<CfSpan> relative;      // the lines reached by references with a relative part
  std::optional<CfSpan> absolute;      // and by references with an absolute part
};

void cf_widen(std::optional<CfSpan>& reach, CfSpan s) {
  reach = reach.has_value() ? CfSpan{std::min(reach->first, s.first), std::max(reach->second, s.second)} : s;
}

CfReach cf_reach(const CfShapes& shapes, const cf::CFCellRange& range, const CfLineEdit& e) {
  const int ax = e.axis;
  const CfSpan own = cf_along(range, ax);
  CfReach out;
  for (const CfShape& shape : shapes) {
    for (const CfRef& ref : shape) {
      ++out.count;
      const auto [any_absolute, any_relative] = cf_part_kinds(ref);
      // A relative reference to the cell itself reaches nothing.
      if (!any_absolute && !ref.area && ref.part[0][0].value == 0 && ref.part[0][1].value == 0) {
        continue;
      }
      for (int k = 0; k < 2; ++k) {
        if (!ref.part[k][ax].absolute && ref.part[k][ax].value != 0) {
          out.relative_along_offset = true;
        }
      }
      const CfRefPart& p1 = ref.part[0][ax];
      const CfRefPart& p2 = ref.part[1][ax];
      const std::int64_t v1 = cf_part_at(p1, own.first);
      const std::int64_t v2 = cf_part_at(p2, own.second);
      const CfSpan ext{std::min(v1, v2), std::max(v1, v2)};
      if (any_relative) {
        cf_widen(out.relative, ext);
      }
      if (any_absolute) {
        cf_widen(out.absolute, ext);
      }
    }
  }
  return out;
}

// Where lines sit against the lines the edit moves: all among them, all before them, or across the first of them.
enum class CfLinePlace : std::uint8_t { kMoving, kBefore, kAcross };

CfLinePlace cf_line_place(CfSpan s, const CfLineEdit& e) {
  return s.first >= e.moving ? CfLinePlace::kMoving : s.second < e.moving ? CfLinePlace::kBefore : CfLinePlace::kAcross;
}

// Whether a reference reaches the sheet's far edge under a delete, or an insert pushes it past it.
bool cf_reach_leaves_sheet(const CfReach& reach, const CfLineEdit& e) {
  for (const std::optional<CfSpan>* r : {&reach.relative, &reach.absolute}) {
    if (r->has_value() && (e.del ? (*r)->second >= e.last : (*r)->second >= e.moving && (*r)->second + e.n > e.last)) {
      return true;
    }
  }
  return false;
}

// Whether a delete re-expresses a rule with one reference: its target starts before the deleted lines and ends past
// the first moving line, or under a column edit at it.
bool cf_single_reference_spans_delete(const CfReach& reach, const CfLineEdit& e) {
  const std::optional<CfSpan>& b = reach.absolute.has_value() ? reach.absolute : reach.relative;
  if (!b.has_value() || (e.axis == kRowAxis ? b->second <= e.moving : b->second < e.moving)) {
    return false;
  }
  return b->first < e.moving + e.shift;
}

// What the edit does to one range of a rule.
enum class CfRangeOutcome : std::uint8_t {
  kKept,         // the range moves with its lines and keeps the rule's formula unchecked
  kReexpressed,  // the rule's formula is read again at the range's first cell
  kCut,          // the range is cut into pieces re-created as new rules
};

// A range across the moving lines, or one whose references reach across them, is cut unless only an insert touches
// it; a range whose references all move with it keeps its rule; the rest is re-expressed. A range among the moving
// lines whose relative references stay among them is re-expressed rather than cut.
CfRangeOutcome cf_range_outcome(const cf::CFCellRange& range, const CfShapes& shapes, const CfLineEdit& e) {
  const CfReach reach = cf_reach(shapes, range, e);
  const CfSpan own_lines = cf_along(range, e.axis);
  const CfLinePlace own = cf_line_place(own_lines, e);
  // A delete counts a reach before the moving lines that touches the deleted lines or the first moving one as across.
  const auto place_of = [&](const std::optional<CfSpan>& r, CfLinePlace none) {
    if (!r.has_value()) {
      return none;
    }
    const CfLinePlace p = cf_line_place(*r, e);
    return e.del && p == CfLinePlace::kBefore && r->first <= e.hi + 1 && r->second >= e.lo ? CfLinePlace::kAcross : p;
  };
  CfRangeOutcome out;
  if (own == CfLinePlace::kAcross) {
    out = reach.relative_along_offset || e.del ? CfRangeOutcome::kCut : CfRangeOutcome::kReexpressed;
  } else if (cf_reach_leaves_sheet(reach, e)) {
    out = CfRangeOutcome::kCut;
  } else {
    const CfLinePlace relative = place_of(reach.relative, own);
    const CfLinePlace absolute = place_of(reach.absolute, CfLinePlace::kBefore);
    if (relative == CfLinePlace::kAcross || absolute == CfLinePlace::kAcross) {
      if (reach.relative_along_offset && own_lines.first != own_lines.second) {
        out = CfRangeOutcome::kCut;
      } else if (!e.del || (reach.count == 1 && cf_single_reference_spans_delete(reach, e))) {
        out = CfRangeOutcome::kReexpressed;
      } else {
        out = CfRangeOutcome::kCut;
      }
    } else {
      out = absolute == CfLinePlace::kBefore && relative == own ? CfRangeOutcome::kKept : CfRangeOutcome::kReexpressed;
    }
  }
  if (out == CfRangeOutcome::kCut && own == CfLinePlace::kMoving &&
      !(reach.relative.has_value() && reach.relative->second >= e.moving)) {
    out = CfRangeOutcome::kReexpressed;
  }
  return out;
}

// The part of `group` before line `at`, and the part from it on.
std::pair<CfGroup, CfGroup> cf_cut_at(const CfGroup& group, std::int64_t at, int axis) {
  std::pair<CfGroup, CfGroup> out;
  for (const cf::CFCellRange& t : group) {
    const CfSpan s = cf_along(t, axis);
    if (s.second < at) {
      out.first.push_back(t);
    } else if (s.first >= at) {
      out.second.push_back(t);
    } else {
      out.first.push_back(cf_with_along(t, axis, s.first, at - 1));
      out.second.push_back(cf_with_along(t, axis, at, s.second));
    }
  }
  return out;
}

// The lines of `range` whose whole target under `ref` lies in `[lo, hi]`.
std::optional<CfSpan> cf_lines_targeting(const CfRef& ref, const cf::CFCellRange& range, int axis, CfSpan within) {
  const CfSpan own = cf_along(range, axis);
  const CfRefPart& p1 = ref.part[0][axis];
  const CfRefPart& p2 = ref.part[1][axis];
  std::int64_t a = own.first;
  std::int64_t b = own.second;
  if (p1.absolute) {
    if (p1.value < within.first) {
      return std::nullopt;
    }
  } else {
    a = std::max(a, within.first - p1.value);
  }
  if (p2.absolute) {
    if (p2.value > within.second) {
      return std::nullopt;
    }
  } else {
    b = std::min(b, within.second - p2.value);
  }
  return a <= b ? std::optional<CfSpan>(CfSpan{a, b}) : std::nullopt;
}

// `group` without lines `lines`.
CfGroup cf_without_lines(const CfGroup& group, CfSpan lines, int axis) {
  CfGroup out;
  for (const cf::CFCellRange& t : group) {
    const CfSpan s = cf_along(t, axis);
    if (s.second < lines.first || s.first > lines.second) {
      out.push_back(t);
      continue;
    }
    if (s.first < lines.first) {
      out.push_back(cf_with_along(t, axis, s.first, lines.first - 1));
    }
    if (s.second > lines.second) {
      out.push_back(cf_with_along(t, axis, lines.second + 1, s.second));
    }
  }
  return out;
}

// Moves lines `lines` of group `index` into a new group after the others; false when they are none or all of it.
bool cf_split_off(std::vector<CfGroup>& groups, std::size_t index, CfSpan lines, int axis) {
  CfGroup inside;
  for (const cf::CFCellRange& t : groups[index]) {
    const CfSpan s = cf_along(t, axis);
    const std::int64_t lo = std::max(s.first, lines.first);
    const std::int64_t hi = std::min(s.second, lines.second);
    if (lo <= hi) {
      inside.push_back(cf_with_along(t, axis, lo, hi));
    }
  }
  CfGroup rest = cf_without_lines(groups[index], lines, axis);
  if (inside.empty() || rest.empty()) {
    return false;
  }
  groups[index] = std::move(rest);
  groups.push_back(std::move(inside));
  return true;
}

// Cuts each group further by where `ref` lands: the cells whose whole target lies among the moving lines become a
// new group, and under a delete so do the cells whose whole target needs a deleted line or the lines the moving ones
// fill. A single cell, a fully absolute reference and a reference to a column left of the cell are not cut per
// reference; such a rule is cut at the edit line only.
void cf_cut_by_reference(std::vector<CfGroup>& groups, CfRef ref, const CfLineEdit& e) {
  const int ax = e.axis;
  const int xa = 1 - ax;
  if (!cf_part_kinds(ref).any_relative) {
    return;
  }
  // Excel does not cut a rule where a reference to a column left of its cell crosses the edit; such a reference never
  // reaches the moved lines.
  for (int k = 0; k < 2; ++k) {
    CfRefPart& c = ref.part[k][1];
    if (!c.absolute && c.value < 0) {
      c.value += Sheet::kMaxCols;
    }
  }
  const std::int64_t filled_last = e.last + (e.del ? e.shift : 0);
  const std::size_t count = groups.size();
  for (std::size_t gi = 0; gi < count; ++gi) {
    const CfGroup snapshot = groups[gi];
    for (const cf::CFCellRange& t : snapshot) {
      if (t.first == t.last) {
        continue;
      }
      const CfSpan s = cf_along(t, ax);
      const CfRefPart& p1 = ref.part[0][ax];
      const CfRefPart& p2 = ref.part[1][ax];
      const CfSpan target{cf_part_at(p1, s.first), cf_part_at(p2, s.second)};
      if (target.first > target.second) {
        continue;
      }
      const CfSpan cs = cf_along(t, xa);
      const CfRefPart& q1 = ref.part[0][xa];
      const CfRefPart& q2 = ref.part[1][xa];
      const CfSpan cross{cf_part_at(q1, cs.first), cf_part_at(q2, cs.second)};
      if (cross.first > e.cross_last || cross.second < 0) {
        continue;
      }
      std::optional<CfSpan> in_moving;
      if (target.second >= e.moving && target.first <= e.last) {
        in_moving = CfSpan{std::max(target.first, e.moving), std::min(target.second, e.last)};
      }
      if (in_moving == target) {
        continue;
      }
      if (std::find(groups[gi].begin(), groups[gi].end(), t) == groups[gi].end()) {
        continue;
      }
      if (in_moving.has_value()) {
        const std::optional<CfSpan> lines = cf_lines_targeting(ref, t, ax, *in_moving);
        if (lines.has_value() && !cf_split_off(groups, gi, *lines, ax)) {
          continue;
        }
      }
      if (!e.del || target.second < e.lo || target.first > filled_last) {
        continue;
      }
      const CfSpan in_filled{std::max(target.first, e.lo), std::min(target.second, filled_last)};
      std::optional<CfSpan> both;
      if (in_moving.has_value()) {
        const CfSpan i{std::max(in_moving->first, in_filled.first), std::min(in_moving->second, in_filled.second)};
        if (i.first <= i.second) {
          both = i;
        }
      }
      if (both == in_filled) {
        continue;
      }
      const std::optional<CfSpan> band = cf_lines_targeting(ref, t, ax, in_filled);
      if (!band.has_value()) {
        continue;
      }
      CfGroup rest = cf_without_lines(groups[gi], *band, ax);
      if (rest.empty()) {
        continue;
      }
      CfGroup fresh{cf_with_along(t, ax, std::max(s.first, band->first), std::min(s.second, band->second))};
      if (both.has_value()) {
        if (const std::optional<CfSpan> lines = cf_lines_targeting(ref, t, ax, *both)) {
          fresh = cf_without_lines(fresh, *lines, ax);
        }
      }
      if (fresh.empty()) {
        continue;
      }
      groups[gi] = std::move(rest);
      groups.push_back(std::move(fresh));
    }
  }
}

// The pieces a cut range becomes, each with the rule's formula read at its first cell: cut where the lines start
// moving, under a delete also at the deleted lines, then per reference by where its target lands.
std::vector<std::pair<CfGroup, CfShapes>> cf_cut_pieces(const cf::CFCellRange& range, const CfShapes& shapes,
                                                        const CfLineEdit& e) {
  std::vector<CfGroup> groups;
  {
    std::pair<CfGroup, CfGroup> cut = cf_cut_at(CfGroup{range}, e.moving, e.axis);
    for (CfGroup* g : {&cut.first, &cut.second}) {
      if (!g->empty()) {
        groups.push_back(std::move(*g));
      }
    }
  }
  if (e.del) {
    std::vector<CfGroup> kept;
    std::vector<CfGroup> appended;
    for (const CfGroup& g : groups) {
      std::pair<CfGroup, CfGroup> cut = cf_cut_at(g, e.lo, e.axis);
      if (!cut.first.empty() && !cut.second.empty()) {
        kept.push_back(std::move(cut.first));
        appended.push_back(std::move(cut.second));
      } else {
        kept.push_back(cut.first.empty() ? std::move(cut.second) : std::move(cut.first));
      }
    }
    groups = std::move(kept);
    std::move(appended.begin(), appended.end(), std::back_inserter(groups));
  }
  for (const CfShape& shape : shapes) {
    for (const CfRef& ref : shape) {
      cf_cut_by_reference(groups, ref, e);
    }
  }
  std::vector<std::pair<CfGroup, CfShapes>> out;
  for (const CfGroup& g : groups) {
    CfGroup ranges;
    std::optional<CellAddress> from;
    std::optional<CellAddress> to;
    for (const cf::CFCellRange& t : g) {
      if (const std::optional<cf::CFCellRange> after = cf_range_after(t, e)) {
        if (!from.has_value()) {
          from = t.first;
          to = after->first;
        }
        ranges.push_back(cf_grown_over_insert(*after, e));
      }
    }
    if (!ranges.empty()) {
      out.emplace_back(std::move(ranges), cf_reexpressed(shapes, *from, *to, e, true));
    }
  }
  return out;
}

// Whether any two of `ranges` could merge below: one span shared with the other overlapping or touching, or two that
// overlap at all, which covers one holding the other.
bool cf_any_neighbours(const std::vector<cf::CFCellRange>& ranges) {
  const std::uint32_t n = static_cast<std::uint32_t>(ranges.size());
  if (n < 2U) {
    return false;
  }
  for (const cf::CFCellRange& r : ranges) {
    if (r.first.row > r.last.row || r.first.col > r.last.col) {
      return true;
    }
  }
  // Ranges sharing a span across `ax`, in order of their first line along it, touch when one starts by the
  // furthest last line before it plus one.
  for (int ax = kRowAxis; ax <= kColAxis; ++ax) {
    const auto along = [ax](const CellAddress& c) -> std::uint32_t { return ax == kRowAxis ? c.row : c.col; };
    const auto across = [ax](const CellAddress& c) -> std::uint32_t { return ax == kRowAxis ? c.col : c.row; };
    const auto less = [&](std::uint32_t i, std::uint32_t j) {
      const cf::CFCellRange& a = ranges[i];
      const cf::CFCellRange& b = ranges[j];
      if (across(a.first) != across(b.first)) {
        return across(a.first) < across(b.first);
      }
      if (across(a.last) != across(b.last)) {
        return across(a.last) < across(b.last);
      }
      return along(a.first) < along(b.first);
    };
    std::vector<std::uint32_t> order;
    sorted_index_order(order, n, make_index_less(less));
    std::int64_t reach = 0;
    for (std::uint32_t k = 0; k < n; ++k) {
      const cf::CFCellRange& r = ranges[order[k]];
      const bool same_span = k > 0U && across(r.first) == across(ranges[order[k - 1U]].first) &&
                             across(r.last) == across(ranges[order[k - 1U]].last);
      if (same_span && std::int64_t{along(r.first)} <= reach + 1) {
        return true;
      }
      reach = same_span ? std::max(reach, std::int64_t{along(r.last)}) : std::int64_t{along(r.last)};
    }
  }
  // Two overlapping ranges: sweep down the rows, keeping the ranges still open keyed by first column.
  const auto top_less = [&](std::uint32_t i, std::uint32_t j) { return ranges[i].first.row < ranges[j].first.row; };
  const auto bottom_less = [&](std::uint32_t i, std::uint32_t j) { return ranges[i].last.row < ranges[j].last.row; };
  std::vector<std::uint32_t> by_top;
  std::vector<std::uint32_t> by_bottom;
  sorted_index_order(by_top, n, make_index_less(top_less));
  sorted_index_order(by_bottom, n, make_index_less(bottom_less));
  std::map<std::uint32_t, std::uint32_t> open;
  std::uint32_t closed = 0;
  for (const std::uint32_t i : by_top) {
    const cf::CFCellRange& r = ranges[i];
    while (closed < n && ranges[by_bottom[closed]].last.row < r.first.row) {
      open.erase(ranges[by_bottom[closed]].first.col);
      ++closed;
    }
    const auto next = open.lower_bound(r.first.col);
    if (next != open.end() && next->first <= r.last.col) {
      return true;
    }
    if (next != open.begin() && ranges[std::prev(next)->second].last.col >= r.first.col) {
      return true;
    }
    open.emplace(r.first.col, i);
  }
  return false;
}

// Merges ranges with one row span that overlap or touch across columns, with one column span that do so across rows,
// or where one holds the other, until none remain; the merged range takes the later one's place.
void cf_merge_neighbours(std::vector<cf::CFCellRange>& ranges) {
  if (!cf_any_neighbours(ranges)) {
    return;
  }
  const auto holds = [](const cf::CFCellRange& outer, const cf::CFCellRange& inner) {
    return outer.first.row <= inner.first.row && inner.last.row <= outer.last.row &&
           outer.first.col <= inner.first.col && inner.last.col <= outer.last.col;
  };
  const auto merges = [&](const cf::CFCellRange& a, const cf::CFCellRange& b) {
    const auto near = [](std::int64_t a1, std::int64_t a2, std::int64_t b1, std::int64_t b2) {
      return a1 <= b2 + 1 && a2 >= b1 - 1;
    };
    if (a.first.row == b.first.row && a.last.row == b.last.row &&
        near(a.first.col, a.last.col, b.first.col, b.last.col)) {
      return true;
    }
    if (a.first.col == b.first.col && a.last.col == b.last.col &&
        near(a.first.row, a.last.row, b.first.row, b.last.row)) {
      return true;
    }
    return holds(a, b) || holds(b, a);
  };
  // Live ranges keyed by first row, then first column. A range merging with another overlaps it grown by one line
  // each way, so a lookup scans only the keys within the largest height and width of that box.
  using Key = std::tuple<std::uint32_t, std::uint32_t, std::size_t>;
  const std::size_t n = ranges.size();
  std::set<Key> index;
  std::int64_t tall = 0;
  std::int64_t wide = 0;
  const auto add = [&](std::size_t k) {
    const cf::CFCellRange& r = ranges[k];
    index.emplace(r.first.row, r.first.col, k);
    tall = std::max(tall, std::int64_t{r.last.row} - std::int64_t{r.first.row});
    wide = std::max(wide, std::int64_t{r.last.col} - std::int64_t{r.first.col});
  };
  const auto drop = [&](std::size_t k) { index.erase(Key{ranges[k].first.row, ranges[k].first.col, k}); };
  for (std::size_t k = 0; k < n; ++k) {
    add(k);
  }
  // The last-placed live range other than `i` that merges with it, before `i` when `before`; `n` when none.
  const auto find = [&](std::size_t i, bool before) {
    const cf::CFCellRange& r = ranges[i];
    const std::int64_t r0 = std::int64_t{r.first.row} - 1 - tall;
    const std::int64_t r1 = std::int64_t{r.last.row} + 1;
    const std::int64_t c0 = std::int64_t{r.first.col} - 1 - wide;
    const std::int64_t c1 = std::int64_t{r.last.col} + 1;
    std::size_t best = n;
    auto it = index.lower_bound(Key{static_cast<std::uint32_t>(std::max<std::int64_t>(r0, 0)), 0U, 0U});
    while (it != index.end() && std::int64_t{std::get<0>(*it)} <= r1) {
      const std::uint32_t row = std::get<0>(*it);
      const std::int64_t col = std::get<1>(*it);
      const std::size_t j = std::get<2>(*it);
      if (col < c0) {
        it = index.lower_bound(Key{row, static_cast<std::uint32_t>(c0), 0U});
        continue;
      }
      if (col > c1) {
        it = index.lower_bound(Key{row + 1U, 0U, 0U});
        continue;
      }
      if (j != i && (!before || j < i) && (best == n || j > best) && merges(r, ranges[j])) {
        best = j;
      }
      ++it;
    }
    return best;
  };
  std::vector<bool> alive(n, true);
  for (std::size_t i = n; i-- > 0U;) {
    if (!alive[i]) {
      continue;
    }
    for (std::size_t j = find(i, true); j != n; j = find(i, false)) {
      const cf::CFCellRange& a = ranges[i];
      const cf::CFCellRange& b = ranges[j];
      const cf::CFCellRange grown{CellAddress{std::min(a.first.row, b.first.row), std::min(a.first.col, b.first.col)},
                                  CellAddress{std::max(a.last.row, b.last.row), std::max(a.last.col, b.last.col)}};
      drop(j);
      drop(i);
      alive[j] = false;
      ranges[i] = grown;
      add(i);
    }
  }
  std::size_t kept = 0;
  for (std::size_t k = 0; k < n; ++k) {
    if (alive[k]) {
      ranges[kept++] = ranges[k];
    }
  }
  ranges.resize(kept);
}

// A rule list after the edit: the format's own, or one re-created from it.
struct CfRuleOutcome {
  std::size_t source = 0;  // the format it comes from
  bool recreated = false;
  std::int32_t priority = 0;  // a re-created rule list's first priority
  CfShapes shapes;
  std::vector<cf::CFCellRange> ranges;
};

// A format or validation this path re-adjusts: its ranges, its formulas in order, and their references as written at
// its anchor.
struct CfTakenFormat {
  std::vector<cf::CFCellRange> sqref;
  std::unique_ptr<Arena> arena;
  std::vector<CfFormula> formulas;
  CfShapes shapes;
};

// `texts`, the formulas of an item over `sqref`, read for re-adjusting: no range spans the whole edit axis and every
// reference is a plain one to this sheet; nothing otherwise.
std::optional<CfTakenFormat> cf_taken_texts(const std::vector<cf::CFCellRange>& sqref,
                                            const std::vector<std::string_view>& texts, const CfLineEdit& e) {
  if (sqref.empty()) {
    return std::nullopt;
  }
  for (const cf::CFCellRange& range : sqref) {
    const CfSpan s = cf_along(range, e.axis);
    if (s.first == 0 && s.second == e.last) {
      return std::nullopt;
    }
  }
  CfTakenFormat out;
  out.arena = std::make_unique<Arena>();
  std::optional<std::vector<CfFormula>> formulas = piece_formulas(texts, *out.arena);
  if (!formulas.has_value()) {
    return std::nullopt;
  }
  const CellAddress anchor = cf::sqref_anchor(sqref);
  for (const CfFormula& f : *formulas) {
    CfShapeScan scan(anchor);
    if (parser::shift_refs(*f.root, *out.arena, scan) == nullptr || !scan.covered()) {
      return std::nullopt;
    }
    out.shapes.push_back(scan.take());
  }
  out.sqref = sqref;
  out.formulas = std::move(*formulas);
  return out;
}

// `format` read for re-adjusting: expression and cell-value rules with no extension data, formula1 then formula2 of
// each rule in order.
std::optional<CfTakenFormat> cf_taken_format(const cf::ConditionalFormat& format, const CfLineEdit& e) {
  if (format.rules.empty() || format.pivot_scope || format.ext_lst_raw.has_value()) {
    return std::nullopt;
  }
  std::vector<std::string_view> texts;
  for (const cf::CFRule& rule : format.rules) {
    if ((rule.type != cf::RuleType::Expression && rule.type != cf::RuleType::CellIs) || !rule.id.empty() ||
        rule.ext_lst_raw.has_value() || !rule.formula1.has_value()) {
      return std::nullopt;
    }
    for (const std::optional<std::string>* f : {&rule.formula1, &rule.formula2}) {
      if (f->has_value()) {
        texts.push_back(**f);
      }
    }
  }
  return cf_taken_texts(format.sqref, texts, e);
}

// `dv` over `sqref`, its ranges, read for re-adjusting: a validation with a formula, formula1 then formula2.
std::optional<CfTakenFormat> dv_taken(const DataValidation& dv, const std::vector<cf::CFCellRange>& sqref,
                                      const CfLineEdit& e) {
  if (dv.formula1.empty()) {
    return std::nullopt;
  }
  std::vector<std::string_view> texts{dv.formula1};
  if (!dv.formula2.empty()) {
    texts.push_back(dv.formula2);
  }
  return cf_taken_texts(sqref, texts, e);
}

// Takes the items `plan` re-adjusts out of `items`, keeping the rest in order.
template <typename T>
void take_pieced(std::vector<T>& items, const PieceEdit<T>& plan) {
  std::vector<T> rest;
  for (std::size_t i = 0; i < items.size(); ++i) {
    if (!plan.taken[i]) {
      rest.push_back(std::move(items[i]));
    }
  }
  items = std::move(rest);
}

// `floor` raised to the highest priority a modelled rule of `sheet` holds.
std::int32_t cf_highest_priority(const Sheet& sheet, std::int32_t floor) noexcept {
  for (const cf::ConditionalFormat& format : sheet.conditional_formats()) {
    for (const cf::CFRule& rule : format.rules) {
      floor = std::max(floor, rule.priority);
    }
  }
  return floor;
}

// The first of `count` consecutive priorities for re-created rules of sheet `sheet_index`: past the book's highest,
// or past the sheet's own, renumbered densely when even that would pass the int32 maximum.
std::int32_t cf_first_new_priority(Workbook& wb, std::size_t sheet_index, std::int64_t count) {
  std::int32_t highest = io::retained_cf_priority(wb, sheet_index);
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    highest = cf_highest_priority(wb.sheet(i), highest);
  }
  if (std::int64_t{highest} + count <= std::numeric_limits<std::int32_t>::max()) {
    return highest + 1;
  }
  std::vector<std::int64_t> own;
  for (const cf::ConditionalFormat& format : wb.sheet(sheet_index).conditional_formats()) {
    for (const cf::CFRule& rule : format.rules) {
      own.push_back(rule.priority);
    }
  }
  const auto unchanged = [](std::int64_t priority) { return priority; };
  const std::int64_t sheet_highest = renumber_cf_priorities(wb, sheet_index, own, unchanged, count);
  return static_cast<std::int32_t>(sheet_highest + 1);
}

// The rule lists of item `source` after the edit: its own first, then those re-created from it. The first range
// with a changed formula starts a second list, re-created after the rule's other ranges; a third formula is
// re-created on its own.
void cf_rule_outcomes(std::size_t source, const CfTakenFormat& read, const CfLineEdit& e,
                      std::vector<CfRuleOutcome>& own_rules, std::vector<CfRuleOutcome>& recreated) {
  const CfShapes& shapes = read.shapes;
  const auto recreate = [&](CfShapes s, std::vector<cf::CFCellRange> ranges) {
    CfRuleOutcome r;
    r.source = source;
    r.recreated = true;
    r.shapes = std::move(s);
    r.ranges = std::move(ranges);
    recreated.push_back(std::move(r));
  };
  // Ranges keeping the rule's formula, and the second list with the first changed formula.
  CfShapes kept_shapes = shapes;
  std::vector<cf::CFCellRange> kept;
  std::optional<CfShapes> second_shapes;
  std::vector<cf::CFCellRange> second;
  for (const cf::CFCellRange& range : read.sqref) {
    const std::optional<cf::CFCellRange> after = cf_range_after(range, e);
    if (!after.has_value()) {
      continue;
    }
    const CfRangeOutcome outcome = cf_range_outcome(range, shapes, e);
    if (outcome == CfRangeOutcome::kCut) {
      for (std::pair<CfGroup, CfShapes>& piece : cf_cut_pieces(range, shapes, e)) {
        recreate(std::move(piece.second), std::move(piece.first));
      }
      continue;
    }
    const cf::CFCellRange grown = cf_grown_over_insert(*after, e);
    if (outcome == CfRangeOutcome::kKept) {
      kept.push_back(grown);
      continue;
    }
    const CfShapes adjusted = cf_reexpressed(shapes, range.first, after->first, e, false);
    if (!second_shapes.has_value() && cf_shapes_compare(adjusted, shapes) != 0) {
      second_shapes = adjusted;
      second.push_back(grown);
    } else if (second_shapes.has_value() && cf_shapes_compare(adjusted, *second_shapes) == 0) {
      cf_take_lost(*second_shapes, adjusted);
      second.push_back(grown);
    } else if (cf_shapes_compare(adjusted, shapes) == 0) {
      cf_take_lost(kept_shapes, adjusted);
      kept.push_back(grown);
    } else {
      recreate(adjusted, {grown});
    }
  }
  CfRuleOutcome own;
  own.source = source;
  if (!second.empty()) {
    if (kept.empty()) {
      own.shapes = std::move(*second_shapes);
      own.ranges = std::move(second);
    } else {
      recreate(std::move(*second_shapes), std::move(second));
    }
  }
  if (own.ranges.empty()) {
    own.shapes = std::move(kept_shapes);
    own.ranges = std::move(kept);
  }
  own_rules.push_back(std::move(own));
}

// Re-created rule lists equal to an earlier one from the same format join it, ranges appended; two of a format's own
// never meet, and the earlier keeps its place and priority.
void cf_join_equal(std::vector<CfRuleOutcome*>& order) {
  const auto less = [&order](std::uint32_t i, std::uint32_t j) {
    const CfRuleOutcome& a = *order[i];
    const CfRuleOutcome& b = *order[j];
    return a.source != b.source ? a.source < b.source : cf_shapes_compare(a.shapes, b.shapes) < 0;
  };
  std::vector<std::uint32_t> sorted;
  sorted_index_order(sorted, static_cast<std::uint32_t>(order.size()), make_index_less(less));
  // Equal lists sit together in list order; the first of each run, a format's own when it has one, takes the rest.
  std::size_t head = 0;
  for (std::size_t k = 1; k < sorted.size(); ++k) {
    CfRuleOutcome& r = *order[sorted[head]];
    CfRuleOutcome& s = *order[sorted[k]];
    if (s.source != r.source || cf_shapes_compare(s.shapes, r.shapes) != 0) {
      head = k;
      continue;
    }
    assert(s.recreated);
    cf_take_lost(r.shapes, s.shapes);
    r.ranges.insert(r.ranges.end(), s.ranges.begin(), s.ranges.end());
    s.ranges.clear();
  }
}

// The rule lists after the edit of every item `taken` holds: each item's own list in item order, then the re-created
// ones in the order they are made; equal lists joined and changed range lists merged with their neighbours.
std::vector<CfRuleOutcome> cf_outcomes(const std::vector<std::optional<CfTakenFormat>>& taken, const CfLineEdit& e) {
  std::vector<CfRuleOutcome> out;
  std::vector<CfRuleOutcome> recreated;
  for (std::size_t i = 0; i < taken.size(); ++i) {
    if (taken[i].has_value()) {
      cf_rule_outcomes(i, *taken[i], e, out, recreated);
    }
  }
  for (CfRuleOutcome& r : recreated) {
    out.push_back(std::move(r));
  }
  std::vector<CfRuleOutcome*> order;
  for (CfRuleOutcome& r : out) {
    order.push_back(&r);
  }
  cf_join_equal(order);
  for (CfRuleOutcome& r : out) {
    if (r.recreated || r.ranges != taken[r.source]->sqref) {
      cf_merge_neighbours(r.ranges);
    }
  }
  return out;
}

// The texts of `read`'s formulas for rule list `r`, written at its anchor; nothing when one cannot be written there.
std::optional<std::vector<std::string>> cf_written_texts(const CfRuleOutcome& r, CfTakenFormat& read,
                                                         const CfLineEdit& e) {
  const CellAddress anchor = cf::sqref_anchor(r.ranges);
  std::vector<std::string> out;
  for (std::size_t f = 0; f < read.formulas.size(); ++f) {
    const CfShapeWrite writer(r.shapes[f], anchor, e);
    const parser::AstNode* tree = parser::shift_refs(*read.formulas[f].root, *read.arena, writer);
    if (tree == nullptr) {
      return std::nullopt;
    }
    out.push_back(cf_formula_text(read.formulas[f], tree));
  }
  return out;
}

}  // namespace

std::int64_t renumber_cf_priorities(Workbook& wb, std::size_t sheet_index, const std::vector<std::int64_t>& wanted,
                                    FunctionRef<std::int64_t(std::int64_t)> retained, std::int64_t headroom) {
  Sheet& sheet = wb.sheet(sheet_index);
  // A retained list that cannot be read holds no priority the edit can move, as `io::retained_cf_priority` reads it.
  const std::optional<std::vector<std::int64_t>> x14 = io::x14_cf_priorities(sheet.ext_lst_xml());
  std::vector<std::int64_t> tail;
  const bool has_tail = io::xlsb::retained_cf_priorities(wb, sheet_index, &tail);
  std::vector<std::int64_t> values = wanted;
  const std::vector<std::int64_t>* const lists[] = {x14.has_value() ? &*x14 : nullptr, has_tail ? &tail : nullptr};
  for (const std::vector<std::int64_t>* list : lists) {
    if (list != nullptr) {
      for (const std::int64_t priority : *list) {
        values.push_back(retained(priority));
      }
    }
  }
  std::vector<std::int64_t> ranks;
  // A loaded file can hold a priority below 1, which the retained lists do not take as a new number.
  if (std::any_of(values.begin(), values.end(), [headroom](std::int64_t value) {
        return value < 1 || value > std::numeric_limits<std::int32_t>::max() - headroom;
      })) {
    ranks = values;
    sort_by_index(ranks, std::less<std::int64_t>());
    ranks.erase(std::unique(ranks.begin(), ranks.end()), ranks.end());
  }
  const auto number = [&](std::int64_t priority) -> std::int64_t {
    return ranks.empty() ? priority : std::lower_bound(ranks.begin(), ranks.end(), priority) - ranks.begin() + 1;
  };
  const auto retained_number = [&](std::int64_t priority) { return number(retained(priority)); };
  if (x14.has_value()) {
    std::optional<std::string> xml = io::remap_x14_cf_priorities(sheet.ext_lst_xml(), retained_number);
    assert(xml.has_value());
    if (*xml != sheet.ext_lst_xml()) {
      sheet.set_ext_lst_xml(std::move(*xml));
    }
  }
  if (has_tail) {
    [[maybe_unused]] const bool remapped = io::xlsb::remap_retained_cf_priorities(wb, sheet_index, retained_number);
    assert(remapped);
  }
  std::int64_t highest = 0;
  std::size_t next = 0;
  for (cf::ConditionalFormat& format : sheet.mutable_conditional_formats()) {
    for (cf::CFRule& rule : format.rules) {
      rule.priority = static_cast<std::int32_t>(number(wanted[next++]));
    }
  }
  for (const std::int64_t value : values) {
    highest = std::max(highest, number(value));
  }
  return highest;
}

CfPieceEdit take_cf_piece_edit(Workbook& wb, std::size_t sheet_index, const StructuralEdit& edit) {
  CfPieceEdit plan;
  if (edit.band.has_value()) {
    return plan;
  }
  const CfLineEdit e = cf_line_edit(edit);
  Sheet& sheet = wb.sheet(sheet_index);
  std::vector<cf::ConditionalFormat>& formats = sheet.mutable_conditional_formats();
  std::vector<std::optional<CfTakenFormat>> taken;
  for (const cf::ConditionalFormat& format : formats) {
    taken.push_back(cf_taken_format(format, e));
    plan.taken.push_back(taken.back().has_value());
    plan.survives.push_back(!taken.back().has_value() && !cf_sqref_after_edit(format, edit, sheet.name()).empty());
    plan.kept.emplace_back();
  }
  std::vector<CfRuleOutcome> outcomes = cf_outcomes(taken, e);
  if (outcomes.empty()) {
    return CfPieceEdit{};
  }
  // Re-created rule lists take priorities in the order they are made, joined ones included.
  std::int64_t needed = 0;
  for (const CfRuleOutcome& r : outcomes) {
    if (r.recreated) {
      needed += static_cast<std::int64_t>(formats[r.source].rules.size());
    }
  }
  if (needed != 0) {
    std::int32_t next = cf_first_new_priority(wb, sheet_index, needed);
    for (CfRuleOutcome& r : outcomes) {
      if (r.recreated) {
        r.priority = next;
        next += static_cast<std::int32_t>(formats[r.source].rules.size());
      }
    }
  }
  // Each rule list written at its new anchor; a format's own keeps its place, re-created ones follow in order. A rule
  // list whose formula cannot be written at its new anchor is dropped.
  for (const CfRuleOutcome& r : outcomes) {
    if (r.ranges.empty()) {
      continue;
    }
    std::optional<std::vector<std::string>> texts = cf_written_texts(r, *taken[r.source], e);
    if (!texts.has_value()) {
      continue;
    }
    cf::ConditionalFormat out = formats[r.source];
    out.sqref = r.ranges;
    // The format's own rules keep their session ids, which the copy drops, even when their formula is re-expressed:
    // unlike a changed validation, which moves to the end as a new one, the own piece keeps its place. Re-created
    // pieces are new rules.
    if (!r.recreated) {
      for (std::size_t k = 0; k < out.rules.size(); ++k) {
        out.rules[k].runtime_id.assign(formats[r.source].rules[k].runtime_id.value());
      }
    }
    std::size_t f = 0;
    for (std::size_t k = 0; k < out.rules.size(); ++k) {
      cf::CFRule& rule = out.rules[k];
      if (r.recreated) {
        rule.priority = r.priority + static_cast<std::int32_t>(k);
      }
      for (std::optional<std::string>* text : {&rule.formula1, &rule.formula2}) {
        if (text->has_value()) {
          *text = std::move((*texts)[f++]);
        }
      }
    }
    if (r.recreated) {
      plan.added.push_back(std::move(out));
    } else {
      plan.kept[r.source] = std::move(out);
    }
  }
  take_pieced(formats, plan);
  return plan;
}

// Validations under a whole-line edit, cut and joined as rules are. A validation none of whose ranges changes form
// keeps its place; otherwise it moves after the untouched ones, the ranges keeping its form first as the validation
// itself, then each changed form as a new validation.
DvPieceEdit take_dv_piece_edit(Sheet& sheet, const StructuralEdit& edit) {
  DvPieceEdit plan;
  if (edit.band.has_value()) {
    return plan;
  }
  const CfLineEdit e = cf_line_edit(edit);
  std::vector<DataValidation>& validations = sheet.mutable_validations();
  std::vector<std::optional<CfTakenFormat>> taken;
  for (const DataValidation& dv : validations) {
    const std::vector<cf::CFCellRange> sqref = cf::sqref_of(dv.ranges);
    taken.push_back(dv_taken(dv, sqref, e));
    plan.taken.push_back(taken.back().has_value());
    std::vector<MergeRange> after = dv.ranges;
    shift_validation_ranges(after, edit);
    plan.survives.push_back(!taken.back().has_value() && !after.empty());
    plan.kept.emplace_back();
  }
  const std::vector<CfRuleOutcome> outcomes = cf_outcomes(taken, e);
  if (outcomes.empty()) {
    return DvPieceEdit{};
  }
  // The validation over rule list `r`'s ranges, written at its anchor; a copy is a new identity. Nothing when a
  // formula cannot be written there.
  const auto validation_over = [&](const CfRuleOutcome& r) -> std::optional<DataValidation> {
    std::optional<std::vector<std::string>> texts = cf_written_texts(r, *taken[r.source], e);
    if (!texts.has_value()) {
      return std::nullopt;
    }
    DataValidation out = validations[r.source];
    out.ranges = cf::merge_ranges_of(r.ranges);
    out.formula1 = std::move((*texts)[0]);
    if (texts->size() > 1U) {
      out.formula2 = std::move((*texts)[1]);
    }
    return out;
  };
  // Own lists lead in item order; each item's re-created lists follow theirs in the same item order.
  std::size_t own_count = 0;
  while (own_count < outcomes.size() && !outcomes[own_count].recreated) {
    ++own_count;
  }
  std::size_t next = own_count;
  for (std::size_t k = 0; k < own_count; ++k) {
    const CfRuleOutcome& own = outcomes[k];
    const std::size_t first = next;
    while (next < outcomes.size() && outcomes[next].source == own.source) {
      ++next;
    }
    const bool same_form = cf_shapes_compare(own.shapes, taken[own.source]->shapes) == 0;
    const bool changed = !same_form || std::any_of(outcomes.begin() + static_cast<std::ptrdiff_t>(first),
                                                   outcomes.begin() + static_cast<std::ptrdiff_t>(next),
                                                   [](const CfRuleOutcome& r) { return !r.ranges.empty(); });
    std::optional<DataValidation> own_dv;
    if (!own.ranges.empty()) {
      own_dv = validation_over(own);
      if (own_dv.has_value() && same_form) {
        own_dv->runtime_id.assign(validations[own.source].runtime_id.value());
      }
    }
    if (!changed) {
      plan.kept[own.source] = std::move(own_dv);
      continue;
    }
    if (own_dv.has_value()) {
      plan.added.push_back(std::move(*own_dv));
    }
    for (std::size_t r = first; r < next; ++r) {
      if (outcomes[r].ranges.empty()) {
        continue;
      }
      if (std::optional<DataValidation> added = validation_over(outcomes[r])) {
        plan.added.push_back(std::move(*added));
      }
    }
  }
  take_pieced(validations, plan);
  return plan;
}
}  // namespace formulon
