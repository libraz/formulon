//
// Reference-rewriting transforms over an `AstNode` tree.
//
// `shift_refs` walks the AST and returns a new tree in which every
// reference (Ref, SpillRef, Ref3D, range endpoints inside RangeOp)
// has been mapped through the supplied `RefTransform`. Non-reference
// subtrees are forwarded unchanged when no descendant rewrites occur, so
// the cost of an identity walk is bounded by the size of the input.
//
// The transform abstraction supports several distinct operations under one
// walker:
//   - **Relative shift**: applied to defined-name re-anchoring,
//     conditional-formatting per-cell evaluation, and (in a future bundle)
//     row/column insert/delete.
//   - **Sheet rename**: applied to workbook-scoped defined names whose
//     formulas pin a sheet by name (see `parser/ref_transforms.h`).
//
// Out-of-bounds rewrites collapse the affected subtree to the Excel
// `#REF!` literal — the convention every existing call site already relies
// on. Callers that need a different policy can return `std::nullopt` with
// their own override.
//
// The walker is allocation-aware but allocation-failure tolerant: it
// returns `nullptr` only when the arena cannot fulfil a request that the
// transform actually demanded. Identity preservation never allocates.

#ifndef FORMULON_PARSER_AST_SHIFT_H_
#define FORMULON_PARSER_AST_SHIFT_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "parser/ast.h"
#include "parser/reference.h"
#include "utils/arena.h"

namespace formulon {
namespace parser {

/// How a reference that a transform collapses to `#REF!` is spelled.
enum class RefCollapse : std::uint8_t {
  /// Bare `#REF!`.
  kBare,
  /// A reference written with a qualifier keeps it (`Sheet3!#REF!`); a bare
  /// one collapses bare. Row and column deletions.
  kKeepSheet,
  /// The sheet is gone and the address stays (`#REF!A1`). Sheet deletions.
  kKeepAddress,
};

/// What `RefTransform::apply_structured_ref` maps a structured reference to.
struct StructuredRefTarget {
  std::string_view table;
  /// The new bracket payload; empty keeps the node's payload.
  std::string column;
};

/// Generic reference-rewriting policy for `shift_refs`.
///
/// Implementations override `apply` for the common case (sheet-local cell
/// references). The `apply_range`, `apply_ref3d_span` and `apply_name_sheet`
/// hooks below cover the shapes whose payload is not a single `Reference`.
class RefTransform {
 public:
  virtual ~RefTransform() = default;

  /// Returns the rewritten reference. Returning `std::nullopt` collapses
  /// the containing subtree to the `#REF!` error literal.
  virtual std::optional<Reference> apply(const Reference& ref) const = 0;

  /// Returns the rewritten endpoints of a cell/range reference. The default
  /// implementation applies the ordinary endpoint transform independently;
  /// structural-edit transforms can override this to preserve a surviving
  /// portion of a range when an edit removes one of its endpoints.
  ///
  /// Returning `std::nullopt` collapses the whole range to `#REF!`. The
  /// endpoint references have already had any implicit sheet qualifier
  /// inherited by the walker, so an override can reason about both endpoints
  /// as one rectangle.
  virtual std::optional<std::pair<Reference, Reference>> apply_range(const Reference& lhs, const Reference& rhs) const;

  /// Whether a Ref3D node's inner cell coordinates must be carried through
  /// unchanged. Excel treats row/column structural edits this way: editing a
  /// sheet inside `First:Last!A1:B3` (or the sheet that owns the formula)
  /// does not rewrite the shared `A1:B3` tail. Relative-copy transforms still
  /// use the ordinary `apply` / `apply_range` path.
  virtual bool preserves_ref3d_coordinates() const noexcept { return false; }

  /// How the references this transform collapses are spelled. A `Sheet!#REF!`
  /// left by an earlier edit maps its qualifier through `apply_name_sheet`;
  /// under `kKeepAddress` a removed qualifier becomes `#REF!#REF!`.
  virtual RefCollapse collapse_form() const noexcept { return RefCollapse::kBare; }

  /// Rewrites the workbook-local sheet span carried by a `Ref3D` node.
  ///
  /// A 3-D reference stores its sheet endpoints outside the ordinary
  /// `Reference` payload, so a transform that edits sheet structure needs a
  /// dedicated hook rather than trying to route the endpoint names through
  /// `apply`. The default is an identity mapping. Returning `std::nullopt`
  /// collapses the complete `Ref3D` subtree to `#REF!`. A span returned with
  /// `collapse` set is spelled as the ordinary single-sheet reference
  /// `begin!tail` instead of a `Ref3D`.
  struct Ref3DSheetSpan {
    std::string_view begin;
    std::string_view end;
    bool collapse = false;
  };
  virtual std::optional<Ref3DSheetSpan> apply_ref3d_span(std::string_view begin, std::string_view end) const;

  /// Rewrites the sheet qualifier of a sheet-scoped name (`Sheet1!Rate`).
  /// Only called for a non-empty qualifier. The default is an identity
  /// mapping; returning `std::nullopt` collapses the name to `#REF!`.
  virtual std::optional<std::string_view> apply_name_sheet(std::string_view sheet) const;

  /// Whether `sheet!name`, whose qualifier `apply_name_sheet` collapses, is
  /// rebound to the workbook-scoped name instead (spelled `[0]!name`). The
  /// default is false: the name collapses to `#REF!`.
  virtual bool rebinds_name_to_book(std::string_view /*sheet*/, std::string_view /*name*/) const noexcept {
    return false;
  }

  /// Rewrites the table name and bracket payload of a structured reference
  /// (`Table1[Col]`). `column` is the node's bracket payload verbatim
  /// (`parse_structured_ref_payload_text` reads it). The default is an
  /// identity mapping. Returning `std::nullopt` -- the table, or a column the
  /// payload names, is gone -- collapses the reference to `#REF!`.
  virtual std::optional<StructuredRefTarget> apply_structured_ref(std::string_view table,
                                                                  std::string_view column) const;

  /// Rewrites a reference into another workbook. The default keeps `node`:
  /// a row or column edit cannot move a cell of another file. Returns a node
  /// built in `arena` to replace it, or `nullptr` when the arena is exhausted.
  virtual const AstNode* apply_external_ref(const AstNode& node, Arena& arena) const;

  /// Rewrites a `#REF!` carrying a qualified (`Sheet3!#REF!`) or external
  /// (`[Book.xlsx]Data!#REF!`) site. The default keeps `node`.
  virtual const AstNode* apply_ref_error_site(const AstNode& node, const RefErrorSite& site, Arena& arena) const;

  /// The spelling a defined name takes: `name` respelled, and `to_book` when it is stored as this workbook's
  /// book-scope name (`[0]!name`) instead of under its sheet qualifier.
  struct NameRespell {
    std::string_view name;
    bool to_book = false;
  };

  /// Respells a name `sheet`-qualified (empty for none) that no LET / LAMBDA binding covers. The default keeps it.
  virtual std::optional<NameRespell> apply_name(std::string_view sheet, std::string_view name) const;

  /// Respells the function name of a call that no LET / LAMBDA binding covers. The default keeps it.
  virtual std::optional<std::string_view> apply_call_name(std::string_view name) const;

  /// Whether `may_rewrite` can answer no. Only then does a store consult it, so a store that would have to
  /// parse a tree just to ask never does it for a transform that does not filter.
  virtual bool filters_parsed_trees() const noexcept { return false; }

  /// Whether a formula already parsed as `root` can change, for a transform that `filters_parsed_trees`. A store
  /// holding a parsed tree skips the text rewrite when it cannot.
  virtual bool may_rewrite(const AstNode& /*root*/) const { return true; }

  /// For a transform that `filters_parsed_trees`: spellings one of which a tree must reference as a defined
  /// name (a name, a `[0]!` name or a callee) for `may_rewrite` to hold, so a store indexing its trees by the
  /// names they mention may test only those. nullptr when `may_rewrite` needs no such reference.
  virtual const std::vector<std::string>* required_name_references() const noexcept { return nullptr; }

  /// The LET / LAMBDA names in scope at the node being walked; `shift_refs` maintains them.
  void bind_name(std::string_view name) const { bound_names_.push_back(name); }
  void unbind_names(std::size_t count) const { bound_names_.resize(bound_names_.size() - count); }
  bool is_bound(std::string_view name) const;

 private:
  mutable std::vector<std::string_view> bound_names_;
};

/// Walks `root` and produces a new tree with every reference rewritten via
/// `transform`. When `transform` returns `std::nullopt` for any reference
/// (or when an external sheet rename collapses), the surrounding node is
/// replaced by `#REF!`.
///
/// Returns `nullptr` only on arena exhaustion. The original tree is left
/// untouched; the returned pointer aliases `&root` when no descendant
/// required rewriting (identity walks do not allocate).
const AstNode* shift_refs(const AstNode& root, Arena& arena, const RefTransform& transform);

/// Outcome of `rewrite_formula`.
struct FormulaRewriteResult {
  std::string text;      ///< Rewritten formula (the input when nothing changed).
  bool changed = false;  ///< Any reference was actually rewritten.
  bool error = false;    ///< Parse failure or arena exhaustion; `text` is the input.
};

/// Rewrites one formula text through `transform`, keeping a leading `=` if
/// present. An unchanged result lets the caller skip dependent bookkeeping.
FormulaRewriteResult rewrite_formula(std::string_view formula, const RefTransform& transform);

/// `rewrite_formula` for a defined-name body, whose top-level comma is a
/// union; a bare union keeps printing bare.
FormulaRewriteResult rewrite_name_body(std::string_view body, const RefTransform& transform);

/// Convenience wrapper for the historical relative-shift transform.
///
/// Each non-absolute coordinate of every reference inside `root` is
/// shifted by `(row_delta, col_delta)`. Absolute coordinates (`$A`, `$1`)
/// are preserved; full-column / full-row references shift only their
/// non-absolute axis. Out-of-bounds shifts collapse to `#REF!`.
///
/// The semantics here match what conditional-formatting per-cell
/// evaluation requires: rule formulas authored against the rule's anchor
/// cell are re-anchored to the candidate cell's coordinates before
/// evaluation. The same primitive will drive row/column insert/delete in a
/// follow-up bundle.
const AstNode* shift_relative_refs(const AstNode& root, Arena& arena, std::int32_t row_delta, std::int32_t col_delta);

}  // namespace parser
}  // namespace formulon

#endif  // FORMULON_PARSER_AST_SHIFT_H_
