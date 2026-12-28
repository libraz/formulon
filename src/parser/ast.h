//
// Parser abstract syntax tree.
//
// `AstNode` is the parser's tagged-union output. The `NodeKind` variants
// cover every Excel 365 surface construct: literals, references (cell,
// spilled-range, 3-D and structured table refs), unary/binary/range/union/
// intersect operators, the `@` implicit-intersection wrapper, function calls,
// inline array literals, `LAMBDA` and `LET` forms, immediately-invoked lambda
// calls, source-level error literals such as `#DIV/0!`, and an
// `ErrorPlaceholder` stand-in installed by panic-mode recovery when the
// parser cannot synthesise a real subtree.
//
// Storage model: every node and every variable-arity child array lives in an
// `Arena`. `AstNode` is trivially destructible (enforced by `static_assert`)
// so the arena can release its memory wholesale without invoking destructors.
// Strings (sheet names, function names, identifier names, lambda parameters)
// are interned into the same arena via `Arena::intern`, so the AST owns its
// strings independently of the original source buffer.
//
// Nodes are constructed exclusively via the `make_*` free functions; the
// `AstNode` constructor is private. Each factory returns `nullptr` if any
// arena allocation fails. The `range_` field is left default-initialised by
// the factories; the parser sets it via `set_range()` once it has scanned the
// node's source span.

#ifndef FORMULON_PARSER_AST_H_
#define FORMULON_PARSER_AST_H_

#include <cstdint>
#include <string>
#include <string_view>
#include <type_traits>
#include <vector>

#include "parser/inline_stack.h"
#include "parser/reference.h"
#include "parser/token.h"
#include "utils/arena.h"
#include "value.h"

namespace formulon {
namespace parser {

/// Excel 365's nesting limits on entered formula text, measured on Mac
/// Excel: 65 calls deep (the outermost plus 64 nested), whatever operators or
/// parentheses sit between them.
// @limit: excel
inline constexpr std::uint32_t kMaxFunctionNesting = 65;
/// Grouping parentheses nest 256 deep; a call's own parentheses do not count.
/// A `-(-(...` or `1+(1+(...` run is bound by this, one pair per level.
// @limit: excel
inline constexpr std::uint32_t kMaxGroupingParenDepth = 256;
/// Prefix operators nest 1024 deep over one operand (`---...-1`), the deepest
/// single shape Excel accepts.
// @limit: excel
inline constexpr std::uint32_t kMaxOperatorNesting = 1024;

/// Shared ceiling, in nodes along any path, for every recursive AST walker
/// and for consumers that receive a tree without parser diagnostics (notably
/// the XLSB Ptg decoder): the `kMaxOperatorNesting` run plus its operand.
/// Keep this in lockstep with ParserOptions' default. A flat operator chain
/// (`1+2+...+n`) is one `BinaryOp` node, so its length is bounded by the
/// formula-length limit rather than by this depth.
// @limit: excel
inline constexpr std::uint32_t kMaxFormulaAstDepth = kMaxOperatorNesting + 1;

/// Discriminator tag for every AST variant.
///
/// The numeric values are an internal detail: the AST is never persisted and
/// the tag is not exposed by any binding, so consumers must dispatch on the
/// enumerator rather than on its integer value.
enum class NodeKind : std::uint8_t {
  Literal = 0,
  Ref = 1,
  StructuredRef = 2,
  NameRef = 3,
  UnaryOp = 4,
  BinaryOp = 5,
  RangeOp = 6,
  UnionOp = 7,
  IntersectOp = 8,
  ImplicitIntersection = 9,
  Call = 10,
  ArrayLiteral = 11,
  Lambda = 12,
  LetBinding = 13,
  LambdaCall = 14,
  ErrorLiteral = 15,
  /// Placeholder node installed by panic-mode recovery in place of a subtree
  /// whose parse failed. Carries no payload; `range_` is set to the failure
  /// site by the parser. Consumers (compiler, dumper) must treat this as an
  /// opaque sentinel and propagate `#NAME?` / `#REF!` semantics if reached.
  ErrorPlaceholder = 16,
  /// Spilled-range reference (Excel's postfix `#` operator, e.g. `=A1#`).
  /// Refers to "the entire spill region anchored at this cell". The payload
  /// is the anchor `Reference`; the evaluator resolves it via
  /// `Sheet::spill_region_at_anchor` and yields an `ArrayValue`. The anchor
  /// must be a single cell (the parser rejects `=A1:B2#`); whole-column /
  /// whole-row anchors are also rejected at parse time.
  SpillRef = 17,
  /// Three-dimensional reference spanning a contiguous run of sheets
  /// (`Sheet2:Sheet3!A1`). The payload carries the two endpoint sheet
  /// names plus the (sheet-less) cell `Reference`; the evaluator expands
  /// it to one cell per sheet in the inclusive workbook-order span.
  Ref3D = 18,
  /// Reference into another workbook: a cell, rectangle, whole column or
  /// row, or sheet-local name on one or a 3-D span of the supporting
  /// workbook's sheets (`[Book.xlsx]Data!A1`, `'[Book.xlsx]S1:S2'!A1`,
  /// `[Book.xlsx]Data!Rate`), or one of its book-scope defined names
  /// (`Book.xlsx!Total`). The book is held as spelled, with its directory
  /// when one was written; `Workbook::find_external_link` binds it to an
  /// entry of `Workbook::external_links()`. `[0]!Name` is the formula's own
  /// workbook (see `is_self_book_name_ref`).
  ///
  /// The node is always a leaf: the target lives in a file this engine
  /// does not open, so it is resolved against the values Excel cached in
  /// the external link part rather than by evaluating anything.
  ExternalRef = 19,
};

/// Binary operator catalog covering arithmetic, concat, and comparisons.
enum class BinOp : std::uint8_t {
  Add,
  Sub,
  Mul,
  Div,
  Pow,
  Concat,
  Eq,
  NotEq,
  Lt,
  LtEq,
  Gt,
  GtEq,
};

/// Unary operator catalog. `Plus` and `Minus` are prefix; `Percent` is postfix.
enum class UnaryOp : std::uint8_t {
  Plus,
  Minus,
  Percent,
};

/// Modifier applied to a structured (table) reference.
///
/// `None` is the default for `Table[col]`. The `#`-prefixed variants are the
/// special area selectors (`#Headers`, `#Data`, `#Totals`, `#All`); `At`
/// represents the single-row implicit-intersection form `Table[@col]`.
enum class StructuredRefModifier : std::uint8_t {
  None = 0,
  At = 1,
  Headers = 2,
  Data = 3,
  Totals = 4,
  All = 5,
};

/// Where a `#REF!` came from, kept so the formula bar spells it as Excel
/// does. Evaluation and dependency extraction read only the error code.
struct RefErrorSite {
  enum class Form : std::uint8_t {
    /// A qualified reference whose cells were deleted: `Sheet3!#REF!`. The
    /// qualifier follows sheet renames.
    kQualified,
    /// A reference whose sheet was deleted: `#REF!A1`, `#REF!A1:B2`,
    /// `#REF!A:A`, or `#REF!#REF!` without an address. Stored as bare `#REF!`.
    kDeadSheet,
    /// A reference into another workbook whose cells were deleted:
    /// `'C:\x\[Book.xlsx]Data'!#REF!`, stored `[1]Data!#REF!`.
    kExternal,
  };
  Form form = Form::kQualified;
  /// kQualified and kExternal; arena-interned.
  std::string_view sheet;
  /// kExternal only, as an `ExternalRef` holds them; arena-interned.
  std::string_view path;
  std::string_view book;
  std::string_view sheet_end;
  /// kQualified only: the source spelled the qualifier in quotes.
  bool sheet_quoted = false;
  /// kDeadSheet: false spells `#REF!#REF!`.
  bool has_address = false;
  /// kDeadSheet with an address; sheet-less. A whole column or row pair that
  /// names one index (`A:A`) is a single `first`.
  Reference first;
  /// The second corner or whole-axis endpoint when `is_range`.
  Reference last;
  bool is_range = false;
};

/// Tagged-union AST node.
///
/// Construction is restricted to the `make_*` factories declared below. Each
/// per-kind accessor (`as_*`) precondition-checks the discriminator via
/// `FM_CHECK`: calling, e.g., `as_binary_arity()` on a `Literal` aborts the
/// process. Callers must branch on `kind()` first.
class AstNode final {
 public:
  /// Returns the discriminator tag.
  NodeKind kind() const noexcept { return kind_; }

  /// Returns the source span set by the parser. Default-initialised (all
  /// zeros) until `set_range()` is invoked.
  TextRange range() const noexcept { return range_; }

  /// Records the source span for this node. The parser typically calls this
  /// immediately after a successful factory invocation.
  void set_range(TextRange r) noexcept { range_ = r; }

  /// Parenthesis pairs written around this node (`((x))` is 2), kept so the
  /// text and the XLSB `PtgParen`s round-trip; evaluation ignores them.
  /// Wide enough for `kMaxGroupingParenDepth` pairs around one node.
  std::uint16_t paren_depth() const noexcept { return paren_depth_; }
  void add_paren() noexcept {
    if (paren_depth_ < 0xFFFF) {
      ++paren_depth_;
    }
  }
  void set_paren_depth(std::uint16_t depth) noexcept { paren_depth_ = depth; }

  // --- Literal -------------------------------------------------------------
  const Value& as_literal() const;

  // --- Ref -----------------------------------------------------------------
  const Reference& as_ref() const;

  // --- SpillRef ------------------------------------------------------------
  /// The anchor written out literally (`A1#`). Only valid when
  /// `as_spill_ref_anchor_expr()` is null; check that first.
  const Reference& as_spill_ref() const;
  /// The expression that computes the anchor (`OFFSET(A1,1,0)#`), or null
  /// when the anchor was written out and lives in `as_spill_ref()`.
  const AstNode* as_spill_ref_anchor_expr() const;

  // --- Ref3D ---------------------------------------------------------------
  std::string_view as_ref3d_sheet_begin() const;
  std::string_view as_ref3d_sheet_end() const;
  const Reference& as_ref3d_cell() const;
  /// Bottom-right corner of a range tail; equals `as_ref3d_cell()` for a
  /// single-cell tail (`is_range() == false`).
  const Reference& as_ref3d_cell_end() const;
  /// True when the tail is a cell range (`Sheet1:Sheet3!A1:B2`) rather than
  /// a single cell (`Sheet1:Sheet3!A1`).
  bool as_ref3d_is_range() const;

  // --- ExternalRef ---------------------------------------------------------
  /// The supporting workbook's file name as spelled (`Book.xlsx`, or the
  /// decimal `1` of a reference decoded from a link index); `0` with no
  /// path and no sheet is the formula's own workbook.
  std::string_view as_external_ref_book() const;
  /// Directory written before the book (`/Users/x/`, `C:\a\`), with its
  /// trailing separator; empty when none was written.
  std::string_view as_external_ref_path() const;
  /// Sheet name inside the supporting workbook (the first of a 3-D span);
  /// empty for a book-scope defined name.
  std::string_view as_external_ref_sheet() const;
  /// Last sheet of a 3-D span; empty for a single sheet.
  std::string_view as_external_ref_sheet_end() const;
  /// Defined name inside the supporting workbook; empty for the cell
  /// form. Non-empty is what distinguishes the two; with a sheet it is that
  /// sheet's local name.
  std::string_view as_external_ref_name() const;
  /// Bracket payload of a table reference into the supporting workbook
  /// (`Table1[[#Data],[A]]` -> `[#Data],[A]`), verbatim between the outer
  /// brackets; `as_external_ref_name()` is then the table name. Empty
  /// for every other shape, and for `Table1[]`.
  std::string_view as_external_ref_structured() const;
  /// True for a table reference (`Book.xlsx!Table1[...]`, `Table1[]`
  /// included); false for a name, a cell or an area.
  bool as_external_ref_is_table() const;
  const Reference& as_external_ref_cell() const;
  /// Bottom-right corner of a rectangle; equals `as_external_ref_cell()`
  /// when `as_external_ref_is_range()` is false.
  const Reference& as_external_ref_cell_end() const;
  bool as_external_ref_is_range() const;
  // --- StructuredRef -------------------------------------------------------
  std::string_view as_structured_ref_table() const;
  std::string_view as_structured_ref_column() const;
  StructuredRefModifier as_structured_ref_modifier() const;

  // --- NameRef -------------------------------------------------------------
  std::string_view as_name() const;
  /// Sheet qualifier of `Sheet1!Name`, naming the sheet whose scope the
  /// name is looked up in; empty for an unqualified name.
  std::string_view as_name_sheet() const;
  /// Round-trip hint: true if the source spelled the qualifier in quotes.
  bool as_name_sheet_quoted() const;

  // --- UnaryOp -------------------------------------------------------------
  UnaryOp as_unary_op() const;
  const AstNode& as_unary_operand() const;

  // --- BinaryOp ------------------------------------------------------------
  // A left-associative run of operators sharing one binding power:
  // operand(0) op(0) operand(1) ... op(arity-2) operand(arity-1). `1+2-3` is
  // one node of arity 3; `1+2*3` nests the `*` node as operand 1, and a
  // parenthesised operand is its own node. Consumers fold the operands left
  // to right, so a chain costs one stack frame however long it is.
  std::uint32_t as_binary_arity() const;
  const AstNode& as_binary_operand(std::uint32_t i) const;
  /// The operator between operand `i` and operand `i + 1`.
  BinOp as_binary_op(std::uint32_t i) const;

  // --- RangeOp -------------------------------------------------------------
  // A left-associative run of `:` over `arity` endpoints, kept in the order
  // they were written: `A1:C3:E5` is one node of arity 3 and names the
  // bounding box of every endpoint. A parenthesised operand is its own node.
  std::uint32_t as_range_arity() const;
  const AstNode& as_range_operand(std::uint32_t i) const;
  /// True when operands `i` and `i + 1` are the two halves of one
  /// whole-column or whole-row token (`A:C`, `1:3`), false when a `:`
  /// operator joins them (`H:H:E:E` is two whole-column tokens).
  bool as_range_spliced(std::uint32_t i) const;

  // --- UnionOp -------------------------------------------------------------
  std::uint32_t as_union_arity() const;
  const AstNode& as_union_child(std::uint32_t i) const;

  // --- IntersectOp ---------------------------------------------------------
  const AstNode& as_intersect_lhs() const;
  const AstNode& as_intersect_rhs() const;

  // --- ImplicitIntersection -----------------------------------------------
  const AstNode& as_implicit_intersection_operand() const;

  // --- Call ----------------------------------------------------------------
  std::string_view as_call_name() const;
  std::uint32_t as_call_arity() const;
  const AstNode& as_call_arg(std::uint32_t i) const;
  /// Borrowed arena-owned argument slots; nullptr for zero arity.
  const AstNode* const* as_call_args() const;

  // --- ArrayLiteral --------------------------------------------------------
  std::uint32_t as_array_rows() const;
  std::uint32_t as_array_cols() const;
  const AstNode& as_array_element(std::uint32_t row, std::uint32_t col) const;

  // --- Lambda --------------------------------------------------------------
  std::uint32_t as_lambda_param_count() const;
  std::uint32_t as_lambda_optional_count() const;
  std::string_view as_lambda_param(std::uint32_t i) const;
  const AstNode& as_lambda_body() const;

  // --- LetBinding ----------------------------------------------------------
  std::uint32_t as_let_binding_count() const;
  std::string_view as_let_binding_name(std::uint32_t i) const;
  const AstNode& as_let_binding_expr(std::uint32_t i) const;
  const AstNode& as_let_body() const;

  // --- LambdaCall ----------------------------------------------------------
  const AstNode& as_lambda_call_callee() const;
  std::uint32_t as_lambda_call_arity() const;
  const AstNode& as_lambda_call_arg(std::uint32_t i) const;
  /// Borrowed arena-owned argument slots; nullptr for zero arity.
  const AstNode* const* as_lambda_call_args() const;

  // --- ErrorLiteral --------------------------------------------------------
  ErrorCode as_error_literal() const;
  /// The collapse site of a `#REF!`; null for a plain error literal.
  const RefErrorSite* as_ref_error_site() const;

 private:
  AstNode() = default;

  // Arena::create<AstNode>() invokes the private default constructor; mark
  // Arena as a friend so the placement-new in `create<T>()` can reach it.
  friend class formulon::Arena;

  // Each factory writes the discriminator, payload, and (for variable-arity
  // nodes) installs arena-owned child / name arrays.
  friend AstNode* make_literal(Arena&, Value);
  friend AstNode* make_ref(Arena&, const Reference&);
  friend AstNode* make_spill_ref(Arena&, const Reference&);
  friend AstNode* make_spill_ref_expr(Arena&, const AstNode*);
  friend AstNode* make_ref3d(Arena&, std::string_view, std::string_view, const Reference&);
  friend AstNode* make_ref3d_range(Arena&, std::string_view, std::string_view, const Reference&, const Reference&);
  friend AstNode* make_external_ref(Arena&, std::string_view, std::string_view, std::string_view, std::string_view,
                                    const Reference&, const Reference&, bool);
  friend AstNode* make_external_name_ref(Arena&, std::string_view, std::string_view, std::string_view,
                                         std::string_view);
  friend AstNode* make_external_structured_ref(Arena&, std::string_view, std::string_view, std::string_view,
                                               std::string_view, std::string_view);
  friend AstNode* make_structured_ref(Arena&, std::string_view, std::string_view, StructuredRefModifier);
  friend AstNode* make_name_ref(Arena&, std::string_view);
  friend AstNode* make_sheet_name_ref(Arena&, std::string_view, std::string_view, bool);
  friend AstNode* make_unary_op(Arena&, UnaryOp, AstNode*);
  friend AstNode* make_binary_chain(Arena&, const AstNode* const*, const BinOp*, std::uint32_t);
  friend AstNode* make_range_chain(Arena&, const AstNode* const*, const std::uint8_t*, std::uint32_t);
  friend AstNode* make_chain_with_operands(Arena&, const AstNode&, const AstNode* const*);
  friend class ChainBuilder;
  friend AstNode* make_union_op(Arena&, const AstNode* const*, std::uint32_t);
  friend AstNode* make_intersect_op(Arena&, AstNode*, AstNode*);
  friend AstNode* make_implicit_intersection(Arena&, AstNode*);
  friend AstNode* make_call(Arena&, std::string_view, const AstNode* const*, std::uint32_t);
  friend AstNode* make_array_literal(Arena&, std::uint32_t, std::uint32_t, const AstNode* const*);
  friend AstNode* make_lambda(Arena&, const std::string_view*, std::uint32_t, std::uint32_t, AstNode*);
  friend AstNode* make_let_binding(Arena&, const std::string_view*, const AstNode* const*, std::uint32_t, AstNode*);
  friend AstNode* make_lambda_call(Arena&, AstNode*, const AstNode* const*, std::uint32_t);
  friend AstNode* make_error_literal(Arena&, ErrorCode);
  friend AstNode* make_qualified_ref_error(Arena&, std::string_view, bool);
  friend AstNode* make_dead_sheet_ref_error(Arena&, const Reference*, const Reference*);
  friend AstNode* make_external_ref_error(Arena&, std::string_view, std::string_view, std::string_view,
                                          std::string_view);
  friend AstNode* make_error_placeholder(Arena&);

  // Arena-allocates a node of `kind` for a factory to fill; null on
  // allocation failure.
  static AstNode* make_node(Arena& arena, NodeKind kind);
  // The Ref3D node behind `make_ref3d` (`cell_end` == `cell`) and
  // `make_ref3d_range`.
  static AstNode* make_ref3d_node(Arena& arena, std::string_view sheet_begin, std::string_view sheet_end,
                                  const Reference& cell, const Reference& cell_end, bool is_range);

  // --- Per-kind payload structs --------------------------------------------
  // Each is trivially destructible; pointer arrays are arena-owned.
  //
  // Three-dimensional reference payload (`Sheet2:Sheet3!A1`). It is the one
  // variant large enough to need an arena-allocated pointer so the AstNode
  // union stays within its size budget; every other variant fits inline.
  // `cell` carries the cell coordinates with an empty sheet qualifier; the
  // span endpoints are the two sheet names.
  struct Ref3DPayload {
    std::string_view sheet_begin;
    std::string_view sheet_end;
    Reference cell;
    // Bottom-right corner when the tail is a range (`Sheet1:Sheet3!A1:B2`).
    // Equal to `cell` and ignored when `is_range` is false (single-cell
    // tail, `Sheet1:Sheet3!A1`).
    Reference cell_end;
    bool is_range = false;
  };
  /// The two shapes of `ExternalRef` share one payload: `name` empty
  /// means the cell form (`sheet` [+ `sheet_end`] + `cell` [+ `cell_end`]),
  /// `name` non-empty the defined-name form, sheet-local when `sheet` is
  /// set. Whole columns and rows use the `Reference` flags of a local ref.
  struct ExternalRefPayload {
    std::string_view path;
    std::string_view book;
    std::string_view sheet;
    std::string_view sheet_end;
    std::string_view name;
    std::string_view structured;
    Reference cell;
    Reference cell_end;
    bool is_range = false;
    bool is_table = false;
  };
  /// `A1#` and `OFFSET(A1,1,0)#` are the same operator over two kinds of
  /// anchor; a `cell:cell` area (`D1:F3#`) is a computed anchor over a
  /// two-operand `RangeOp`. The written-out form keeps its `Reference` inline so the
  /// common case costs no indirection; the computed form points at the
  /// sub-expression and leaves `anchor` unused.
  struct SpillRefPayload {
    Reference anchor;
    const AstNode* anchor_expr;
  };
  struct StructuredRefPayload {
    std::string_view table;
    std::string_view column;
    StructuredRefModifier modifier;
  };
  /// `sheet` is empty for an unqualified name. Inline like
  /// `StructuredRefPayload`, which it matches in size.
  struct NameRefPayload {
    std::string_view name;
    std::string_view sheet;
    bool sheet_quoted;
  };
  struct UnaryPayload {
    UnaryOp op;
    const AstNode* operand;
  };
  struct BinaryPayload {
    const AstNode* const* operands;  // arity entries
    const BinOp* ops;                // arity - 1 entries
    std::uint32_t arity;
  };
  struct RangePayload {
    const AstNode* lhs;
    const AstNode* rhs;
  };
  struct RangeChainPayload {
    const AstNode* const* operands;  // arity entries
    const std::uint8_t* spliced;     // arity - 1 entries
    std::uint32_t arity;
  };
  struct VariadicPayload {
    const AstNode* const* children;
    std::uint32_t count;
  };
  struct CallPayload {
    std::string_view name;
    const AstNode* const* args;
    std::uint32_t arity;
  };
  struct ArrayPayload {
    const AstNode* const* elements;  // row-major, rows*cols entries
    std::uint32_t rows;
    std::uint32_t cols;
  };
  struct LambdaPayload {
    const std::string_view* params;
    std::uint32_t param_count;
    /// Number of trailing parameters declared with `[name]` bracket syntax.
    /// `param_count - optional_count` is the minimum call arity; `param_count`
    /// is the maximum. Optional params are always trailing.
    std::uint32_t optional_count;
    const AstNode* body;
  };
  struct LetPayload {
    const std::string_view* names;
    const AstNode* const* exprs;
    std::uint32_t binding_count;
    const AstNode* body;
  };
  struct LambdaCallPayload {
    const AstNode* callee;
    const AstNode* const* args;
    std::uint32_t arity;
  };
  struct ErrorLiteralPayload {
    ErrorCode code;
    const RefErrorSite* site;  // arena-owned; null unless a sited `#REF!`
  };

  // Tagged union of every payload variant. We deliberately store the larger
  // payloads (Lambda, Let) as pointer + count tuples so the union itself stays
  // small. The Literal payload is inlined because Value is only 16 bytes and
  // is trivially copyable.
  union Payload {
    Value literal;
    Reference ref;
    SpillRefPayload spill_ref;
    const Ref3DPayload* ref3d;
    const ExternalRefPayload* external_ref;
    StructuredRefPayload structured_ref;
    NameRefPayload name;
    UnaryPayload unary;
    BinaryPayload binary;
    RangePayload range;  // Used by IntersectOp.
    RangeChainPayload range_chain;
    VariadicPayload variadic;  // Used by UnionOp.
    CallPayload call;
    ArrayPayload array;
    LambdaPayload lambda;
    LetPayload let;
    LambdaCallPayload lambda_call;
    ErrorLiteralPayload error_literal;

    // The factories always overwrite the active member before any accessor
    // observes it, so we leave the union in an indeterminate state on
    // construction. The user-provided ctor is necessary because some members
    // (e.g. Value) have non-trivial default constructors; the destructor is
    // defaulted because every member is trivially destructible.
    Payload() noexcept {}
    ~Payload() = default;
  };

  NodeKind kind_ = NodeKind::Literal;
  std::uint16_t paren_depth_ = 0;
  TextRange range_{};
  Payload data_;
};

/// Returns whether every root-to-leaf path in `root` fits within
/// `max_depth` nodes. The walk is iterative so it is itself safe for an
/// adversarially deep tree.
bool ast_depth_within_limit(const AstNode& root, std::uint32_t max_depth);

/// The first node, in a depth-first walk, past Excel's entry limits: more
/// than `kMaxFunctionNesting` calls (`LET` and `LAMBDA` included, a stored
/// trim-reference operator not) or `kMaxGroupingParenDepth` grouping
/// parentheses along its path. Null when `root` is within both. The walk is
/// iterative.
const AstNode* first_node_past_excel_nesting(const AstNode& root);

/// How `ast_identical` compares call names: byte-exact, or with ASCII `A`-`Z` folded to lowercase.
enum class CallNameFold { kExact, kAscii };

/// Whether `a` and `b` are the same tree in every field a formatter reads (source ranges aside), so formatting
/// them without a whitespace table gives equal texts. Names compare byte-exact, except call names under
/// `CallNameFold::kAscii`. False means not shown equal: an external reference, a `#REF!` naming its lost target,
/// or a literal other than a number, text, boolean, error or blank is never compared. Iterative.
bool ast_identical(const AstNode& a, const AstNode& b, CallNameFold call_names = CallNameFold::kExact);

static_assert(std::is_trivially_destructible_v<AstNode>, "AstNode must be trivially destructible to live in an Arena");

// Size budget: this asserts our payload layout stays compact enough that the
// AST does not balloon working-set memory. 64 bytes is generous; the actual
// sizeof is reported in unit tests for visibility.
static_assert(sizeof(AstNode) <= 64, "AstNode exceeds 64-byte size budget");

// -- Factory free functions --------------------------------------------------
//
// Every factory takes the arena as its first argument. Strings passed via
// `string_view` are interned into the arena; pointer arrays are deep-copied
// into arena-owned storage, so the caller may free or mutate the original
// argv after the call returns. Returns `nullptr` only on arena allocation
// failure.

/// Builds a `Literal` node wrapping the scalar `v`.
AstNode* make_literal(Arena& arena, Value v);

/// Builds a `Ref` node from the structural reference `r`. The sheet view is
/// re-interned into `arena` so the caller's storage need not outlive the AST.
AstNode* make_ref(Arena& arena, const Reference& r);

/// Builds a `SpillRef` node — the postfix `#` operator applied to a single-
/// cell reference. The payload `r` is the anchor cell; sheet view is
/// re-interned into `arena`. Whole-column / whole-row references are not
/// valid spill anchors; the parser is expected to reject those before
/// reaching this factory.
AstNode* make_spill_ref(Arena& arena, const Reference& r);

/// Builds a `SpillRef` node whose anchor is computed by `anchor_expr`
/// rather than written out (`OFFSET(A1,1,0)#`, `INDIRECT("A2")#`). The
/// expression is resolved to a single cell at evaluation time; the parser
/// only admits shapes that can name a reference, so a literal or an
/// arithmetic result never reaches this factory. A two-corner `cell:cell`
/// area (`D1:F3#`) is also a computed anchor; it names no spill anchor, so
/// evaluation answers `#REF!`.
AstNode* make_spill_ref_expr(Arena& arena, const AstNode* anchor_expr);

/// Builds a `Ref3D` node referencing `sheet_begin:sheet_end!cell`. The
/// span is by workbook sheet order, resolved at evaluation time; `cell`'s
/// own `sheet` qualifier is ignored (the endpoints carry the span). The
/// sheet-name views are re-interned into `arena`.
AstNode* make_ref3d(Arena& arena, std::string_view sheet_begin, std::string_view sheet_end, const Reference& cell);

/// Builds a range-tail `Ref3D` node referencing `sheet_begin:sheet_end!
/// cell:cell_end` (e.g. `Sheet1:Sheet3!A1:B2`). Both corners' own `sheet`
/// qualifiers are ignored (the endpoints carry the span). The sheet-name
/// views are re-interned into `arena`.
AstNode* make_ref3d_range(Arena& arena, std::string_view sheet_begin, std::string_view sheet_end, const Reference& cell,
                          const Reference& cell_end);

/// Builds an `ExternalRef` node naming `<path>[book]sheet!cell` (or the
/// 3-D `<path>[book]sheet:sheet_end!cell` when `sheet_end` is non-empty),
/// or the rectangle `...!cell:cell_end` when `is_range`. Both corners' own
/// `sheet` qualifiers are dropped (the payload carries the identity). The
/// string views are re-interned into `arena`.
AstNode* make_external_ref(Arena& arena, std::string_view path, std::string_view book, std::string_view sheet,
                           std::string_view sheet_end, const Reference& cell, const Reference& cell_end, bool is_range);

/// Builds an `ExternalRef` node naming the supporting workbook's defined
/// name `name`: book-scope (`<path>book!name`) when `sheet` is empty,
/// otherwise local to that sheet (`<path>[book]sheet!name`). The string
/// views are re-interned into `arena`.
AstNode* make_external_name_ref(Arena& arena, std::string_view path, std::string_view book, std::string_view sheet,
                                std::string_view name);

/// Builds an `ExternalRef` node naming the table `table` of the supporting
/// workbook with the bracket payload `structured` (between the outer
/// brackets, verbatim). Such a reference never resolves, since a link
/// carries no table definitions. The string views are re-interned into
/// `arena`.
AstNode* make_external_structured_ref(Arena& arena, std::string_view path, std::string_view book,
                                      std::string_view sheet, std::string_view table, std::string_view structured);

/// True for `[0]!Name`: the defined name `Name` of the formula's own
/// workbook, read as workbook-scoped first (see
/// `eval::find_self_book_defined_name`). It is how Excel stores the
/// `Book!Name` spelling.
bool is_self_book_name_ref(const AstNode& node) noexcept;

/// True for an external reference naming a book-scope defined name of another
/// workbook: no sheet, a name, no structured part (`[1]!Nm`).
bool is_book_scope_external_name(const AstNode& node) noexcept;

/// True for a call on a book-scope defined name of another workbook.
bool is_external_name_call(const AstNode& node) noexcept;

/// Storage-placement predicate: true when `root` holds a reference into a
/// sheet other than `own_sheet` (Ref / area, SpillRef anchor, Ref3D end), or a
/// `#REF!` whose site names such a sheet or a deleted one. An external
/// book's cell reference counts; its book-scope name, name qualifiers, names
/// and INDIRECT do not. A sheet
/// spelling resolves among `sheet_list` (the workbook's sheet names); without
/// a list it is compared with `own_sheet` under the case fold. Distinct from
/// `references_any_sheet` in workbook_formula_index, which tracks dirtiness
/// and counts name qualifiers.
bool references_other_sheet(const AstNode& root, std::string_view own_sheet,
                            const std::vector<std::string>* sheet_list = nullptr);

namespace detail {
/// Number of children `any_child_node` visits for `node` (array elements included).
std::uint32_t ast_child_count(const AstNode& node);
/// The `index`-th child of `node` in visiting order; `index` must be below `ast_child_count(node)`.
const AstNode& ast_child_at(const AstNode& node, std::uint32_t index);
}  // namespace detail

/// The expressions directly under a node, in source order and without
/// allocating: operands, arguments, a lambda call's callee, LET binding values
/// and body, a lambda body and a computed spill anchor. Array-constant elements
/// are excluded; `any_child_node` visits those too. Iterate with range-for, or
/// `size()` and `operator[]`.
class ChildRange {
 public:
  class Iterator {
   public:
    Iterator(const AstNode* node, std::uint32_t index) noexcept : node_(node), index_(index) {}
    const AstNode& operator*() const { return detail::ast_child_at(*node_, index_); }
    Iterator& operator++() noexcept {
      ++index_;
      return *this;
    }
    bool operator==(const Iterator& other) const noexcept { return index_ == other.index_; }
    bool operator!=(const Iterator& other) const noexcept { return index_ != other.index_; }

   private:
    const AstNode* node_;
    std::uint32_t index_;
  };

  ChildRange(const AstNode* node, std::uint32_t count) noexcept : node_(node), count_(count) {}
  std::uint32_t size() const noexcept { return count_; }
  bool empty() const noexcept { return count_ == 0; }
  /// The `index`-th child; `index` must be below `size()`.
  const AstNode& operator[](std::uint32_t index) const { return detail::ast_child_at(*node_, index); }
  Iterator begin() const noexcept { return Iterator(node_, 0); }
  Iterator end() const noexcept { return Iterator(node_, count_); }

 private:
  const AstNode* node_;
  std::uint32_t count_;
};

/// The children of `node` as a `ChildRange`.
ChildRange child_range(const AstNode& node);

/// Invokes `predicate` for each expression directly under `node`, stopping
/// when the predicate returns true. Non-array children use the same source
/// order as `child_range`; array elements are additionally visited in
/// row-major order. Returns true when the predicate stopped the walk.
template <typename Predicate>
bool any_child_node(const AstNode& node, Predicate&& predicate) {
  const std::uint32_t count = detail::ast_child_count(node);
  for (std::uint32_t i = 0; i < count; ++i) {
    if (predicate(detail::ast_child_at(node, i))) {
      return true;
    }
  }
  return false;
}

/// True for a cell-shaped lexeme that is also an Excel function name. The
/// two overlap only where a name matches `[A-Za-z]{1,3}[0-9]{1,7}` inside
/// the A1..XFD1048576 grid, which across the whole catalogue is `LOG10`
/// alone. The parser resolves no names (a LAMBDA parameter may shadow a
/// function name at eval time), so this is pinned to that exhaustive list
/// rather than a registry lookup.
bool is_cellref_shaped_function_name(std::string_view lexeme) noexcept;

/// The function a trim-reference operator is stored as: `_TRO_LEADING` for
/// `.:`, `_TRO_TRAILING` for `:.`, `_TRO_ALL` for `.:.` (each `_xlfn.`-prefixed
/// in a file); empty for `None`. The parser builds the operator as a one-argument
/// call to it over the plain range, and the formatter prints it back as the
/// operator.
std::string_view trim_ref_function_name(TrimRefMode mode) noexcept;

/// The mode of `node` when it is a one-argument call to a
/// `trim_ref_function_name`, ASCII case-insensitively; `None` otherwise.
TrimRefMode trim_ref_call_mode(const AstNode& node) noexcept;

/// True iff `node` is an `ExternalRef` naming an area: a rectangle, or a
/// whole column or row (`[Book]Sheet1!A:A`, kept unranged by the parser).
bool is_external_area(const AstNode& node) noexcept;

/// True iff `call` is a trim-reference call whose single unparenthesised
/// argument prints as an operator that parses back to the same call: a
/// range `Ref`, a one-sheet external range, or a `RangeOp` for which
/// `trim_token_forms` holds.
bool trim_ref_operator_form(const AstNode& call) noexcept;

/// True iff a `#` written right after `call`, a trim-reference call, reads
/// back as the spill of that call: its operator form is a `cell:cell` area
/// whose first corner is an unqualified cell (`A1:.B2#`). Any other trim
/// anchor of `#` keeps parentheses (`(Sheet2!A1:.B2)#`).
bool trim_area_spill_reads_back(const AstNode& call) noexcept;

/// True iff `node` may stand before the postfix `#` operator: a cell
/// reference written out (never a whole column or row), a call or
/// defined name that may return one, or a two-corner `cell:cell` area
/// (`D1:F3#`, `(D1:F3)#`), which is never itself a spill anchor.
bool is_spill_anchor(const AstNode& node) noexcept;

/// True for one of Excel's volatile functions (NOW, TODAY, RAND,
/// RANDBETWEEN, RANDARRAY, OFFSET, INDIRECT, INFO, CELL, FORMULATEXT, SHEET,
/// SHEETS), ASCII case-insensitively: a formula calling one is recalculated
/// on every pass, and a file marks it so (XLSB `PtgAttrSemi`).
bool is_volatile_function_name(std::string_view name) noexcept;

/// True when a call anywhere in `root` names a volatile function
/// (`is_volatile_function_name`), whether evaluation reaches it or not: an
/// unread LET binding, a dead IF branch and an uncalled LAMBDA count, and a
/// call inside a defined name's body does not. The formula-level mark a file
/// stores (XLSB `PtgAttrSemi`), and what makes Excel recalculate at open a
/// cell stored without `ca`.
bool calls_volatile_function(const AstNode& root) noexcept;

/// True for a volatile function that resolves the cells it reads at
/// evaluation time (`OFFSET`, `INDIRECT`), so no static dependency describes
/// the read. Every name accepted here is also volatile.
bool is_dynamic_reference_function_name(std::string_view name) noexcept;

/// Builds a `StructuredRef` node.  `column` may be empty when the reference
/// targets the whole table.  `modifier` is `None` for plain `Table[col]`.
AstNode* make_structured_ref(Arena& arena, std::string_view table, std::string_view column,
                             StructuredRefModifier modifier);

/// Builds a `NameRef` node referencing the defined name `name`.
AstNode* make_name_ref(Arena& arena, std::string_view name);

/// Builds a `NameRef` node for `sheet!name`: the defined name `name` as seen
/// from `sheet`'s scope. `sheet` must be non-empty; both views are
/// re-interned into `arena`.
AstNode* make_sheet_name_ref(Arena& arena, std::string_view sheet, std::string_view name, bool sheet_quoted);

/// Builds a `UnaryOp` node. `operand` must be non-null.
AstNode* make_unary_op(Arena& arena, UnaryOp op, AstNode* operand);

/// Binding power of `op`. Operators sharing one form a single `BinaryOp`
/// chain; a higher value binds tighter.
int binop_binding_power(BinOp op) noexcept;

/// Builds a `BinaryOp` chain from `arity` operands and the `arity - 1`
/// operators between them. Both arrays are deep-copied; `arity` must be
/// `>= 2` and every operator must share one binding power.
AstNode* make_binary_chain(Arena& arena, const AstNode* const* operands, const BinOp* ops, std::uint32_t arity);

/// Builds a two-operand `BinaryOp` node. `lhs` and `rhs` must both be
/// non-null.
AstNode* make_binary_op(Arena& arena, BinOp op, AstNode* lhs, AstNode* rhs);

/// Builds a `RangeOp` chain from `arity` endpoints and the `arity - 1`
/// splice flags (0 or 1) between them (see `AstNode::as_range_spliced`).
/// Both arrays are deep-copied; `arity` must be `>= 2`.
AstNode* make_range_chain(Arena& arena, const AstNode* const* operands, const std::uint8_t* spliced,
                          std::uint32_t arity);

/// Builds a copy of the `BinaryOp` or `RangeOp` chain `chain` with its
/// operators or splice flags and `chain.arity` new `operands`.
AstNode* make_chain_with_operands(Arena& arena, const AstNode& chain, const AstNode* const* operands);

/// Accumulates the operands, operators and splice flags of nested binary or
/// `:` chains, innermost last, and folds the innermost into one node. A
/// chain is identified by `mark()` taken before it starts, and is open while
/// it has operands.
class ChainBuilder {
 public:
  std::uint32_t mark() const noexcept { return static_cast<std::uint32_t>(operands_.size()); }
  bool open(std::uint32_t m) const noexcept { return operands_.size() != m; }

  /// Starts a binary chain at `lhs`; `push_binary` appends `op rhs`.
  void start_binary(const AstNode* lhs) { push(lhs, kBinaryHead); }
  void push_binary(BinOp op, const AstNode* rhs) { push(rhs, op); }
  /// Starts a `:` chain at `lhs`; `push_range` appends `:rhs`. An
  /// unparenthesised range joins endpoint by endpoint, keeping its splice
  /// flags.
  void start_range(const AstNode& lhs) { append_range(lhs, kRangeHead); }
  void push_range(const AstNode& rhs) { append_range(rhs, BinOp{}); }

  /// Facts about the open chain started at `m`.
  bool is_range(std::uint32_t m) const { return links_[m] == kRangeHead; }
  std::uint32_t op_count(std::uint32_t m) const { return static_cast<std::uint32_t>(links_.size()) - m - 1U; }
  BinOp first_op(std::uint32_t m) const { return links_[m + 1U]; }
  const AstNode& front(std::uint32_t m) const { return *operands_[m]; }
  const AstNode& back() const { return *operands_.back(); }

  /// Folds the open chain started at `m` into one `RangeOp` or `BinaryOp`
  /// node and drops it; null on arena exhaustion.
  AstNode* close(Arena& arena, std::uint32_t m);

 private:
  // A chain's first link marks its kind; a `:` chain stores splice flags
  // (0 or 1) in place of operators.
  static constexpr BinOp kBinaryHead = static_cast<BinOp>(0xFE);
  static constexpr BinOp kRangeHead = static_cast<BinOp>(0xFF);

  void push(const AstNode* operand, BinOp link);
  void append_range(const AstNode& node, BinOp link);

  detail::InlineStack<const AstNode*> operands_;
  // Per operand, what joins it to the previous one.
  detail::InlineStack<BinOp> links_;
};

/// Builds a two-endpoint `RangeOp`. `spliced` marks the pair as one
/// whole-column or whole-row token (`A:C`) rather than two joined by `:`.
AstNode* make_range_op(Arena& arena, AstNode* lhs, AstNode* rhs, bool spliced);

/// How many operands of `range`, starting at token start `i`, form one
/// reference token as Excel tokenises the text left to right: 2 for a
/// whole-axis token (`A:C`) or a cell area (`A1:B2`, the second corner
/// unqualified), 1 for anything else. Only meaningful at a token start, so
/// walk `i += range_token_width(range, i)` from 0; consecutive tokens are
/// joined by the `:` operator (`A1:B2:C3:D4` is two areas, `A1:C3:E5` an
/// area and a cell).
std::uint32_t range_token_width(const AstNode& range, std::uint32_t i) noexcept;

/// True when the last two operands of `range` are one A1 area token that
/// starts at a token boundary, so a trim operator written on its last `:`
/// reads back as one reference token.
bool trim_token_forms(const AstNode& range) noexcept;

/// Builds a `UnionOp` node from the `count` children pointed at by
/// `children`. The pointer array is deep-copied; `count` must be `>= 2`.
AstNode* make_union_op(Arena& arena, const AstNode* const* children, std::uint32_t count);

/// Builds an `IntersectOp` node. `lhs` and `rhs` must both be non-null.
AstNode* make_intersect_op(Arena& arena, AstNode* lhs, AstNode* rhs);

/// Builds an `ImplicitIntersection` node wrapping `operand`.
AstNode* make_implicit_intersection(Arena& arena, AstNode* operand);

/// Builds a `Call` node. `args` may be null when `arity == 0`.
AstNode* make_call(Arena& arena, std::string_view name, const AstNode* const* args, std::uint32_t arity);

/// Builds an `ArrayLiteral`. `elems_row_major` must contain `rows * cols`
/// non-null entries; both dimensions must be `>= 1`.
AstNode* make_array_literal(Arena& arena, std::uint32_t rows, std::uint32_t cols,
                            const AstNode* const* elems_row_major);

/// Builds a `Lambda` node. `params` may be null when `param_count == 0`.
/// `optional_count` is the count of trailing `[name]`-bracketed optional
/// parameters; must be `<= param_count`.
AstNode* make_lambda(Arena& arena, const std::string_view* params, std::uint32_t param_count,
                     std::uint32_t optional_count, AstNode* body);

/// Builds a `LetBinding`. Each `i < binding_count` pairs `names[i]` with
/// `exprs[i]`. `binding_count` must be `>= 1`.
AstNode* make_let_binding(Arena& arena, const std::string_view* names, const AstNode* const* exprs,
                          std::uint32_t binding_count, AstNode* body);

/// Builds a `LambdaCall` node invoking `callee` with `arity` arguments.
AstNode* make_lambda_call(Arena& arena, AstNode* callee, const AstNode* const* args, std::uint32_t arity);

/// Builds an `ErrorLiteral` node.
AstNode* make_error_literal(Arena& arena, ErrorCode code);

/// Builds the `#REF!` of a qualified reference whose cells were deleted
/// (`Sheet3!#REF!`). `sheet` must be non-empty and is re-interned into `arena`.
AstNode* make_qualified_ref_error(Arena& arena, std::string_view sheet, bool sheet_quoted);

/// Builds the `#REF!` of a reference whose sheet was deleted, keeping its
/// address: `first` alone (`#REF!A1`, `#REF!A:A`), `first:last`
/// (`#REF!A1:B2`, `#REF!A:B`), or no address when `first` is null
/// (`#REF!#REF!`). The references' sheet qualifiers are dropped.
AstNode* make_dead_sheet_ref_error(Arena& arena, const Reference* first, const Reference* last);

/// Builds the `#REF!` of a reference into another workbook whose cells were
/// deleted (`[Book.xlsx]Data!#REF!`), qualified as `make_external_ref` is.
/// `sheet` must be non-empty; every view is re-interned into `arena`.
AstNode* make_external_ref_error(Arena& arena, std::string_view path, std::string_view book, std::string_view sheet,
                                 std::string_view sheet_end);

/// Builds an `ErrorPlaceholder` sentinel. The placeholder has no payload; it
/// signals that panic-mode recovery skipped a subtree because the underlying
/// tokens were unparseable. The parser sets `range_` to the failure site so
/// downstream tools can highlight it.
AstNode* make_error_placeholder(Arena& arena);

}  // namespace parser
}  // namespace formulon

#endif  // FORMULON_PARSER_AST_H_
